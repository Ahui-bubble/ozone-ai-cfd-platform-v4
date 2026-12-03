# -*- coding: utf-8 -*-
"""
模块4: 用户交互界面与 LLM 报告统筹 (app.py)

启动:
    streamlit run src/module4_ui/app.py

功能:
    1. 侧边栏: 行业(煤化工/医疗) -> COD -> 可选污染物明细 -> 处理水量
    2. 未填明细时按该行业最典型 5 种分摊 COD; 明细不足时按伴生物补全
    3. 可选调用模块3 XGBoost 代理模型给出去除率预估
    4. 按固定模板拼装 Prompt, 经 RAG 检索后交 LLM 生成设计与经济性评估报告

LLM 后端为 DeepSeek (环境变量 DEEPSEEK_API_KEY), 未配置 Key 时自动使用
mock_llm_call 生成结构一致的示例报告, 保证界面在离线环境也能完整演示。
"""

import importlib
import re
import sys
from io import BytesIO
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import streamlit as st
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

_SRC_DIR = str(Path(__file__).resolve().parents[1])
if _SRC_DIR not in sys.path:
    sys.path.insert(0, _SRC_DIR)

from common.llm_client import backend_status, chat
from common.paths import XGB_SURROGATE_MODEL, ensure_project_dirs, get_logger
from module1_cfd import cfd_ml as _cfd
from module2_knowledge.k_factor_rag import search_k_rag
from module2_knowledge.k_inverse_search import inverse_search_k
from module3_ml import crn_ode_solver as _crn
from module3_ml import k_enhancement as _kenh
_cfd = importlib.reload(_cfd)
_crn = importlib.reload(_crn)
_kenh = importlib.reload(_kenh)
fallback_reactor = _cfd.fallback_reactor
metrics_table = _cfd.metrics_table
recommend_reactor = _cfd.recommend_reactor
TIS_FORMULA = _crn.TIS_FORMULA
solve_n_cstr = _crn.solve_n_cstr
tanks_in_series_removal = _crn.tanks_in_series_removal
COD_EQ_A = getattr(_crn, "COD_EQ_A", 1.0)
COD_EQ_B = getattr(_crn, "COD_EQ_B", 0.6)
CRN_FORMULA = getattr(
    _crn, "CRN_FORMULA",
    "A=A_in/(1+k1*tau); B=(B_in+k1*tau*A)/(1+k2*tau); C=C_in+k2*tau*B; "
    "tau=HRT/N, N=round(N_CFD); COD=1.0*A+0.6*B; R=1-COD_out/COD0",
)
BUBBLE_OPTIONS = _kenh.BUBBLE_OPTIONS
CATALYST_OPTIONS = _kenh.CATALYST_OPTIONS
PACKING_OPTIONS = _kenh.PACKING_OPTIONS
enhance_k = _kenh.enhance_k
mean_base_k = _kenh.mean_base_k
from module4_ui import pathway_report as _pathrep
from module4_ui import reactor_cad as _cad
_pathrep = importlib.reload(_pathrep)
_cad = importlib.reload(_cad)
build_pathway_block = _pathrep.build_pathway_block
dxf_bytes = _cad.dxf_bytes
from module4_ui.water_quality import (
    POLLUTANT_ZH, UI_INDUSTRIES, industry_catalog, names_for,
    resolve_pollutants,
)

logger = get_logger("module4_ui")
ensure_project_dirs()
st.set_page_config(
    page_title="臭氧氧化自动化设计平台",
    page_icon="O",
    layout="wide",
)

# =====================================================================
# 需求2: 固定 LLM Prompt 模板 (原文保留, 不可精简)
# =====================================================================
CALC_VERSION = "econ-v5-20261111"

LLM_PROMPT_TEMPLATE = """你是一位资深的环境工程与物理化学专家。请根据以下用户提供的水质工况，以及检索到的知识库(RAG)信息，生成一份专业的《催化臭氧氧化反应器设计与运行成本估算报告》。

【用户输入工况】
- 行业领域：{industry}
- 处理水量：{flow_rate} t/day
- 综合等效初始 COD：{total_cod} mg/L
- 具体污染物及浓度：{pollutant_details}

【强化技术条件与 k 倍率】
- 催化剂类型：{catalyst_label}
- 颗粒与堆积：{packing_label}
- 气泡大小：{bubble_label}
- {k_formula}
- 设计 k 口径：本次设计污染物按 COD 贡献加权，再乘技术倍率。页眉、CRN、串联釜对照均用同一组 k1_eff={k1_eff}、k2_eff={k2_eff} 1/min。匹配表选中物种只作对照，不参与预估。
- 基准加权 k1={k1_base} 1/min, k2={k2_base} 1/min；强化后 k1_eff={k1_eff} 1/min, k2_eff={k2_eff} 1/min
- 模块3 CRN 预估 COD 去除率：{crn_removal}
- 用户目标 COD 去除率：{target_removal_pct}%
- 对照用所需 k1={k1_required} 1/min（串联釜反推，未用于定容积和臭氧）
- 母体表最接近匹配：{k_match_note}

【CFD-ML 反向搜索得到的推荐反应器】
- 并列座数：{n_units}
- 单座塔高：{rec_H} m；直径：{rec_D} m；床层比：{rec_bed}；床层高：{rec_bed_h} m
- 单座液量（不是有效液相体积）：{rec_Ql} m³/h；气液比：{rec_glr}；气量：{rec_Qg} m³/h
- 布置为并列 {n_units} 座，不是串联。
- 设计 HRT：{rec_hrt} min；CFD 等效釜数 N_CFD：{rec_N}；CRN 取整 N：{crn_n}
- 预测持气率：{rec_holdup}；压降：{rec_dp} kPa
- 几何容积（合计）：{rec_vol} m³
请把上述结构作为第 2 节设计方案的主推荐，不要另写一套无依据的尺寸。

【知识库检索参考信息 (RAG Context)】
{rag_context}

【锁定数字（必须原样写入，禁止改写、重算或四舍五入成另一套数）】
- 计算器版本：{calc_version}
- 日水量：{flow_tpd_txt} t/d = {flow_m3h_txt} m³/h（禁止把小时流量当作日水量）
- 设计 COD：{total_cod} mg/L；日 COD 负荷：{daily_cod_load_txt} kg/d
- 几何容积（合计）：{rec_vol} m³；设计 HRT：{rec_hrt} min（定义：几何容积/小时流量×60）；卡片与公式同一取值
- CFD 压降：{rec_dp} kPa（一位小数，卡片与报告同一取值）
- CRN 公示：{crn_formula}
- CRN 代入：k1={k1_eff} 1/min，k2={k2_eff} 1/min，HRT={rec_hrt} min，N_CFD={rec_N}，N={crn_n}，τ={crn_tau} min，COD0={total_cod} mg/L，A_out={crn_a}，B_out={crn_b}，COD_out={crn_cod}，R={crn_r_full}（卡片显示 {crn_removal_pct}%，公式用未修约值）
- CFD-ML+CRN 预估 COD 去除率用于臭氧用量和达标判断，不是用户目标
- 串联釜公式仅作对照：{formula_removal_pct}%（{tis_formula}，同一 k1_eff={k1_eff}，HRT={rec_hrt} min，N 用 N_CFD={rec_N}）。禁止把两套差值说成沟流或短路。
- 用户目标去除率：{target_removal_pct}%
- 臭氧分子量 48 只标明物种；1.5 是工程投加比 g O₃/g 被去除 COD，不是 48/32。
- 臭氧用量：{o3_eq}
- 液氧：收率 10%，液氧用量 = 臭氧用量 / 0.10。臭氧 {o3_kg_m3} kg/m³ → 液氧 {lox_kg_m3} kg/m³ × 1.0 元/kg = {lox_cost} 元/m³。禁止把 臭氧 kg/m³ 直接乘单价，禁止写「元/g」。
- 气量按全部并列塔合计：{qg_total} m³/h
- 催化剂装填：{catalyst_ton} t（堆积密度 1.20 t/m³）
- 运行成本分项（元/m³）：电费 {elec_cost}，氧源 {lox_cost}，催化剂折旧 {catalyst_cost}，合计 {total_cost}
- 估算设备投资：{capex} 万元（固定公式：反应器 1.2 万元/m³、臭氧系统 8 万元/(kg/h)，按臭氧 kg/h 计价，不是 kg/d）
- 静态回收期：投资/年毛利 = {payback_eq}；收费按固定 15 元/m³。OPEX 高于收费时必须写「无法回收」，禁止写「无法回收 = x 年」，禁止用年收入做除数。
- 年运行天数 330，禁止写成 365。所需 k 仅对照，禁止说已用于定容积或臭氧。
- 液氧按质量：臭氧/0.10，禁止用密度约 1000 kg/m³ 改单位。禁止未渲染 LaTeX。禁止把并列写成双塔串联。
- 污染物 COD 贡献（ThOD）：{thod_shares}。合计必须为 100%。禁止用浓度合计当 COD 占比，禁止编造未输入物种。
- 用户已选强化：{catalyst_label} / {packing_label} / {bubble_label}，倍率已计入 k_eff。禁止再叠加未选用的催化剂、pH 或二级臭氧；若讨论须标明「非本设计已选条件，不改变本报告参数」。禁止把 {crn_removal_pct}% 改写成约 90%。
- 知识库(RAG)仅作背景，不得覆盖用户已选条件和本次污染物名单。

【经济性分析基准单价】
1. 电费基准：0.7 元/kWh (水泵、气液混合泵、臭氧发生器及冷却)。
2. 氧源基准 (液氧)：1.0 元/kg。
3. 催化剂基准：80,000 元/吨，寿命 3 年，每年 330 天。

【报告输出要求】
请严格按照以下结构输出报告，语气需严谨专业：
1. **水质特性与降解难点**（污染物占比以本页明细为准，酚类合计若为 100% 不得写成 83.2%）。
2. **反应器与操作条件设计** (臭氧投加量必须用锁定的 {o3_kg_d} kg/d、HRT 必须用 {rec_hrt} min)。
3. **预期降解效能** (写明 CFD-ML+CRN 为 {crn_removal_pct}%，串联釜公式为 {formula_removal_pct}%，未达标则明确未达标)。
4. **运行成本与投资估算明细**：
   - 电费估算 (元/m³)
   - 氧源消耗估算 (元/m³)
   - 催化剂折旧分摊 (元/m³)
   - 综合吨水运行成本 (元/m³)
   - 设备投资与静态回收期（用锁定数字）
不要在报告中写编制单位、落款机构或日期。
不要写 k 值来源（文献或类比），不要写是否覆盖。
公式一律用纯文本，下标直接连写（如 Vb、ρb、k1），上标用 ² ³，禁止 HTML 标签（如 sub、sup）。
"""

# 经济基准单价 (与 Prompt 模板中的强制基准保持一致)
ELEC_PRICE = 0.7            # 元/kWh
LOX_PRICE = 1.0             # 元/kg 液氧
CATALYST_PRICE = 80000.0    # 元/吨
CATALYST_LIFE_YEARS = 3
OPERATING_DAYS_PER_YEAR = 330


# =====================================================================
# 需求4: Mock RAG 与 Mock LLM
# =====================================================================
def mock_rag_search(industry: str, pollutants: List[Dict], total_cod: float) -> str:
    """
    模拟向量库检索: 按行业返回该领域催化臭氧氧化的关键文献结论。

    真实实现应查询模块2 落库的 KineticsData.raw_kinetic_text 与报告向量库,
    这里返回结构一致的占位文本, 保证 Prompt 拼装链路可完整验证。
    """
    knowledge = {
        "煤化工": [
            "煤化工废水含酚类与杂环氮化物, 芳环稳定, 单纯臭氧化去除率通常低于 40%（行业背景, 不得覆盖用户已选催化剂）。",
            "文献中 Mn-Ce/Al2O3 等催化剂可提高表观 k, 仅当用户选用该催化剂时才可作为设计依据。",
        ],
        "电镀与金属表面处理": [
            "电镀废水含氰、络合剂与添加剂, 需先破络再氧化;",
            "氰化物可被臭氧较快氧化, EDTA 等螯合物矿化较慢;",
            "注意重金属与臭氧/催化剂的竞争吸附。",
        ],
        "化工与制药": [
            "化工制药废水成分复杂, 氯酚与硝基芳烃较惰;",
            "催化臭氧可提高开环与脱氯效率;",
            "建议分段氧化控制副产物。",
        ],
        "印染纺织": [
            "染料废水色度高, 偶氮键对臭氧敏感, 脱色快但矿化慢;",
            "微纳米气泡可将气液传质系数 kLa 提升 2~3 倍, 臭氧利用率可达 85% 以上;",
            "建议臭氧投加比 O3:COD 取 1.2~1.8。",
        ],
        "造纸": [
            "造纸废水木质素与氯酚类是矿化瓶颈;",
            "臭氧对色度去除明显, TOC 去除依赖 ·OH;",
            "注意 AOX 与氯仿等卤代副产物。",
        ],
        "制革": [
            "制革废水含硫化物、酚类与铬盐;",
            "硫化物可被臭氧快速氧化, 单宁与蛋白碎片需催化矿化;",
            "铬盐本身几乎不贡献 COD。",
        ],
        "食品加工": [
            "食品加工废水可生化性较好, 但酚类、生物胺与残留农药需深度处理;",
            "糖类与蛋白臭氧开环较快, 小分子酸靠 ·OH;",
            "土臭素等嗅味物质可用催化臭氧去除。",
        ],
        "冶金(钢铁)": [
            "焦化/冶金废水含酚、氰、硫氰与多环芳烃;",
            "酚氰较易臭氧氧化, PAH 与杂环需更长 HRT;",
            "氨氮对 COD 贡献低, 不是臭氧主目标。",
        ],
        "电子与半导体": [
            "电子废水含 TMAH、有机溶剂、EDTA 与 PFAS;",
            "醇酮类可氧化, PFOS/PFOA 极惰、矿化困难;",
            "金属离子不计入有机 COD。",
        ],
        "农药化工": [
            "阿特拉津等三嗪类农药对羟基自由基速率常数约 3×10^9 M⁻¹s⁻¹;",
            "含氯有机物需注意溴酸盐副产物风险, 建议控制臭氧余量;",
            "催化剂优选 Fe3O4 磁性载体, 便于磁分离回收。",
        ],
        "医疗": [
            "抗生素类废水存在生物抑制性, 需先经臭氧氧化开环再接生化;",
            "四环素在催化臭氧体系下 30 min 可降解 90% 以上, 但 COD 去除仅 50%~60%;",
            "推荐两级串联 + 中间产物回流以提高矿化度。",
        ],
        "农药化工": [
            "阿特拉津等三嗪类农药对羟基自由基速率常数约 3×10^9 M⁻¹s⁻¹;",
            "含氯有机物需注意溴酸盐副产物风险, 建议控制臭氧余量;",
            "催化剂优选 Fe3O4 磁性载体, 便于磁分离回收。",
        ],
    }
    lines = knowledge.get(industry, ["暂无该行业专属文献, 按通用催化臭氧氧化经验处理。"])
    pollutant_names = ", ".join(p["name"] for p in pollutants)
    header = (f"[行业背景 {len(lines)} 条, 不得覆盖用户已选强化条件] 行业={industry}, "
              f"目标污染物={pollutant_names}, 等效 COD={total_cod:.1f} mg/L")
    return header + "\n" + "\n".join(f"- {line}" for line in lines)


def mock_llm_call(prompt: str, context: Dict) -> str:
    """按固定通俗模板写报告。数字用本次核算结果，不另编一套。"""
    econ = context.get("econ") or estimate_economics(
        context["flow_rate"], context["total_cod"])
    total = float(context["total_cod"])
    removal = float(context.get("removal_pct") or econ["design_removal"] * 100.0)
    target = float(context.get("target_pct") or 90.0)
    def _origin(source: str) -> str:
        return {
            "user": "用户输入",
            "typical_top5": "行业估算",
            "associated": "差额补全",
        }.get(source or "", "行业估算")

    details = "\n".join(
        f"| {p['name']} | {p['concentration']:.1f} | {_origin(p.get('source'))} | "
        f"{p['concentration'] * p['thod']:.1f} | "
        f"{(p['concentration'] * p['thod'] / total * 100) if total else 0:.1f}% |"
        for p in context["pollutants"])
    meets = context.get("meets_target")
    if meets is None:
        meets = removal + 1e-6 >= target
    gap_pct = target - removal
    if meets:
        judge = f"模型预测 COD 去除率 {removal:.1f}%，目标 {target:.0f}%，达到目标。"
    else:
        judge = (
            f"模型预测 COD 去除率 {removal:.1f}%，目标 {target:.0f}%，"
            f"还差 {gap_pct:.1f} 个百分点，没有达到目标。"
        )
    profit_wan = float(econ["annual_profit"]) / 10000.0
    pb = econ.get("payback_years")
    if pb is None:
        payback_txt = (
            f"设备投资约 {econ['capex_wan']:.1f} 万元，只含塔体和臭氧设备。"
            "按当前收费 15 元/吨、一年 330 天估算，三项成本已高于收入，设备投资收不回来。"
            "未计入人工和维护。"
        )
    else:
        payback_txt = (
            f"设备投资约 {econ['capex_wan']:.1f} 万元，只含塔体（每立方米 1.2 万元）和臭氧设备（每小时每千克 8 万元）。"
            f"按收费 15 元/吨、一年 330 天估算，每年大约盈余 {profit_wan:.1f} 万元，"
            f"回收期约 {pb:.1f} 年。未计入人工和维护。"
        )
    if not meets:
        payback_txt = (
            "这个方案没有达到去除目标。下面的费用只对应现在这个方案，"
            "不能当成达标以后的成本，也不能和已经达标的方案直接比回收期。"
            + payback_txt
        )
    n_units = int(econ.get("n_units") or 1)
    d_m = context.get("D_m")
    h_m = context.get("H_m")
    if d_m and h_m:
        size_txt = f"每座直径约 {float(d_m):.2f} m、高约 {float(h_m):.2f} m，"
    else:
        size_txt = ""
    pathway_md = (context.get("pathway_md") or "").strip()
    return f"""# 催化臭氧氧化处理方案

## 1. 这股水里有什么

这是 **{context['industry']}** 废水，每天处理 {context['flow_rate']:.0f} 吨，进水 COD 为 {total:.0f} mg/L。
{context.get('cod_note') or ''}
下表浓度旁写了来源：用户输入、行业估算或差额补全。单独转发本报告时，请按这一列理解数字从哪来。

| 污染物 | 浓度 (mg/L) | 来源 | 理论耗氧量折算 (mg O₂/L) | 占进水 COD |
| --- | --- | --- | --- | --- |
{details}

这些物质里多含有苯环。臭氧和羟基自由基会先把苯环打开，变成小分子酸，最后再变成二氧化碳和水。越到后面，反应越慢。

## 2. 建议做成什么样的塔

建议用 {n_units} 座相同的塔并列运行，{size_txt}水在塔里大约停留 {econ['hrt_min']:.0f} 分钟。几座塔的总容积约 {econ['volume_m3']:.1f} m³。

{judge}

催化剂用{context.get('catalyst_label', '负载型金属氧化物')}，填料用{context.get('packing_label', '固定床')}，气泡用{context.get('bubble_label', '微米气泡')}。

臭氧按“每去掉 1 克 COD，投加 1.5 克臭氧”来算。
本次每天大约需要臭氧 {econ['o3_kg_per_day']:.1f} kg，相当于每吨水 {econ['o3_kg_per_m3']:.3f} kg。

{pathway_md}

## 5. 已列三项运行成本

下面只算了电费、液氧和催化剂，不含人工、维护和其他开支。电主要花在制造臭氧和泵水上。每吨水大约用电 {econ['kwh_per_m3']:.2f} 度，电价按 0.7 元/度，电费是 {econ['elec_cost']:.2f} 元/吨。

氧气用液氧。发生器里大约有一成能变成臭氧，所以每吨水要液氧 {econ['lox_kg_per_m3']:.2f} kg，按 1 元/kg 计，是 {econ['lox_cost']:.2f} 元/吨。

催化剂一次装填约 {econ['catalyst_ton']:.2f} 吨，按 3 年、每年运行 330 天分摊到每吨水上，约 {econ['catalyst_cost']:.2f} 元。

三项加在一起，每吨水运行费 {econ['total_cost']:.2f} 元。

| 项目 | 怎么算 | 每吨水 (元) |
| --- | --- | --- |
| 电费 | {econ['kwh_per_m3']:.2f} 度 × 0.7 元/度 | {econ['elec_cost']:.2f} |
| 液氧 | {econ['lox_kg_per_m3']:.2f} kg × 1 元/kg | {econ['lox_cost']:.2f} |
| 催化剂 | {econ['catalyst_ton']:.2f} 吨，3 年分摊 | {econ['catalyst_cost']:.2f} |
| 合计 | | {econ['total_cost']:.2f} |

设备费按塔的容积和臭氧设备来估：容积 {econ['volume_m3']:.1f} m³ × 1.2 万元/m³，加上每小时臭氧 {econ['o3_kg_h']:.2f} kg × 8 万元，合计约 {econ['capex_wan']:.1f} 万元。

{payback_txt}

{judge}
"""


DESIGN_REMOVAL = 0.65       # 仅当无模型预估时的回退去除率
O3_TO_COD_RATIO = 1.5       # g O3 / g 被去除 COD
O3_ENERGY = 10.0            # kWh/kg O3
O3_YIELD_FROM_LOX = 0.10    # 臭氧发生器出口臭氧质量分数
O3_MW = 48.0                # 臭氧分子量, 不是氧气 32
PUMP_ENERGY_PER_M3 = 0.15   # kWh/m³, 仅按液体流量计水泵+混合, 不用空气质量套水头
CATALYST_BULK_T_M3 = 1.20   # t/m³, ρ=1200 kg/m³
REACTOR_WAN_PER_M3 = 1.2
O3_WAN_PER_KG_H = 8.0
TARIFF_YUAN_PER_M3 = 15.0


def estimate_economics(flow_rate_tpd: float, total_cod: float,
                       design_removal: float = DESIGN_REMOVAL,
                       hrt_min: float = 40.0,
                       volume_m3: Optional[float] = None,
                       bed_frac: float = 0.30,
                       n_units: int = 1,
                       qg_unit_m3h: float = 0.0,
                       reactor_wan_per_m3: float = REACTOR_WAN_PER_M3,
                       o3_wan_per_kg_h: float = O3_WAN_PER_KG_H,
                       tariff: float = TARIFF_YUAN_PER_M3) -> Dict:
    """确定性运行成本与投资估算。臭氧按模型预估去除率, 日水量= t/d。"""
    flow_m3d = max(float(flow_rate_tpd), 1e-6)
    flow_m3h = flow_m3d / 24.0
    removed_cod = total_cod * design_removal
    o3_kg_per_day = removed_cod * flow_m3d * O3_TO_COD_RATIO / 1000.0

    kwh_per_m3 = o3_kg_per_day * O3_ENERGY / flow_m3d + PUMP_ENERGY_PER_M3
    elec_cost = kwh_per_m3 * ELEC_PRICE

    o3_kg_per_m3 = o3_kg_per_day / flow_m3d
    lox_kg_per_m3 = o3_kg_per_m3 / O3_YIELD_FROM_LOX
    lox_cost = lox_kg_per_m3 * LOX_PRICE

    if volume_m3 is None:
        volume_m3 = flow_m3d / 1440.0 * hrt_min
    bed = min(max(float(bed_frac), 0.0), 0.8)
    catalyst_ton = float(volume_m3) * bed * CATALYST_BULK_T_M3
    annual_depreciation = catalyst_ton * CATALYST_PRICE / CATALYST_LIFE_YEARS
    catalyst_cost = annual_depreciation / (OPERATING_DAYS_PER_YEAR * flow_m3d)
    opex = elec_cost + lox_cost + catalyst_cost

    qg_total = max(int(n_units), 1) * max(float(qg_unit_m3h), 0.0)
    o3_kg_h = o3_kg_per_day / 24.0
    capex = (float(volume_m3) * float(reactor_wan_per_m3) * 10000.0
             + o3_kg_h * float(o3_wan_per_kg_h) * 10000.0)
    annual_opex = opex * OPERATING_DAYS_PER_YEAR * flow_m3d
    annual_rev = float(tariff) * OPERATING_DAYS_PER_YEAR * flow_m3d
    net = annual_rev - annual_opex
    payback = (capex / net) if net > 1e-6 else None

    return {
        "design_removal": design_removal,
        "removed_cod": removed_cod,
        "o3_kg_per_day": o3_kg_per_day,
        "o3_kg_per_m3": o3_kg_per_m3,
        "o3_yield": O3_YIELD_FROM_LOX,
        "o3_to_cod": O3_TO_COD_RATIO,
        "o3_mw": O3_MW,
        "kwh_per_m3": kwh_per_m3,
        "elec_cost": elec_cost,
        "lox_kg_per_m3": lox_kg_per_m3,
        "lox_cost": lox_cost,
        "hrt_min": hrt_min,
        "volume_m3": volume_m3,
        "flow_m3d": flow_m3d,
        "flow_m3h": flow_m3h,
        "catalyst_ton": catalyst_ton,
        "catalyst_density": CATALYST_BULK_T_M3,
        "catalyst_cost": catalyst_cost,
        "total_cost": opex,
        "n_units": int(n_units),
        "qg_total_m3h": qg_total,
        "capex_yuan": capex,
        "capex_wan": capex / 10000.0,
        "annual_rev": annual_rev,
        "annual_opex": annual_opex,
        "annual_profit": net,
        "payback_years": payback,
        "tariff": float(tariff),
        "reactor_wan_per_m3": float(reactor_wan_per_m3),
        "o3_wan_per_kg_h": float(o3_wan_per_kg_h),
        "o3_kg_h": o3_kg_h,
        "calc_version": CALC_VERSION,
    }


def _empty_rec_fields() -> Dict[str, str]:
    na = "暂无"
    return {
        "n_units": na, "rec_H": na, "rec_D": na, "rec_bed": na, "rec_bed_h": na,
        "rec_Ql": na, "rec_glr": na, "rec_Qg": na, "rec_hrt": na, "rec_N": na,
        "rec_holdup": na, "rec_dp": na, "rec_vol": na,
    }


def rec_prompt_fields(rec: Optional[Dict]) -> Dict[str, str]:
    if not rec:
        return _empty_rec_fields()
    return {
        "n_units": str(int(rec["n_units"])),
        "rec_H": f"{rec['H_m']:.2f}",
        "rec_D": f"{rec['D_m']:.2f}",
        "rec_bed": f"{rec['bed_frac']:.2f}",
        "rec_bed_h": f"{rec['bed_h_m']:.2f}",
        "rec_Ql": f"{rec['Ql_m3h']:.2f}",
        "rec_glr": f"{rec['glr']:.1f}",
        "rec_Qg": f"{rec['Qg_m3h']:.1f}",
        "rec_hrt": f"{rec['hrt_min']:.2f}",
        "rec_N": f"{rec['n_cstr']:.2f}",
        "rec_holdup": f"{rec['holdup']:.3f}",
        "rec_dp": f"{rec['dp_kpa']:.1f}",
        "rec_vol": f"{rec['total_geom_vol_m3']:.2f}",
    }


def crn_prompt_fields(rec: Optional[Dict]) -> Dict[str, str]:
    sol = (rec or {}).get("crn") or {}
    na = "—"
    if not sol:
        return {
            "crn_formula": CRN_FORMULA, "crn_n": na, "crn_tau": na,
            "crn_a": na, "crn_b": na, "crn_cod": na, "crn_r_full": na,
        }
    r = float(sol["final_cod_removal_rate"])
    return {
        "crn_formula": CRN_FORMULA,
        "crn_n": str(int(sol["n_cstr"])),
        "crn_tau": f"{float(sol['tau_per_stage_min']):.4f}",
        "crn_a": f"{float(sol['c_a']):.4f}",
        "crn_b": f"{float(sol['c_b']):.4f}",
        "crn_cod": f"{float(sol['final_cod']):.4f}",
        "crn_r_full": f"{r:.6f}",
    }


def thod_share_text(pollutants: List[Dict], total_cod: float) -> str:
    parts = []
    acc = 0.0
    tot = max(float(total_cod), 1e-12)
    for p in pollutants:
        contrib = float(p["concentration"]) * float(p["thod"])
        acc += contrib
        parts.append(f"{p['name']} {contrib:.1f} mg/L ({contrib / tot * 100:.1f}%)")
    return "；".join(parts) + f"。合计 {acc:.1f} mg/L，占设计 COD {acc / tot * 100:.1f}%"


def o3_equation_text(econ: Dict, total_cod: float) -> str:
    r = float(econ["design_removal"])
    return (f"{econ['flow_m3d']:.0f}×{total_cod:.1f}×{r:.6f}×1.5/1000 "
            f"= {econ['o3_kg_per_day']:.1f} kg/d")


def payback_equation_text(econ: Dict) -> str:
    pb = econ.get("payback_years")
    if pb is None:
        return "无法回收"
    rev = float(econ["annual_rev"]) / 10000.0
    opex = float(econ["annual_opex"]) / 10000.0
    profit = float(econ["annual_profit"]) / 10000.0
    return (f"{econ['capex_wan']:.1f}/({rev:.2f}-{opex:.2f})="
            f"{econ['capex_wan']:.1f}/{profit:.2f}={pb:.1f} 年")


@st.cache_data(show_spinner=False)
def cached_recommend(flow_tpd: float, k1: float, k2: float, cod: float,
                     k_scale: float, target_removal: float = 0.0,
                     cache_tag: str = "crn-target-v2") -> Optional[Dict]:
    try:
        rec = recommend_reactor(
            flow_tpd=flow_tpd, k1=k1, k2=k2,
            initial_cod=cod, k_scale=k_scale,
            target_removal=target_removal)
        rec["fallback"] = False
        return rec
    except Exception as e:
        logger.warning("反向搜索失败, 改用公式结构: %s", e)
        try:
            rec = fallback_reactor(
                flow_tpd=flow_tpd, k1=k1, k2=k2,
                initial_cod=cod, k_scale=k_scale,
                target_removal=target_removal)
            rec["fallback"] = True
            return rec
        except Exception as e2:
            logger.warning("公式结构也失败: %s", e2)
            return None


@st.cache_data(show_spinner=False)
def cached_inverse_k(flow_tpd: float, cod: float, target_removal: float,
                     industry_id: str, ens: Tuple[str, ...],
                     k_scale: float, hrt_min: float, n_cstr: float) -> Optional[Dict]:
    try:
        hydro = {
            "hrt_min": float(hrt_min),
            "n_cstr": float(n_cstr),
            "flow_tpd": float(flow_tpd),
        }
        return inverse_search_k(
            flow_tpd=flow_tpd, initial_cod=cod,
            target_removal=target_removal, industry_id=industry_id,
            pollutants=[{"en": e} for e in ens], k_scale=k_scale,
            hydro=hydro, catalog_ens=ens)
    except Exception as e:
        logger.warning("k 反向搜索失败: %s", e)
        return None


def _pollutant_zh(en: str) -> str:
    return POLLUTANT_ZH.get(en, en)


def inverse_prompt_fields(inv: Optional[Dict],
                          target_pct: float) -> Dict[str, str]:
    empty = {
        "target_removal_pct": f"{target_pct:.0f}",
        "k1_required": "—",
        "k2_required": "—",
        "k1_eff_required": "—",
        "k_match_note": "未计算",
    }
    if not inv:
        return empty
    matches = inv.get("matches") or []
    top = matches[:3]
    match_txt = "; ".join(
        f"{m['industry_zh']} {_pollutant_zh(m['pollutant'])} "
        f"k1={m['k1']:.4f} (相对误差 {m['rel_err']*100:.1f}%)"
        for m in top) or "无"
    return {
        "target_removal_pct": f"{target_pct:.0f}",
        "k1_required": f"{inv['k1_required']:.4f}",
        "k2_required": f"{inv['k2_required']:.4f}",
        "k1_eff_required": f"{inv['k1_eff_required']:.4f}",
        "k_match_note": match_txt,
    }


def predict_with_surrogate(flow_rate_tpd: float, total_cod: float,
                           k_scale: float = 1.0, k1: float = 0.09,
                           k2: float = 0.04) -> str:
    """
    优先用模块3 CRN (含技术倍率) 给出去除率; 失败再试 XGBoost。
    """
    try:
        econ = estimate_economics(flow_rate_tpd, total_cod)
        sol = solve_n_cstr(
            hrt_min=econ["hrt_min"], k1=k1, k2=k2,
            initial_cod=max(total_cod, 1e-6), n_cstr=3, k_scale=k_scale)
        pct = sol["final_cod_removal_rate"] * 100.0
        return (f"{pct:.1f}% (模块3 CRN, k_scale={k_scale:.3f}, "
                f"k1_eff={sol['k1']:.4f} 1/min)")
    except Exception as e:
        logger.warning("CRN 预测失败: %s", e)
    if not Path(XGB_SURROGATE_MODEL).exists():
        return "60% ~ 75% (代理模型未训练, 按同类工程经验给出区间)"
    try:
        from module3_ml.surrogate_ml_trainer import predict_removal
        econ = estimate_economics(flow_rate_tpd, total_cod)
        flow_m3h = flow_rate_tpd / 24.0
        rate = float(predict_removal([{
            "reactor_volume": econ["volume_m3"],
            "flow_rate": max(flow_m3h, 1e-6),
            "initial_cod": total_cod,
            "k1": k1 * k_scale, "k2": k2 * k_scale,
        }])[0])
        return f"{rate * 100:.1f}% (模块3 XGBoost 代理模型预测)"
    except Exception as e:
        logger.warning("代理模型预测失败: %s", e)
        return "60% ~ 75% (代理模型调用失败, 按经验区间给出)"


_SUP_MAP = str.maketrans("0123456789+-=n", "⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻⁼ⁿ")
_SUB_MAP = str.maketrans("0123456789aehijklmnoprstuvx", "₀₁₂₃₄₅₆₇₈₉ₐₑₕᵢⱼₖₗₘₙₒₚᵣₛₜᵤᵥₓ")


def _unwrap_script(match: re.Match) -> str:
    inner = re.sub(r"<[^>]+>", "", match.group(2) or "").strip()
    if match.group(1).lower() == "sup":
        return inner.translate(_SUP_MAP)
    return inner.translate(_SUB_MAP)


def sanitize_report(text: str) -> str:
    """去掉落款, 并把 HTML 上下标转成可显示的纯文本。"""
    out = []
    for line in text.splitlines():
        s = line.strip()
        if "编制单位" in s:
            continue
        if "环境工程与高级氧化技术研究中心" in s:
            continue
        if re.search(r"日期\s*[：:].*2024\s*年\s*6\s*月", s):
            continue
        out.append(line)
    text = "\n".join(out)
    text = (text.replace("&times;", "×").replace("&rho;", "ρ")
            .replace("&Delta;", "Δ").replace("&delta;", "δ")
            .replace("&nbsp;", " ").replace("&sup3;", "³")
            .replace("&sup2;", "²").replace("&minus;", "−"))
    text = re.sub(r"<(sup|sub)>(.*?)</\1>", _unwrap_script, text,
                  flags=re.IGNORECASE | re.DOTALL)
    text = re.sub(r"<br\s*/?>", "\n", text, flags=re.IGNORECASE)
    text = re.sub(r"</?(?:p|div|span|em|strong|b|i|font)[^>]*>", "",
                  text, flags=re.IGNORECASE)
    text = re.sub(r"</?(?:sub|sup)[^>]*>", "", text, flags=re.IGNORECASE)
    return text.rstrip() + "\n"


_INVENTED_SPECIES = ("喹啉", "吲哚", "异喹啉", "长链脂肪酸", "吡啶")


def enforce_locked_narrative(text: str, facts: Dict) -> str:
    """正文与锁定数字冲突时覆盖或加锁定摘要。"""
    out = text.replace("1.0 元/g", "1.0 元/kg")
    out = re.sub(r"(\d+(?:\.\d+)?)\s*元/g", r"\1 元/kg", out)
    allowed = set(facts.get("allowed_names") or [])
    for word in _INVENTED_SPECIES:
        if word not in allowed:
            out = out.replace(word, "（未输入物种已删除）")
    out = re.sub(r"占总 COD 的\s*46\.8\s*%", facts["thod_shares"], out)
    out = re.sub(
        r"\d+(?:\.\d+)?\s*/\s*990(?:\s*=\s*4\.0)?",
        facts["payback_eq"], out)
    extra_enh = bool(re.search(r"pH\s*8\.5|二级臭氧|二级氧化|提高臭氧浓度|两级串联", out))
    if extra_enh and "非本设计已选条件" not in out:
        out += ("\n\n说明：文中若出现调节 pH、两级串联或增设二级臭氧，"
                "均非本设计已选条件，不改变本报告参数。\n")
    out = re.sub(r"沟流|短路|非理想流", "模型口径不同", out)
    out = re.sub(r"无法回收\s*=\s*\d+(?:\.\d+)?\s*年", "无法回收", out)
    out = out.replace("365 天", "330 天").replace("365天", "330 天")
    out = re.sub(r"密度约?\s*1000\s*kg/m[³3]", "液氧按质量计（臭氧/收率）", out)
    out = out.replace("有效液相体积", "单座液量")
    out = out.replace("双塔串联", "并列布置")
    out = out.replace(r"\text{O}_3", "O3").replace("\\text{O}_3", "O3")
    if facts.get("payback_none"):
        out = re.sub(
            r"\d+(?:\.\d+)?\s*/\s*\d+(?:\.\d+)?\s*(?:≈|=)\s*\d+(?:\.\d+)?\s*年",
            "无法回收", out)
    if "定容积" in out or "用于定" in out:
        out += "\n所需 k 仅作对照，未用于定容积和臭氧。\n"
    for word in ("AOX", "氯仿"):
        if word not in allowed and word in out:
            out = out.replace(word, "（未输入物种已删除）")
    need = [
        facts.get("o3_val", ""),
        "液氧",
    ]
    missing = [x for x in need if x and x not in out]
    if missing or extra_enh or "（未输入物种已删除）" in out or facts.get("payback_none"):
        block = facts["locked_block"]
        if block not in out:
            out = block + "\n" + out
    return out


_BOLD_SPLIT = re.compile(r"(\*\*.+?\*\*)")


def _set_run_font(run, size_pt: float = 12, bold: bool = False) -> None:
    run.bold = bold
    run.font.size = Pt(size_pt)
    run.font.name = "Times New Roman"
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:ascii"), "Times New Roman")
    rFonts.set(qn("w:hAnsi"), "Times New Roman")
    rFonts.set(qn("w:eastAsia"), "宋体")


def _add_styled_runs(paragraph, text: str, size_pt: float = 12) -> None:
    for part in _BOLD_SPLIT.split(text):
        if not part:
            continue
        if part.startswith("**") and part.endswith("**") and len(part) >= 4:
            run = paragraph.add_run(part[2:-2])
            _set_run_font(run, size_pt, bold=True)
        else:
            run = paragraph.add_run(part.replace("*", ""))
            _set_run_font(run, size_pt)


def _is_table_row(line: str) -> bool:
    s = line.strip()
    return s.startswith("|") and s.endswith("|") and s.count("|") >= 2


def _is_table_sep(line: str) -> bool:
    s = line.strip().replace(" ", "")
    return bool(re.match(r"^\|?(:?-+:?\|)+$", s))


def _split_table_row(line: str) -> List[str]:
    cells = [c.strip() for c in line.strip().strip("|").split("|")]
    return cells


def _add_markdown_table(doc: Document, rows: List[str]) -> None:
    parsed = [_split_table_row(r) for r in rows if not _is_table_sep(r)]
    parsed = [r for r in parsed if any(c for c in r)]
    if not parsed:
        return
    ncols = max(len(r) for r in parsed)
    table = doc.add_table(rows=len(parsed), cols=ncols)
    table.style = "Table Grid"
    for i, row in enumerate(parsed):
        for j in range(ncols):
            cell = table.cell(i, j)
            cell.text = ""
            p = cell.paragraphs[0]
            _add_styled_runs(p, row[j] if j < len(row) else "", size_pt=10.5)


def markdown_to_docx_bytes(md: str, images: Optional[Dict[str, bytes]] = None) -> bytes:
    """把报告 Markdown 转为 .docx 字节。[[IMG:name]] 换成 images 里的 PNG。"""
    images = images or {}
    doc = Document()
    for section in doc.sections:
        section.top_margin = Cm(2.54)
        section.bottom_margin = Cm(2.54)
        section.left_margin = Cm(2.54)
        section.right_margin = Cm(2.54)
    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(12)
    normal.element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")

    lines = md.replace("\r\n", "\n").split("\n")
    i = 0
    while i < len(lines):
        raw = lines[i]
        line = raw.rstrip()
        stripped = line.strip()
        if not stripped:
            i += 1
            continue
        img_m = re.match(r"^\[\[IMG:([A-Za-z0-9_-]+)\]\]$", stripped)
        if img_m:
            blob = images.get(img_m.group(1))
            if blob:
                doc.add_picture(BytesIO(blob), width=Cm(15))
            i += 1
            continue
        if _is_table_row(stripped):
            block = []
            while i < len(lines) and _is_table_row(lines[i].strip()):
                block.append(lines[i].strip())
                i += 1
            _add_markdown_table(doc, block)
            continue
        if stripped in ("---", "***", "___"):
            i += 1
            continue
        if stripped.startswith("> "):
            p = doc.add_paragraph()
            _add_styled_runs(p, stripped[2:], size_pt=10.5)
            i += 1
            continue
        heading_m = re.match(r"^(#{1,3})\s+(.+)$", stripped)
        if heading_m:
            level = len(heading_m.group(1))
            p = doc.add_heading("", level=level)
            size = {1: 16, 2: 14, 3: 13}[level]
            _add_styled_runs(p, heading_m.group(2), size_pt=size)
            if level == 1:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            i += 1
            continue
        list_m = re.match(r"^[-*]\s+(.+)$", stripped) or re.match(
            r"^\d+[.)]\s+(.+)$", stripped)
        if list_m:
            p = doc.add_paragraph(style="List Bullet")
            _add_styled_runs(p, list_m.group(1))
            i += 1
            continue
        p = doc.add_paragraph()
        _add_styled_runs(p, stripped)
        i += 1

    buf = BytesIO()
    doc.save(buf)
    return buf.getvalue()


def call_llm(prompt: str, context: Dict) -> str:
    """成本报告按固定公式生成, 不依赖大模型改数字。"""
    return mock_llm_call(prompt, context)


# =====================================================================
# 页面
# =====================================================================
def build_locked_appendix(econ: Dict, rec: Optional[Dict], kinfo: Dict,
                          target_pct: float, formula_pct: float,
                          crn_pct: float, total_cod: float,
                          thod_shares: str) -> str:
    o3_eq = o3_equation_text(econ, total_cod)
    pb_eq = payback_equation_text(econ)
    sol = (rec or {}).get("crn") or {}
    crn_n = sol.get("n_cstr", "—")
    tau = sol.get("tau_per_stage_min")
    tau_txt = f"{float(tau):.4f}" if tau is not None else "—"
    return f"""
## 附录 锁定核算（计算器 {econ.get('calc_version', CALC_VERSION)}）

日水量 {econ['flow_m3d']:.0f} t/d = {econ['flow_m3h']:.2f} m³/h。
设计 HRT {econ['hrt_min']:.2f} min（卡片与公式同一取值）。压降见正文一位小数。
设计 k1_eff={kinfo.get('k1_eff'):.4f} 1/min，k2_eff={kinfo.get('k2_eff'):.4f} 1/min（COD 加权后再乘倍率）。
CRN：{CRN_FORMULA}。N={crn_n}，τ={tau_txt} min。卡片去除率 {crn_pct:.1f}%，公式用未修约值 {econ['design_removal']:.6f}。
臭氧（工程投加比 1.5 g O₃/g 被去除 COD，不是分子量比）：{o3_eq}。
液氧：臭氧 {econ['o3_kg_per_m3']:.4f} kg/m³ / 收率 0.10 = {econ['lox_kg_per_m3']:.3f} kg/m³ × 1.0 元/kg = {econ['lox_cost']:.3f} 元/m³。
串联釜对照 {TIS_FORMULA} → {formula_pct:.1f}%（同一 k1_eff，N 用 CFD 未取整值）。不是沟流修正。
用户目标 {target_pct:.0f}%。已选强化：{kinfo.get('catalyst_label','')} / {kinfo.get('packing_label','')} / {kinfo.get('bubble_label','')}。
污染物 COD 贡献：{thod_shares}。

| 成本项 | 计算依据 | 吨水成本 (元/m³) |
| --- | --- | --- |
| 电费 | {econ['kwh_per_m3']:.3f} kWh/m³ × 0.7 元/kWh | {econ['elec_cost']:.3f} |
| 氧源 (液氧) | 臭氧 {econ['o3_kg_per_m3']:.4f} kg/m³ / 0.10 = {econ['lox_kg_per_m3']:.3f} kg/m³ × 1.0 元/kg | {econ['lox_cost']:.3f} |
| 催化剂折旧 | {econ['catalyst_ton']:.2f} t，ρ=1.20 t/m³，3 年/330 天 | {econ['catalyst_cost']:.3f} |
| **运行成本合计** | | **{econ['total_cost']:.3f}** |
| 估算设备投资 | 容积×{REACTOR_WAN_PER_M3:.1f} 万元/m³ + 臭氧 kg/h×{O3_WAN_PER_KG_H:.1f} 万元/(kg/h) | {econ['capex_wan']:.1f} 万元 |
| 静态回收期 | 投资/年毛利（年收入=15 元/m³×年水量，年运行 330 天） | {pb_eq} |
"""


st.markdown(
    """
<style>
.lab-credit {
    text-align: right;
    font-size: 0.82rem;
    line-height: 1.55;
    color: #334155;
    padding-top: 0.45rem;
}
.lab-credit .org { font-weight: 600; color: #1a1a1a; }
.lab-credit a { color: #1d4ed8; text-decoration: none; }
[data-testid="stElementToolbar"] { display: none !important; }
div[data-testid="stDataFrame"] [data-testid="stElementToolbar"] { display: none !important; }
div[data-testid="stDataFrame"] button { display: none !important; }
.block-container { padding-bottom: 3.5rem; }
</style>
""",
    unsafe_allow_html=True,
)

col_title, col_credit = st.columns([2.1, 1.15])
with col_title:
    st.title("臭氧氧化自动化设计平台")
    st.markdown("输入水量、进水化学需氧量（COD）和目标去除率，估算反应塔尺寸、出水 COD 和运行费用。")
with col_credit:
    st.markdown(
        """
<div class="lab-credit">
<div class="org">中国矿业大学(北京)</div>
<div>化学与环境工程学院</div>
<div>水处理实验室·王建兵教授团队研发</div>
<div>项目负责人:王春辉</div>
<div>联系邮箱:<a href="mailto:wangchunhui97@163.com">wangchunhui97@163.com</a></div>
</div>
""",
        unsafe_allow_html=True,
    )
st.divider()

# ---------------- 侧边栏: 动态级联输入 ----------------
with st.sidebar:
    st.header("水质工况输入")

    industry_options = list(UI_INDUSTRIES.keys())
    industry = st.selectbox("行业领域", industry_options,
                            key="industry_select_v10")
    available_names = names_for(industry)

    target_cod = st.number_input(
        "COD 浓度 (mg/L)", min_value=0.0, max_value=100000.0,
        value=500.0, step=10.0, key="target_cod_v3")
    st.caption("填 0 表示进水 COD 还没测，这时按示例值 500 mg/L 估算。")

    pollutant_count = st.number_input(
        "特征污染物种类数 N", min_value=0, max_value=25, value=0, step=1,
        key="pollutant_count")
    st.caption("填 0 表示不单独列出每一种污染物。")

    st.divider()
    st.subheader("污染物明细")

    user_rows: List[Dict] = []
    name_options = ["（未选）"] + list(available_names)
    detail_empty = False
    for i in range(int(pollutant_count)):
        name = st.selectbox(
            f"污染物 {i + 1}", name_options, index=0,
            key=f"pollutant_name_{industry}_{i}_v2")
        concentration = st.number_input(
            f"浓度 {i + 1} (mg/L)", min_value=0.0, max_value=100000.0,
            value=0.0, step=10.0, key=f"pollutant_conc_{industry}_{i}_v2")
        conc_v = float(concentration or 0.0)
        if name == "（未选）" or conc_v <= 0:
            detail_empty = True
        user_rows.append({
            "name": name if name != "（未选）" else "",
            "concentration": conc_v,
        })
    if int(pollutant_count) > 0 and detail_empty:
        st.warning("已展开明细但未填浓度，将回退到该行业典型 5 种污染物分摊。")

    st.divider()
    flow_rate = st.number_input(
        "处理水量 (t/day)", min_value=0.0, max_value=200000.0,
        value=2000.0, step=50.0, key="flow_rate_v2")
    if float(flow_rate) <= 0:
        st.error("处理水量不能为 0。")
    target_removal_pct = st.number_input(
        "目标 COD 去除率 (%)", min_value=10.0, max_value=99.0,
        value=90.0, step=1.0, key="target_removal_pct")
    st.caption("按这个去除率来选塔的大小。")

    st.divider()
    st.subheader("强化技术条件")
    cat_labels = [x[0] for x in CATALYST_OPTIONS]
    pack_labels = [x[0] for x in PACKING_OPTIONS]
    bub_labels = [x[0] for x in BUBBLE_OPTIONS]
    cat_zh = st.selectbox("催化剂类型", cat_labels, key="catalyst_type_v1")
    pack_zh = st.selectbox("催化剂颗粒及堆积", pack_labels, key="packing_type_v1")
    bub_zh = st.selectbox("气泡大小", bub_labels, key="bubble_type_v1")
    catalyst_bin = dict(CATALYST_OPTIONS)[cat_zh]
    packing_bin = dict(PACKING_OPTIONS)[pack_zh]
    bubble_bin = dict(BUBBLE_OPTIONS)[bub_zh]
    st.caption("默认: 负载型金属氧化物 + 固定床 2-5 mm + 微米气泡, 三项倍率均为 1。")

    st.divider()
    status = backend_status()
    if status.get("deepseek"):
        st.success("DeepSeek API 已配置")
    elif not status.get("qwen"):
        st.warning("未配置 LLM API Key, 报告将由本地公式生成")

# ---------------- 主界面: ThOD 换算 ----------------
pollutants, fill_mode, fill_note = resolve_pollutants(
    industry, float(target_cod), user_rows)
resolved_cod = sum(p["concentration"] * p["thod"] for p in pollutants)
if fill_mode == "overflow":
    total_cod = resolved_cod
elif float(target_cod) > 0:
    total_cod = float(target_cod)
else:
    total_cod = resolved_cod
flow_m3h = flow_rate / 24.0
daily_cod_load = total_cod * flow_rate / 1000.0   # kg COD/day

st.info(
    f"当前工况：{industry}，每天 {float(flow_rate):.0f} 吨，"
    f"进水 COD {float(target_cod):.0f} mg/L，目标去掉 {float(target_removal_pct):.0f}%。"
    "要修改这些数，请打开左侧「水质工况输入」。手机上点左上角箭头即可打开。"
)
if float(target_cod) <= 0 and fill_mode == "typical_top5":
    st.warning("进水 COD 未测，本次采用示例值 500 mg/L。")
elif fill_mode == "typical_top5":
    st.caption("各污染物浓度不是逐项实测，是按该行业常见比例，从进水 COD 分摊得到的。")

st.subheader("水质概况")
if fill_note and fill_mode == "overflow":
    st.error(
        f"你填写的污染物加起来，COD 已经高于 {float(target_cod):.0f} mg/L，"
        f"后面按 {total_cod:.0f} mg/L 计算。"
    )
col1, col2, col3, col4 = st.columns(4)
col1.metric("设计 COD", f"{total_cod:.1f} mg/L")
col2.metric("处理水量", f"{flow_rate:.0f} t/d")
col3.metric("日 COD 负荷", f"{daily_cod_load:.1f} kg/d")
col4.metric("污染物种类", f"{len(pollutants)} 种")
st.caption(f"每小时大约处理 {flow_m3h:.1f} m³。当前行业：{industry}。")
_ens = tuple(str(p.get("en") or "") for p in pollutants if p.get("en"))
_iid = UI_INDUSTRIES.get(industry, "")
try:
    _k_pair = mean_base_k(pollutants, _iid)
except TypeError:
    _k_pair = mean_base_k(pollutants)
_kinfo_view = enhance_k(*_k_pair, catalyst_bin, packing_bin, bubble_bin)
_kinfo_view["k_basis"] = "本次设计污染物按 COD 贡献加权，再乘技术倍率"

inputs_ok = float(flow_rate) > 0 and total_cod > 0
_rec_view = None
_inv_view = None
_econ_view = None
_path_view = None

if inputs_ok:
    with st.spinner("正在按水量和去除率选择塔的尺寸..."):
        _rec_view = cached_recommend(
            float(flow_rate), float(_kinfo_view["k1_base"]),
            float(_kinfo_view["k2_base"]), float(total_cod),
            float(_kinfo_view["k_scale"]),
            float(target_removal_pct) / 100.0, "crn-target-v2")
if _rec_view:
    if _rec_view.get("fallback"):
        st.info("未找到流场模型权重，塔的尺寸和费用按当前水量与去除要求估算，算法写在报告里。")
    try:
        _sol_now = solve_n_cstr(
            hrt_min=float(_rec_view["hrt_min"]),
            k1=float(_kinfo_view["k1_base"]),
            k2=float(_kinfo_view["k2_base"]),
            initial_cod=max(float(total_cod), 1e-6),
            n_cstr=float(_rec_view["n_cstr"]),
            k_scale=float(_kinfo_view["k_scale"]))
        _rec_view["crn"] = _sol_now
        _rec_view["cod_removal"] = float(_sol_now["final_cod_removal_rate"])
    except Exception:
        pass
    crn_pct = float(_rec_view["cod_removal"]) * 100.0
    formula_pct = float(_rec_view.get("formula_removal") or 0.0) * 100.0
    target_frac = float(target_removal_pct) / 100.0
    best_grid = float(_rec_view.get("best_removal_in_grid") or _rec_view["cod_removal"])
    missed = crn_pct + 1e-6 < float(target_removal_pct)
    if missed:
        gap_v = float(_rec_view.get("vol_gap_m3") or 0.0)
        st.error(
            f"按现在能搜到的塔，COD 大约能去掉 {crn_pct:.0f}%，"
            f"还没有达到你填的 {target_removal_pct:.0f}%。"
            f"大约还要再增加 {gap_v:.0f} m³ 的容积。"
        )
    st.subheader("推荐的反应塔")
    n_u = int(_rec_view["n_units"])
    _crn = _rec_view.get("crn") or {}
    _cod_out = _crn.get("final_cod")
    target_out = float(total_cod) * (1.0 - float(target_removal_pct) / 100.0)
    out_show = f"{float(_cod_out):.1f}" if _cod_out is not None else "—"
    reach = "达到目标" if not missed else "没有达到目标"
    st.markdown(
        f"建议 {n_u} 座并联，单塔高 {_rec_view['H_m']:.2f} m、直径 {_rec_view['D_m']:.2f} m。"
        f"目标出水约 {target_out:.1f} mg/L，预测出水约 {out_show} mg/L，"
        f"去除率 {crn_pct:.1f}%，{reach}。"
    )
    bed_pct = float(_rec_view["bed_frac"]) * 100.0
    with st.expander("查看计算依据", expanded=False):
        st.markdown(
            f"水同时进入这 {n_u} 座塔，不是一座接一座串联。\n\n"
            f"每座塔下部约 {bed_pct:.0f}% 的高度装填催化剂，床层高 {_rec_view['bed_h_m']:.2f} m。\n\n"
            f"停留时间约 {_rec_view['hrt_min']:.0f} 分钟："
            f"总容积 {_rec_view['total_geom_vol_m3']:.1f} m³，"
            f"除以每小时水量 {_rec_view['ql_total_m3h']:.1f} m³，再乘 60。\n\n"
            f"气体通过塔内的压降约 {_rec_view['dp_kpa']:.0f} kPa。"
            f"每座进水约 {_rec_view['Ql_m3h']:.1f} m³/h，"
            f"{n_u} 座合计进气约 {n_u * float(_rec_view['Qg_m3h']):.0f} m³/h。\n\n"
            f"上面的出水 COD 是整股废水的预测，和后面每种污染物自己的去除率不是同一个数。"
        )
    _meets_target = not missed
    _econ_view = estimate_economics(
        float(flow_rate), float(total_cod),
        design_removal=float(_rec_view["cod_removal"]),
        hrt_min=float(_rec_view["hrt_min"]),
        volume_m3=float(_rec_view["total_geom_vol_m3"]),
        bed_frac=float(_rec_view["bed_frac"]),
        n_units=n_u,
        qg_unit_m3h=float(_rec_view["Qg_m3h"]),
    )
    try:
        _path_view = build_pathway_block(pollutants, _rec_view, _kinfo_view)
    except Exception as path_err:
        logger.exception("降解路径图生成失败")
        st.error(f"降解路径图没有画出来：{path_err}")
        _path_view = None
    if _path_view and _path_view.get("network"):
        st.subheader("降解路径")
        st.caption(
            "这几种污染物画在同一张图上。箭头上的数表示这一步反应的快慢，单位是 1/min。"
            "几条箭头指向同一种物质，表示它们会生成相同的中间产物。"
        )
        st.image(_path_view["network"], caption="污染物降解路径图")
        zoom_l, table_l = st.columns(2)
        with zoom_l:
            with st.expander("放大查看", expanded=False):
                st.image(_path_view["network"], caption="污染物降解路径图")
        with table_l:
            with st.expander("查看数据表", expanded=False):
                st.table(_path_view.get("edge_rows") or [])
    if _path_view and _path_view.get("png"):
        st.subheader("浓度沿塔高怎么变")
        st.caption(
            "横轴是塔的高度，纵轴是这种污染物还剩下的浓度。"
            "下表是每种污染物本身的预测出水，不是整股废水的 COD。"
        )
        st.image(_path_view["png"], caption="沿塔高的污染物浓度变化图")
        zoom_h, table_h = st.columns(2)
        with zoom_h:
            with st.expander("放大查看", expanded=False):
                st.image(_path_view["png"], caption="沿塔高的污染物浓度变化图")
        with table_h:
            with st.expander("查看数据表", expanded=False):
                st.table(_path_view.get("conc_rows") or [])

if inputs_ok and _rec_view:
    _inv_view = cached_inverse_k(
        float(flow_rate), float(total_cod),
        float(target_removal_pct) / 100.0, _iid, _ens,
        float(_kinfo_view["k_scale"]),
        float(_rec_view["hrt_min"]), float(_rec_view["n_cstr"]))
if _inv_view and not _inv_view.get("reachable"):
    st.warning("按现在的停留时间，还不容易达到你填的去除率。")

_cmp = metrics_table()
if not _cmp.empty:
    with st.expander("候选模型比较（留出集参与选型）", expanded=False):
        st.caption(
            "这些模型用留出的一部分数据来比较，并选用了分数最高的一个。"
            "同一批数据既参与挑选又用来报成绩，换到新的工况时，表现可能没有这里看起来那么好。"
        )
        st.dataframe(_cmp, width="stretch", hide_index=True)

with st.expander("各污染物浓度", expanded=True):
    st.table([{
        "污染物": p["name"],
        "浓度 (mg/L)": round(p["concentration"], 2),
        "理论耗氧量折算 (mg O₂/L)": round(p["concentration"] * p["thod"], 2),
        "占 COD": f"{(p['concentration'] * p['thod'] / total_cod * 100) if total_cod else 0:.1f}%",
        "来源": {"user": "用户输入", "typical_top5": "行业估算", "associated": "差额补全"}.get(
            p.get("source", ""), "行业估算"),
    } for p in pollutants])

if _econ_view:
    st.subheader("已列三项运行成本")
    e1, e2, e3, e4 = st.columns(4)
    e1.metric("电费", f"{_econ_view['elec_cost']:.2f} 元/吨")
    e2.metric("液氧", f"{_econ_view['lox_cost']:.2f} 元/吨")
    e3.metric("催化剂", f"{_econ_view['catalyst_cost']:.2f} 元/吨")
    e4.metric("三项合计", f"{_econ_view['total_cost']:.2f} 元/吨")
    pb = _econ_view.get("payback_years")
    if pb is None:
        pay_line = "按当前收费 15 元/吨，三项成本已高于收入。按一年 330 天估算，设备投资收不回来。"
    else:
        pay_line = (
            f"设备投资约 {_econ_view['capex_wan']:.1f} 万元，只含塔体和臭氧设备。"
            f"按收费 15 元/吨、一年 330 天估算，回收期约 {pb:.1f} 年。"
        )
    if not _meets_target:
        pay_line = "这个方案没有达到去除目标，费用不能和已经达标的方案直接比较。" + pay_line
    st.caption("只包括电费、液氧和催化剂，不含人工和维护。" + pay_line)

st.divider()
st.subheader("设计与运行成本估算报告")
left, right = st.columns([1, 2])
with left:
    generate = st.button(
        "生成设计与运行成本估算报告", type="primary",
        width="stretch", disabled=not inputs_ok)
with right:
    st.caption("报告说明水质、降解路径、浓度变化和费用。")

if not inputs_ok:
    st.info("请填写大于 0 的处理水量和 COD（或污染物浓度）后生成报告。")
elif generate and not _rec_view:
    st.error("结构计算失败，无法生成报告。请检查水量和 COD 后重试。")

if generate and inputs_ok and _rec_view and _econ_view:
    try:
        rec = _rec_view
        econ = _econ_view
        kinfo = _kinfo_view
        crn_pct = float(rec["cod_removal"]) * 100.0
        formula_pct = float(rec.get("formula_removal") or 0.0) * 100.0
        expected_removal = (
            f"{crn_pct:.1f}% (CRN，HRT {rec['hrt_min']:.2f} min，"
            f"N={int((rec.get('crn') or {}).get('n_cstr') or round(rec['n_cstr']))})"
        )
        thod_shares = thod_share_text(pollutants, total_cod)
        o3_eq = o3_equation_text(econ, total_cod)
        pb_eq = payback_equation_text(econ)
        context = {
            "industry": industry,
            "flow_rate": flow_rate,
            "total_cod": total_cod,
            "pollutants": pollutants,
            "expected_removal": expected_removal,
            "catalyst_label": kinfo["catalyst_label"],
            "packing_label": kinfo["packing_label"],
            "bubble_label": kinfo["bubble_label"],
            "econ": econ,
            "thod_shares": thod_shares,
            "o3_eq": o3_eq,
            "payback_eq": pb_eq,
            "formula_pct": formula_pct,
            "removal_pct": crn_pct,
            "target_pct": float(target_removal_pct),
            "meets_target": bool(_meets_target),
            "outlet_cod": float(_cod_out) if _cod_out is not None else None,
            "D_m": float(rec["D_m"]),
            "H_m": float(rec["H_m"]),
            "cod_note": (
                "进水 COD 未测，本次采用示例值 500 mg/L。"
                if float(target_cod) <= 0 else
                "各污染物浓度不是逐项实测，是按该行业常见比例从进水 COD 分摊得到的。"
                if fill_mode == "typical_top5" else
                "表里有的浓度是填写的，不够的部分按该行业常见污染物补上。"
                if fill_mode == "associated" else ""
            ),
        }
        with st.status("正在生成报告...", expanded=False) as status_box:
            pathway = _path_view or build_pathway_block(pollutants, rec, kinfo)
            context["pathway_md"] = pathway["md"]
            report_md = sanitize_report(mock_llm_call("", context))
            images = {
                "height": pathway.get("png") or b"",
                "network": pathway.get("network") or b"",
            }
            docx = markdown_to_docx_bytes(report_md, images)
            status_box.update(label="报告生成完成", state="complete")
        st.session_state["saved_report"] = {
            "md": report_md,
            "docx": docx,
            "png": images["height"],
            "network": images["network"],
            "name": f"ozonation_report_{industry}_{int(flow_rate)}tpd.docx",
            "econ": econ,
            "geom": {
                "D_m": float(rec["D_m"]),
                "H_m": float(rec["H_m"]),
                "bed_frac": float(rec.get("bed_frac") or 0.0),
                "n_units": int(rec.get("n_units") or 1),
                "liquid_m3h": float(rec.get("Ql_m3h") or 0.0),
                "gas_m3h": float(rec.get("Qg_m3h") or 0.0),
            },
        }
    except Exception as err:
        logger.exception("生成报告失败")
        st.error(f"生成报告失败：{err}")

def _show_report(md: str, images: Dict[str, bytes]) -> None:
    pieces = re.split(r"\[\[IMG:([A-Za-z0-9_-]+)\]\]", md)
    captions = {"network": "污染物降解路径", "height": "沿塔高的浓度变化"}
    for i, piece in enumerate(pieces):
        if i % 2 == 0:
            if piece.strip():
                st.markdown(piece)
        else:
            blob = images.get(piece) or b""
            if blob:
                st.image(blob, caption=captions.get(piece, ""))


saved = st.session_state.get("saved_report")
if saved:
    st.caption("再次点击生成并且成功后，才会换成新的一份。")
    _show_report(saved["md"], {
        "height": saved.get("png") or b"",
        "network": saved.get("network") or b"",
    })
    st.download_button(
        "下载报告 (Word)", data=saved["docx"],
        file_name=saved["name"],
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        key="dl_report_main")
    geom = saved.get("geom") or {}
    if geom:
        st.divider()
        need_cad = st.radio(
            "是否需要该反应器的 CAD 图纸？",
            ["暂不需要", "需要"],
            horizontal=True,
            key="need_cad_v1",
        )
        st.caption(
            f"图纸画出并列 {geom['n_units']} 座的布置，并给出一座典型塔的主视图。"
            f"单座直径 {geom['D_m']:.2f} m，高度 {geom['H_m']:.2f} m。"
        )
        if need_cad == "需要":
            dxf_name = f"reactor_{int(geom['n_units'])}x_D{geom['D_m']:.2f}_H{geom['H_m']:.2f}.dxf"
            st.download_button(
                "下载 CAD 图纸 (DXF)",
                data=dxf_bytes(
                    geom["D_m"], geom["H_m"], geom["bed_frac"],
                    geom.get("liquid_m3h") or 0.0,
                    geom.get("gas_m3h") or 0.0,
                    int(geom.get("n_units") or 1)),
                file_name=dxf_name,
                mime="application/dxf",
                key="dl_dxf")

st.markdown(
    '<div style="text-align:center;color:#64748b;font-size:0.85rem;padding:1.2rem 0 0.4rem;">'
    '<a href="https://beian.miit.gov.cn/" target="_blank" rel="noopener" '
    'style="color:#64748b;">京ICP备2026040395号-1</a></div>',
    unsafe_allow_html=True,
)
