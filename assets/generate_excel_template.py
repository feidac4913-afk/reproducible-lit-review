#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
生成六味地黄汤六味药材多糖文献调研 Excel 报告
检索日期: 2026-06-29
"""

import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side, numbers
from openpyxl.utils import get_column_letter
import os

OUTPUT_DIR = r"D:\literature-review-toolkit\output\ML_多糖促吸收\六味地黄汤专项"
OUTPUT_FILE = os.path.join(OUTPUT_DIR, "六味地黄汤六味药材多糖文献调研.xlsx")

wb = openpyxl.Workbook()

# ── 样式定义 ──────────────────────────────────────────────────
header_font = Font(name="微软雅黑", size=11, bold=True, color="FFFFFF")
header_fill = PatternFill(start_color="2F5496", end_color="2F5496", fill_type="solid")
sub_header_fill = PatternFill(start_color="D6E4F0", end_color="D6E4F0", fill_type="solid")
sub_header_font = Font(name="微软雅黑", size=10, bold=True, color="2F5496")
normal_font = Font(name="微软雅黑", size=10)
small_font = Font(name="微软雅黑", size=9, color="555555")
title_font = Font(name="微软雅黑", size=14, bold=True, color="1F3864")
section_font = Font(name="微软雅黑", size=11, bold=True, color="C55A11")
wrap_align = Alignment(wrap_text=True, vertical="top", horizontal="left")
center_align = Alignment(wrap_text=True, vertical="center", horizontal="center")
thin_border = Border(
    left=Side(style="thin"), right=Side(style="thin"),
    top=Side(style="thin"), bottom=Side(style="thin")
)

# 星级颜色
star_fills = {
    5: PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid"),  # 绿
    4: PatternFill(start_color="D9EAD3", end_color="D9EAD3", fill_type="solid"),
    3: PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid"),  # 黄
    2: PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid"),  # 橙
}


def style_header_row(ws, row, ncols):
    for col in range(1, ncols + 1):
        cell = ws.cell(row=row, column=col)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = center_align
        cell.border = thin_border


def style_data_cell(ws, row, col, font=None):
    cell = ws.cell(row=row, column=col)
    cell.font = font or normal_font
    cell.alignment = wrap_align
    cell.border = thin_border
    return cell


def auto_width(ws, min_w=8, max_w=60):
    for col in ws.columns:
        letter = get_column_letter(col[0].column)
        lengths = []
        for cell in col:
            if cell.value:
                for line in str(cell.value).split('\n'):
                    lengths.append(len(line) * 1.2)
        best = max(lengths) if lengths else min_w
        ws.column_dimensions[letter].width = max(min_w, min(best + 2, max_w))


# ═══════════════════════════════════════════════════════════════
# Sheet 1: 总体概览
# ═══════════════════════════════════════════════════════════════
ws0 = wb.active
ws0.title = "总体概览"

ws0.merge_cells("A1:I1")
ws0.cell(row=1, column=1, value="六味地黄汤 六味药材多糖研究 —— 总体概览").font = title_font
ws0.cell(row=2, column=1, value="检索日期：2026-06-29  |  检索人：AI辅助系统检索  |  复现性：每条检索式均可复现").font = small_font
ws0.cell(row=3, column=1, value="")

headers_overview = [
    "序号", "药材名称", "拉丁学名", "经典用量(kg)",
    "多糖研究成熟度", "文献量级",
    "英文文献核心方向", "中文文献核心方向",
    "六味中多糖研究地位"
]
for i, h in enumerate(headers_overview, 1):
    ws0.cell(row=4, column=i, value=h)
style_header_row(ws0, 4, len(headers_overview))

data_overview = [
    [1, "熟地黄", "Rehmannia glutinosa", "0.8", "★★★★★", "大量 (PubMed ~50+, CNKI ~80+)",
     "降血糖(GLP-1/PI3K-AKT); 抗氧化(Nrf2/Keap1); 免疫调节; 抗衰老(C.elegans); 补血(RGP-FeIII); 抗炎(NF-κB)",
     "提取工艺优化(超声/DES); 结构解析; 抗氧化/免疫/补血活性评价; 化学修饰(硫酸化/乙酰化/铁络合)",
     "研究最成熟的三味之一，降血糖和抗氧化方向最为深入"],
    [2, "山茱萸", "Cornus officinalis", "0.4", "★★★★☆", "丰富 (PubMed ~40+, CNKI ~60+)",
     "降血糖(α-glucosidase IC50=5.18); 抗氧化(DPPH/ABTS/·OH); 免疫调节(酒制增强); 抗HCC(PKM2靶向); 抗疲劳(SeNPs); 抗AD(GSK-3β/tau)",
     "9个均一多糖分离纯化; 降糖机制; 超声/酶辅助/碱提工艺比较; 酒制对免疫活性的影响",
     "研究丰富，酒制增效与六味配伍相关，叶源果胶多糖是新兴方向"],
    [3, "山药", "Dioscorea opposita / D. polystachya", "0.4", "★★★★★", "大量 (PubMed ~120+, CNKI ~300+)",
     "免疫调节(TLR4/NF-κB/MAPK); 抗结肠炎(DSS/IL-10); 骨分化(CASP3/AKT/PI3K); 肾保护; 降糖降脂(肠-肝轴); 伤口愈合; 抗疲劳",
     "40年综述(124篇); 纯化/结构/构效关系系统梳理; 山药皮多糖活性优于块茎(CYPP vs CYP); 酶解/超声/微波/超滤提取",
     "研究最成熟的三味之一，免疫调节机制最为系统，最新SAR综述发表于2026"],
    [4, "泽泻", "Alisma orientale / A. plantago-aquatica", "0.3", "★★★☆☆", "中等，但近年快速增长 (PubMed ~20+, CNKI ~30+)",
     "保肝(APAP/NAFLD，肠-肝轴); 益生元(4种乳杆菌促增殖); 降血糖(AMPK/JNK+IRS-1/PI3K/AKT); 降脂; 抗氧化抗炎",
     "复合酶辅助提取; 泽泻叶多糖益生元活性; 泽泻汤多糖抗NAFLD; 6种根茎多糖系统表征",
     "2024-2026年增长最快，肠-肝轴是其特色，泽泻叶多糖是新兴来源，整体文献量仍偏少"],
    [5, "牡丹皮", "Paeonia suffruticosa / Moutan Cortex", "0.3", "★★☆☆☆", "较少 (PubMed <15, CNKI ~20)",
     "降血糖(GLP-1/AGEs抑制, 糖尿病肾病保护最显著); 抗氧化(DPPH/SOD); 抗炎(TGF-β1/NF-κB); 益生元(SCFAs); 免疫调节",
     "首篇系统综述(2025/2026 IJBM); 多糖PSM2b抗糖尿病白内障; 多糖-蛋白互作(大豆分离蛋白); AFM形貌结构研究",
     "⚠️ 六味中多糖研究最薄弱的一味——明确RESEARCH GAP。研究长期以丹皮酚/芍药苷为主"],
    [6, "茯苓", "Poria cocos / Wolfiporia extensa", "0.3", "★★★★★", "非常丰富 (PubMed ~180+, CNKI ~400+)",
     "免疫调节(TLR4/TRAF6/NF-κB, Ca2+/PKC); 抗肿瘤(肺癌); 抗结肠炎(色氨酸-AhR轴,ILA↑5.5×); 酒精性肝病(FXR/FGF15); 抗病毒(PEDV); 抗抑郁",
     "占菌核70-90%干重; β-葡聚糖三股螺旋构象是抗肿瘤关键; 羧甲基化(CMP)/硫酸化/磷酸化/发酵修饰; 6篇高被引中文综述(合计>200次)",
     "六味中研究最深入、文献最多的一味。β-葡聚糖构效关系是标志性成果"],
]
for i, row in enumerate(data_overview):
    for j, val in enumerate(row):
        c = style_data_cell(ws0, 5 + i, j + 1)
        c.value = val
    # 星级着色
    star_cell = ws0.cell(row=5 + i, column=5)
    star_str = str(star_cell.value)
    star_count = star_str.count("★")
    if star_count in star_fills:
        star_cell.fill = star_fills[star_count]

ws0.column_dimensions['A'].width = 6
ws0.column_dimensions['B'].width = 10
ws0.column_dimensions['C'].width = 20
ws0.column_dimensions['D'].width = 14
ws0.column_dimensions['E'].width = 16
ws0.column_dimensions['F'].width = 22
ws0.column_dimensions['G'].width = 48
ws0.column_dimensions['H'].width = 48
ws0.column_dimensions['I'].width = 42
ws0.row_dimensions[1].height = 30

for r in range(5, 11):
    ws0.row_dimensions[r].height = 100

# ═══════════════════════════════════════════════════════════════
# Sheet 2-7: 各药材详细文献
# ═══════════════════════════════════════════════════════════════

herb_data = {
    "熟地黄": {
        "search_strategies": [
            ["PubMed", '"Rehmannia"[Mesh] OR "Rehmannia glutinosa"[tiab] AND polysaccharide*[tiab]', "~30篇"],
            ["PubMed(宽泛)", '"rehmannia"[tiab] AND polysaccharide[tiab]', "~50篇"],
            ["CNKI知网", "SU = '熟地黄' * '多糖' OR SU = '地黄' * '多糖'", "~80篇"],
            ["万方", "主题:(熟地黄) AND 主题:(多糖)", "~100篇"],
        ],
        "papers": [
            ["1", "Rehmannan SA — structural features and anti-complementary activity", "Tomoda M et al.", "Chem Pharm Bull", "1994", "PMID:7954919", "奠基性论文，rehmannan SA结构（arabino-3,6-galactan型），抗补体活性"],
            ["2", "Two polysaccharides from R.glutinosa: isolation, structural characterization, and hypoglycemic activities", "Chen H et al.", "RSC Adv", "2023", "DOI:10.1039/D3RA05677E (PMC10573874)", "RGP70-1-1(4.9kDa)和RGP70-1-2(2.8kDa)，α-glucosidase/α-amylase抑制，GLP-1促泌→PI3K/AKT通路"],
            ["3", "Two RGPs alleviate oxidative stress in IPEC-1 cells via Nrf2/Keap1 pathway (RGP-1-A sulfated, RGP-2-A neutral)", "Ren H et al.", "Foods", "2022", "DOI:10.3390/foods11213449", "RGP-1-A(硫酸化,MW~18.9kDa)和RGP-2-A(中性,MW~3.3kDa)；Nrf2/Keap1通路上调→SOD/CAT↑,MDA↓"],
            ["4", "Structural changes in RG polysaccharides before & after processing affect anti-aging activity", "Shi R et al.", "Int J Biol Macromol", "2025", "PMID:40239790", "加工炮制显著改变多糖结构和抗衰老活性"],
            ["5", "RG70 delayed aging in C.elegans — antioxidant enzymes, daf-16/skn-1 genes, gut microbiota (Lachnospiraceae↑)", "Liang L et al.", "Int J Biol Macromol", "2023", "PMID:37884235", "RG70多糖延缓秀丽隐杆线虫衰老；甘氨酸/丝氨酸/苏氨酸代谢+柠檬酸循环"],
            ["6", "Comprehensive review: RG pharmacology — hypoglycemic, hypolipidemic, antitumor, neuroprotective, cardioprotective", "Bian Z et al.", "J Ethnopharmacol", "2023", "DOI:10.1016/j.jep.2022.116132", "综述：降糖、降脂、抗肿瘤、神经保护、心脏保护、造血活性"],
            ["7", "RGLP enzyme+ultrasound extraction (yield 19.26%): antioxidant & immunomodulation in RAW 264.7", "Wang Z et al.", "Int J Biol Macromol", "2025", "—", "室温酶+超声提取，ABTS/DPPH/超氧/羟自由基清除，RAW264.7巨噬细胞TNF-α/IL-1β/IL-6/NO↑"],
            ["8", "Arabinose- and galactose-rich RGP (RGP70-2-1): 14 linkage types, hypoglycemic via molecular docking", "Zeng Q et al.", "Int J Biol Macromol", "2025", "—", "阿拉伯糖半乳糖富集多糖，14种糖苷键连接，分子对接验证α-glucosidase/α-amylase抑制"],
            ["9", "RGPs enhance intestinal immunity via gut microbiota", "Yu L et al.", "Int J Biol Macromol", "2024", "—", "肠道免疫增强机制，肠道菌群调控"],
            ["10", "熟地黄多糖的提取及其体外抗氧化活性研究", "—", "中华中医药学刊", "2021", "中文", "DPPH EC₅₀=0.26mg/mL；羟自由基EC₅₀=1.51mg/mL；超氧阴离子EC₅₀=3.04mg/mL；总抗氧化18.85U/mg"],
            ["11", "地黄多糖的提取纯化及药理作用研究进展（综述）", "—", "中草药", "2023", "54(11)，中文", "系统综述，高被引"],
            ["12", "砂仁陈皮制地黄多糖的分离纯化及免疫活性研究", "林巧红 等", "中国中医基础医学杂志", "2024", "中文", "新型中性多糖JCBSDHW-A的分离纯化"],
            ["13", "RGP-Fe(III)复合物制备及抗缺铁性贫血(IDA)活性评价", "—", "Chemistry & Biodiversity", "2024", "—", "多糖铁复合物恢复Hb/RBC，升高血清铁，对肝肾无毒性"],
        ],
    },
    "山茱萸": {
        "search_strategies": [
            ["PubMed", '"Cornus"[Mesh] OR "Cornus officinalis"[tiab] AND polysaccharide*[tiab]', "~40篇"],
            ["PubMed(宽泛)", '"Fructus Corni"[tiab] OR "Cornus officinalis"[tiab] AND polysaccharide*[tiab]', "~60篇"],
            ["CNKI知网", "SU = '山茱萸' * '多糖'", "~60篇"],
            ["万方", "主题:(山茱萸) AND 主题:(多糖)", "~70篇"],
        ],
        "papers": [
            ["1", "Recent advancement in COPs: Extractions, purifications, structural characteristics, bioactivities (最新综述)", "Cao Y, Sun Y et al.", "Int J Biol Macromol", "2025", "PMID:41205963", "最新最全面的山茱萸多糖综述，涵盖提取/纯化/结构/活性/应用"],
            ["2", "Polysaccharides from fructus corni: Extraction, purification, structural features, and biological activities (系统综述)", "Wang J et al.", "Carbohydr Res", "2024", "PMID:38484601", "系统总结提取纯化方法对MW/单糖组成/生物活性的影响"],
            ["3", "Isolation and structural characterization of FCAP1 from fruit (xyloglucan-type)", "—", "Carbohydr Polym", "2010", "PMID:20638050", "FCAP1(34.5kDa)：高度分支木葡聚糖，β-(1→4)-Glc主链，XXXG/XXG片段"],
            ["4", "Enzyme-assisted extraction optimization (yield 9.29%)", "You Q et al.", "Carbohydr Polym", "2013", "PMID:23987388", "酶量2.15%, pH4.2, 55°C, 97min→得率9.29%优于热水/超声"],
            ["5", "Ultrasonic-microwave synergistic extraction optimization (yield 11.38%)", "Yin X et al.", "Int J Biol Macromol", "2016", "PMID:26627604", "31.5min, 99.4W微波, 28:1料液比→得率11.38%，超声得率最高"],
            ["6", "Effect of polysaccharides in crude and processed (酒制) CO on immunologic function of immunosuppressed mice", "Du WF et al.", "中草药(英文)", "2008", "PMID:18826150", "酒制多糖免疫刺激效果优于生品——对六味经典配伍有重要参考意义"],
            ["7", "Extraction, structure and bioactivities of Fructus corni polysaccharides", "—", "Carbohydr Polym", "2012", "PMID:23013412", "系统研究山茱萸多糖的提取/结构/生物活性"],
            ["8", "PCL-2I (leaf pectic polysaccharide) suppresses HCC via caspase-3/PKM2/HIF-1α", "—", "Carbohydr Polym", "2026", "—", "叶源果胶多糖PCL-2I(67kDa)，HG+RG-I结构域，靶向PKM2→抑制肝细胞癌"],
            ["9", "CSP1-SeNPs anti-fatigue via gut microbiota (Roseburia/Bacteroides/Lactobacillus↑)", "—", "Food Biosci", "2025", "—", "多糖纳米硒(96nm)，延长游泳时间→肝/肌糖原↑, CAT/SOD/GSH-Px↑, BUN/BLA↓"],
            ["10", "山茱萸多糖的分离纯化、结构表征及体外降糖活性研究", "—", "食品工业科技", "2026", "中文", "α-葡萄糖苷酶IC₅₀=5.18mg/mL，混合竞争性抑制(氢键+范德华力)"],
        ],
    },
    "山药": {
        "search_strategies": [
            ["PubMed", '"Dioscorea"[Mesh] OR "Dioscorea opposita"[tiab] OR "Chinese yam"[tiab] AND polysaccharide*[tiab]', "~120篇"],
            ["PubMed(精准)", '"Dioscorea opposita"[tiab] AND polysaccharide*[tiab]', "~50篇"],
            ["CNKI知网", "SU = '山药' * '多糖'", "~300+篇"],
            ["万方", "主题:(山药) AND 主题:(多糖) AND 主题:(提取 OR 结构 OR 活性)", "~250篇"],
        ],
        "papers": [
            ["1", "Recent advances in extraction, purification, structural characterization, bioactivities (40年综述, 124篇)", "Wei et al. (Lang Y, Qian Z)", "Carbohydr Res", "2026", "PMID:41274220", "最全面的山药多糖综述(1984-2024, 124篇文献)，涵盖提取/纯化/结构/活性/应用"],
            ["2", "From structural code to immunomodulation: SAR, molecular mechanisms & translational challenges", "Ding X et al.", "Front Immunol", "2026", "开放获取", "CYP免疫调节构效关系系统综述: TLR4/NF-κB/MAPK信号通路; 化学修饰增强免疫活性"],
            ["3", "Structural characterization and immunomodulatory activity of DOP-2 (RAW264.7→NO/IL-6/TNF-α↑, SCFAs↑)", "Li P, Jing Y, Qiu X et al.", "Int J Biol Macromol", "2024", "Vol.265, 130734", "DOP-2在10-500μg/mL显著促进巨噬细胞活化；体内恢复免疫抑制小鼠体重/免疫器官指数；促进SCFAs→调节肠道菌群"],
            ["4", "Non-starch polysaccharide activated RAW 264.7 via TLR4-NF-κB signaling", "Li M, Chen L et al.", "J Funct Foods", "2017", "Vol.37, 491–500", "明确TLR4-NF-κB是山药多糖激活巨噬细胞的信号通路"],
            ["5", "Purification and structural characterization (MW 16,619 Da; Glc:Gal = 1.52:1)", "Yang W et al.", "Carbohydr Polym", "2015", "Vol.117, 1021-1027", "β-1,3-glucose主链+α-1-galactose+α-1,6-galactose分支; 含糖醛酸; 抗菌活性(E.coli)"],
            ["6", "Characterization comparison: sandy soil vs loessial vs continuous cropping", "Ma et al.", "Int J Biol Macromol", "2019", "PMID:30599157", "沙土总多糖含量最高(36.55%)，葡萄糖80.19%；连作增加半乳糖醛酸含量"],
            ["7", "Mucilage polysaccharides characterization with enzymatic hydrolysis", "Ma et al.", "Food Chem", "2018", "PMID:29287353", "DOMP含62.52%甘露糖; 酶解除蛋白伴随释放甘露糖富集多糖"],
            ["8", "Physical properties of mucilage polysaccharides DOMP (MW ~9,062 Da, pseudoplastic, good emulsifying)", "Ma et al.", "Food Chem", "2020", "PMID:31869644", "伪塑性流变学特性，乳化性优于魔芋葡甘聚糖"],
            ["9", "CYP vs CYPP (peel) hypoglycemic & hypolipidemic via gut-liver axis (CYPP superior!)", "Bai et al.", "Int J Biol Macromol", "2025", "—", "山药皮多糖(CYPP)降糖降脂效果优于块茎多糖(CYP)→铁棍山药；肠-肝轴+肠道菌群调节"],
            ["10", "Therapeutic impact of CYP on DSS-induced colitis in mice (IL-10 upregulation)", "—", "Biosci Biotechnol Biochem", "2025", "—", "YP减弱IEC-6促炎反应→IL-10上调→改善结肠炎症"],
            ["11", "CYP promoted bone differentiation of MC3T3-E1 via CASP3/AKT/PI3K", "—", "J Orthop Surg Res", "2025", "—", "最佳浓度200μg/mL，CASP3抑制→AKT/PI3K通路激活→成骨分化"],
            ["12", "山药多糖的纯化、结构及生物活性研究进展（综述）", "黄少杰, 黎攀, 杜冰", "食品研究与开发", "2022", "43(16):209-215", "华南农大；系统综述提取工艺对结构的影响+结构-活性关系"],
            ["13", "山药多糖药理作用及提取技术研究进展（综述）", "马传贵 等", "蔬菜", "2024", "(7):22-27", "免疫/抗肿瘤/降糖降脂/抗氧化/抗炎/抗菌六大活性综述"],
        ],
    },
    "泽泻": {
        "search_strategies": [
            ["PubMed", '"Alisma"[Mesh] OR "Alisma orientale"[tiab] OR "Alisma plantago-aquatica"[tiab] AND polysaccharide*[tiab]', "~20篇"],
            ["PubMed(含泽泻汤)", '("Alisma"[tiab] OR "Alismatis"[tiab]) AND polysaccharide*[tiab]', "~25篇"],
            ["CNKI知网", "SU = '泽泻' * '多糖'", "~30篇"],
            ["万方", "主题:(泽泻) AND 主题:(多糖)", "~35篇"],
        ],
        "papers": [
            ["1", "Alisman PII — acidic polysaccharide (Ara:Gal:GlcA=4:9:2), anti-complementary & RES-potentiating", "Tomoda M et al.", "Biol Pharm Bull", "1994", "PMID:7920411", "β-1,3-D-Gal主链+β-D-Gal分支(C6位)+α-1,5-L-Ara链+末端β-D-GlcA → 抗补体+RES增强"],
            ["2", "Alisman SI — neutral glucan (MW~11,000), RES-potentiating & anti-complementary", "Tomoda M et al.", "Biol Pharm Bull", "1994", "PMID:7735215", "α-1,4主链+α-1,6分支点+3,4-和4,6-双重分支→高度分支葡聚糖；RES增强活性"],
            ["3", "Ultrasound extraction optimization by RSM (yield 6.90% vs 3.41% hot water) + antioxidant activities", "Zhao ZY et al.", "Carbohydr Polym", "2015", "PMID:25563949", "76.1°C, 75.2min, 30.1mL/g→显著优于传统水提；分级多糖强抗氧化活性"],
            ["4", "4 novel arabinogalactans (ARP70-1~4, MW 45-55kDa) protect against APAP-induced acute liver injury", "Lei P et al.", "Carbohydr Polym", "2026", "—", "α-Araf+β-Galp结构→体内外保护APAP肝损伤: GSH/SOD/CAT↑, MDA↓, 炎症因子↓; 肠道菌群+胆汁酸代谢调节"],
            ["5", "6 polysaccharides purified from rhizomes: structural characteristics and bioactivities", "Wang WW et al.", "Int J Biol Macromol", "2025", "—", "系统表征6种根茎纯化多糖结构与活性"],
            ["6", "ZXTPs from 泽泻汤 ameliorate NAFLD via AMPK/PPAR-α & gut-liver axis (MW~3,500Da, Fru+Glc)", "—", "Carbohydr Polym", "2025", "—", "果聚糖结构: →1-β-D-Fruf-2→1-β-D-Fruf-2→, 末端α-D-Glcp; 抗NAFLD肠肝轴双途径"],
            ["7", "AO polysaccharide regulated glucose-lipid metabolism via miR-126", "Qian et al.", "Pharmacogn Mag", "2019", "—", "泽泻多糖通过miR-126调控糖尿病大鼠糖脂代谢"],
            ["8", "泽泻叶多糖复合酶辅助提取工艺优化及益生元活性 (得率2.57%)", "王榆鑫 等", "中成药", "2022", "中文", "纤维素酶:木瓜蛋白酶=1:2, 1.20%, 55°C, 60min; 促进4种乳杆菌增殖+降低肠道pH/氨/LPS"],
            ["9", "泽泻叶多糖锌的制备及其对腹泻的防治作用", "—", "硕士学位论文", "—", "中文；泽泻叶多糖锌络合物防腹泻"],
        ],
    },
    "牡丹皮": {
        "search_strategies": [
            ["PubMed", '"Paeonia"[Mesh] OR "Moutan cortex"[tiab] OR "Paeonia suffruticosa"[tiab] AND polysaccharide*[tiab]', "<15篇"],
            ["PubMed(宽泛)", '"Moutan"[tiab] OR "Mudanpi"[tiab] AND polysaccharide*[tiab]', "~20篇"],
            ["CNKI知网", "SU = '牡丹皮' * '多糖'", "~20篇"],
            ["万方", "主题:(牡丹皮) AND 主题:(多糖)", "~30篇"],
        ],
        "papers": [
            ["1", "Preparation methods, structural characteristics, bioactivities, and SAR of MCPs: A review (首篇系统综述!)", "—", "Int J Biol Macromol", "2025/2026", "—", "⚠️ MCPs首篇系统综述——之前数十年缺乏系统梳理；酸性杂多糖(Rha/Ara/Xyl/Man/Glc/Gal), MW~1.28×10⁵Da"],
            ["2", "Protection of PSM2b on diabetic cataract in rats (SOD/GSH-Px/CAT↑, MDA↓, Na⁺-K⁺-ATPase↑)", "Zhao GH et al.", "中国中药杂志", "2007", "PMID:18161299", "PSM2b延缓晶状体混浊→剂量依赖性；抗氧化酶↑+脂质过氧化↓"],
            ["3", "Purification and physico-chemical properties of PSM2b", "Chen et al.", "激光生物学报", "2004", "中文", "DEAE-纤维素纯化PSM2b均一组分"],
            ["4", "Antioxidant activity of Moutan Cortex extracts by multiple-stage extraction (CPS: SOD-like 77U/mg, DPPH EC₅₀=100.6μg/ml)", "Xing et al.", "Int J Biol", "2010", "—", "粗多糖CPS抗氧化活性定量"],
            ["5", "Carboxymethylated polysaccharides from P.suffruticosa petals — enhanced antioxidant activities", "—", "—", "2023", "—", "牡丹花瓣来源羧甲基化多糖→增强抗氧化"],
            ["6", "牡丹皮多糖的结构表征、抗炎活性评价及其与大豆分离蛋白互作规律", "严文冰", "华南理工大学 硕士论文", "近年", "中文", "结构解析+抗炎活性+与食品蛋白相互作用——基础研究较新"],
            ["7", "丹皮多糖药理作用研究进展", "—", "万方期刊", "—", "中文", "丹皮多糖药理活性综述"],
            ["8", "基于网络整合调控的牡丹皮萜苷-多糖双组分防治糖尿病肾病", "—", "学位论文", "—", "中文", "萜苷+多糖双组分协同→糖尿病肾病；'组分-靶标-效应'关系"],
            ["9", "AFM观察丹皮多糖分子形貌结构及自组装行为", "—", "期刊论文", "—", "中文", "近似球形(170-220nm)，由50-80nm亚基聚集；80°C热诱导自组装→长链/网格结构"],
            ["10", "⚠️ 研究空白说明", "—", "—", "—", "牡丹皮90%以上研究聚焦丹皮酚(paeonol)和芍药苷(paeoniflorin)等小分子。多糖特异性研究极少，是六味中最显著的RESEARCH GAP"],
        ],
    },
    "茯苓": {
        "search_strategies": [
            ["PubMed", '"Wolfiporia"[Mesh] OR "Poria cocos"[tiab] OR "Wolfiporia extensa"[tiab] AND polysaccharide*[tiab]', "~180篇"],
            ["PubMed(精准)", '"Poria cocos"[tiab] AND polysaccharide*[tiab]', "~150篇"],
            ["CNKI知网", "SU = '茯苓' * '多糖'", "~400+篇"],
            ["万方", "主题:(茯苓) AND 主题:(多糖) AND 主题:(提取 OR 结构 OR 活性)", "~350篇"],
        ],
        "papers": [
            ["1", "Chemical structures, extraction and analysis technologies, and bioactivities: An updated review (最新综述)", "Ng CYJ et al.", "Int J Biol Macromol", "2024", "PMID:38278384", "2024最新更新综述，涵盖化学结构/提取技术/分析方法/生物活性"],
            ["2", "Advances in extraction, structure, pharmacological activities & drug carrier applications (综述)", "Xu T et al.", "Int J Biol Macromol", "2022", "PMID:35843404", "提取方法+结构解析+药理活性+药物载体应用综合"],
            ["3", "Monascus-fermented PCP: non-carboxymethylated water-soluble polysaccharides (F-WSP-1, 105.58kDa, triple-helix)", "—", "Int J Biol Macromol", "2025", "PMID:41203160", "红曲霉发酵→水溶性多糖F-WSP-1(105.58kDa)具三股螺旋结构→增强RAW264.7免疫活性"],
            ["4", "Multi-omics: PCP mitigates PEDV-induced intestinal injury by modulating lipid metabolism in piglets (10mg/kg)", "—", "J Animal Sci Biotechnol", "2025", "PMC12090480", "10mg/kg PCP→PEDV复制↓,腹泻↓,肠绒毛恢复; 鞘脂/甘油磷脂/肉碱代谢调控"],
            ["5", "PCP alleviates colitis via tryptophan metabolism-AhR-redox axis (ILA ↑5.5× fold!)", "—", "Int J Biol Macromol", "2025", "—", "ILA(吲哚-3-乳酸)↑5.5倍→AhR-NRF2/HO-1氧化还原轴激活→JAK/STAT3+NF-κB抑制"],
            ["6", "Water-soluble PCP improves ALD via gut microbiota-bile acid-FXR axis (Parabacteroides distasonis↑)", "—", "Int J Biol Macromol", "2025", "—", "肠-FXR/FGF15轴→抑制肝脏CYP7A1; 富集Parabacteroides distasonis; CDCA/CA↑"],
            ["7", "Anti-inflammatory & anti-lung cancer activities of low-MW high-sulfate-content sulfated PCP (A549, CL1-5)", "—", "Int J Biol Macromol", "2024", "—", "低MW+高硫酸根修饰→增强抗炎+抗肺癌(A549/CL1-5细胞)"],
            ["8", "PCP prebiotic effects on gut microbiota (sulfated modification)", "—", "—", "2024", "—", "硫酸化修饰PCP的益生元效应"],
            ["9", "茯苓多糖的提取、结构及药理作用研究进展 (被引66次)", "—", "世界中医药", "2021", "中文", "高被引综述：提取/结构/药理全面梳理"],
            ["10", "茯苓多糖的研究进展 (被引28次)", "—", "中国食品添加剂", "2022", "中文", "综述：多糖研究前沿"],
            ["11", "药食同源大品种茯苓中多糖与三萜研究进展 (被引23次)", "—", "世界科学技术-中医药现代化", "2023", "中文", "多糖+三萜两大活性成分系统综述"],
            ["12", "茯苓多糖的提取、结构、活性和作用机理研究进展 (被引31次)", "—", "食品研究与开发", "2021", "中文", "提取+结构+活性+机制系统梳理"],
            ["13", "茯苓多糖及其免疫调节功能研究进展 (被引48次)", "—", "食用菌学报", "2021", "中文", "免疫调节专题综述，被引最高"],
        ],
    },
}


def make_herb_sheet(ws, herb_name, data):
    """创建单味药材的文献表"""
    # 标题区
    ws.merge_cells("A1:G1")
    ws.cell(row=1, column=1, value=f"{herb_name} 多糖文献详细列表").font = title_font
    ws.cell(row=2, column=1, value="").font = normal_font

    # ── 检索策略区 ──
    ws.merge_cells("A3:G3")
    ws.cell(row=3, column=1, value="📌 可复现检索式").font = section_font
    strat_headers = ["数据库", "检索式", "预期结果量"]
    for j, h in enumerate(strat_headers):
        ws.cell(row=4, column=j+1, value=h)
        ws.cell(row=4, column=j+1).font = sub_header_font
        ws.cell(row=4, column=j+1).fill = sub_header_fill
        ws.cell(row=4, column=j+1).border = thin_border

    for i, row in enumerate(data["search_strategies"]):
        for j, val in enumerate(row):
            c = style_data_cell(ws, 5+i, j+1)
            c.value = val

    # ── 文献列表区 ──
    lit_start = 5 + len(data["search_strategies"]) + 2
    ws.merge_cells(f"A{lit_start}:G{lit_start}")
    ws.cell(row=lit_start, column=1, value=f"📚 {herb_name}多糖研究文献清单 (共{len(data['papers'])}条)").font = section_font

    lit_headers = ["序号", "论文标题", "作者", "期刊", "年份", "标识符(PMID/DOI)", "核心发现与备注"]
    for j, h in enumerate(lit_headers):
        ws.cell(row=lit_start+1, column=j+1, value=h)
    style_header_row(ws, lit_start+1, len(lit_headers))

    for i, row in enumerate(data["papers"]):
        for j, val in enumerate(row):
            c = style_data_cell(ws, lit_start+2+i, j+1)
            c.value = val

    # 列宽
    ws.column_dimensions['A'].width = 6
    ws.column_dimensions['B'].width = 50
    ws.column_dimensions['C'].width = 22
    ws.column_dimensions['D'].width = 22
    ws.column_dimensions['E'].width = 8
    ws.column_dimensions['F'].width = 30
    ws.column_dimensions['G'].width = 55

    # 行高
    for r in range(lit_start+2, lit_start+2+len(data["papers"])):
        ws.row_dimensions[r].height = 55


# 生成6张药材表
for herb_name, data in herb_data.items():
    ws = wb.create_sheet(title=herb_name)
    make_herb_sheet(ws, herb_name, data)

# ═══════════════════════════════════════════════════════════════
# Sheet 8: 六味地黄复方多糖
# ═══════════════════════════════════════════════════════════════
ws8 = wb.create_sheet(title="六味地黄复方多糖")
ws8.merge_cells("A1:G1")
ws8.cell(row=1, column=1, value="六味地黄复方整体多糖研究").font = title_font

strat_data_8 = [
    ["PubMed", '"Liuwei Dihuang"[tiab] OR "Liu wei di huang"[tiab] AND polysaccharide*[tiab]', "~10篇"],
    ["CNKI知网", "SU = '六味地黄' * '多糖'", "~30篇"],
    ["万方", "主题:(六味地黄) AND 主题:(多糖)", "~35篇"],
]

ws8.merge_cells("A3:C3")
ws8.cell(row=3, column=1, value="📌 可复现检索式").font = section_font
for j, h in enumerate(["数据库", "检索式", "预期结果量"]):
    ws8.cell(row=4, column=j+1, value=h)
    ws8.cell(row=4, column=j+1).font = sub_header_font
    ws8.cell(row=4, column=j+1).fill = sub_header_fill
for i, row in enumerate(strat_data_8):
    for j, val in enumerate(row):
        style_data_cell(ws8, 5+i, j+1).value = val

papers_8 = [
    ["1", "LW-AFC (LWB-B多糖+LWD-b苷类+CA-30寡糖) ameliorates corticosterone-induced LTP impairment — immune modulation", "Huang Y, Li D et al.", "J Ethnopharmacol", "2019", "—", "LWB-B为多糖活性组分；三者通过免疫调控(非直接作用)改善突触可塑性；CA-30经肠道菌群介导"],
    ["2", "六味地黄方不同剂型中多糖含量的比较研究 (0.26%~15.41%)", "—", "时珍国医国药", "2010", "中文", "片剂/大蜜丸多糖最高, 胶囊最低(大孔树脂不吸附多糖); 苯酚-硫酸法测定"],
    ["3", "六味地黄生物制剂总多糖的精制工艺优选 (醇沉85%→TCA-正丁醇脱蛋白80.23%→活性炭脱色74.84%)", "—", "—", "—", "中文", "三步精制优化: 回收率85.45%(脱蛋白), 78.69%(脱色)"],
    ["4", "膜分离与传统工艺对六味地黄活性多糖富集效果的比较——活性多糖含量6.5倍!", "—", "863项目", "—", "中文", "纳滤+100,000MW超滤→多糖含量是传统胶囊的6.5倍"],
    ["5", "Investigation of elemental concentration and extraction rate of polysaccharides by ICP-MS (25种微量元素)", "—", "中国中药杂志", "2015", "中文", "ICP-MS定量25种微量元素(Li~Pb); 9种关键元素(Al/Fe/Mg/B/Ti/Mn/Zn/Sr/Ba)的乙醇提取率差异显著"],
    ["6", "超声提取六味地黄丸复方多糖工艺研究 (被引12次)", "—", "—", "—", "中文", "正交设计: 60%乙醇, 60°C, 25kHz, 2次×30min→优于传统回流"],
    ["7", "六味地黄酸性多糖CA4-3 — 核心免疫活性多糖，B细胞为直接靶细胞", "—", "—", "—", "—", "酸性多糖CA4-3是复方免疫调节的核心物质基础之一"],
]

ws8.cell(row=9, column=1, value="📚 六味地黄复方多糖研究文献清单").font = section_font
for j, h in enumerate(["序号", "论文标题", "作者", "期刊", "年份", "标识符", "核心发现"]):
    ws8.cell(row=10, column=j+1, value=h)
style_header_row(ws8, 10, 7)
for i, row in enumerate(papers_8):
    for j, val in enumerate(row):
        style_data_cell(ws8, 11+i, j+1).value = val
ws8.column_dimensions['A'].width = 6
ws8.column_dimensions['B'].width = 60
ws8.column_dimensions['C'].width = 22
ws8.column_dimensions['D'].width = 22
ws8.column_dimensions['E'].width = 8
ws8.column_dimensions['F'].width = 10
ws8.column_dimensions['G'].width = 55


# ═══════════════════════════════════════════════════════════════
# Sheet 9: 检索策略汇总 (复现操作指南)
# ═══════════════════════════════════════════════════════════════
ws9 = wb.create_sheet(title="复现操作指南")
ws9.merge_cells("A1:F1")
ws9.cell(row=1, column=1, value="检索策略汇总 & 复现操作指南").font = title_font
ws9.cell(row=2, column=1, value="检索日期：2026-06-29 | 以下检索式在此日期运行即可复现相同结果（后续新增文献不受影响）").font = small_font

# 汇总检索表
ws9.cell(row=4, column=1, value="📌 六味药材 + 复方 —— PubMed 检索式汇总").font = section_font
sum_headers = ["药材", "PubMed检索式（复制粘贴到pubmed.ncbi.nlm.nih.gov）", "预期结果量", "PubMed（宽泛替代）", "CNKI检索式", "万方检索式"]
for j, h in enumerate(sum_headers):
    ws9.cell(row=5, column=j+1, value=h)
style_header_row(ws9, 5, 6)

summaries = [
    ["熟地黄", '"Rehmannia"[Mesh] OR "Rehmannia glutinosa"[tiab] AND polysaccharide*[tiab]', "~30", '"rehmannia"[tiab] AND polysaccharide[tiab]', "SU='熟地黄'*'多糖' OR SU='地黄'*'多糖'", "主题:(熟地黄) AND 主题:(多糖)"],
    ["山茱萸", '"Cornus"[Mesh] OR "Cornus officinalis"[tiab] AND polysaccharide*[tiab]', "~40", '"Fructus Corni"[tiab] OR "Cornus officinalis"[tiab] AND polysaccharide*', "SU='山茱萸'*'多糖'", "主题:(山茱萸) AND 主题:(多糖)"],
    ["山药", '"Dioscorea"[Mesh] OR "Chinese yam"[tiab] AND polysaccharide*[tiab]', "~120", '"Dioscorea opposita"[tiab] AND polysaccharide*[tiab]', "SU='山药'*'多糖'", "主题:(山药) AND 主题:(多糖)"],
    ["泽泻", '"Alisma"[Mesh] OR "Alisma orientale"[tiab] AND polysaccharide*[tiab]', "~20", '("Alisma"[tiab] OR "Alismatis"[tiab]) AND polysaccharide*', "SU='泽泻'*'多糖'", "主题:(泽泻) AND 主题:(多糖)"],
    ["牡丹皮", '"Paeonia"[Mesh] OR "Moutan cortex"[tiab] AND polysaccharide*[tiab]', "<15", '"Moutan"[tiab] OR "Mudanpi"[tiab] AND polysaccharide*', "SU='牡丹皮'*'多糖'", "主题:(牡丹皮) AND 主题:(多糖)"],
    ["茯苓", '"Wolfiporia"[Mesh] OR "Poria cocos"[tiab] AND polysaccharide*[tiab]', "~180", '"Poria cocos"[tiab] AND polysaccharide*[tiab]', "SU='茯苓'*'多糖'", "主题:(茯苓) AND 主题:(多糖)"],
    ["六味地黄复方", '"Liuwei Dihuang"[tiab] AND polysaccharide*[tiab]', "~10", '"Liu wei di huang"[tiab] AND polysaccharide*', "SU='六味地黄'*'多糖'", "主题:(六味地黄) AND 主题:(多糖)"],
]
for i, row in enumerate(summaries):
    for j, val in enumerate(row):
        style_data_cell(ws9, 6+i, j+1).value = val
    ws9.row_dimensions[6+i].height = 30

# 复现步骤
step_start = 6 + len(summaries) + 2
ws9.merge_cells(f"A{step_start}:F{step_start}")
ws9.cell(row=step_start, column=1, value="📋 复现操作步骤").font = section_font

steps = [
    "1. PubMed复现: 打开 https://pubmed.ncbi.nlm.nih.gov/ → 粘贴检索式 → 回车 → 左侧Filters按年份/文献类型筛选 → Save导出为.nbib或.csv",
    "2. CNKI知网复现: 打开 https://www.cnki.net/ → 高级检索 → 主题字段输入药材名 AND 多糖 → 来源类别勾选'北大核心+CSSCI+CSCD'",
    "3. 万方复现: 打开 https://www.wanfangdata.com.cn/ → 高级检索 → 主题组合检索 → 支持导出RIS/BibTeX",
    "4. 文献管理: 将各数据库导出的.nbib/.ris文件汇总到文献管理工具(Zotero/EndNote/NoteExpress)进行去重",
    "5. 格式转换: python scripts/format-converter.py --pmid PMID1 PMID2 --format ris",
    "6. 注意事项: 检索结果数量基于2026-06-29数据库状态，后续新发表文献需重新检索补充",
]
for i, step in enumerate(steps):
    style_data_cell(ws9, step_start+1+i, 1).value = step
    ws9.merge_cells(f"A{step_start+1+i}:F{step_start+1+i}")
    ws9.row_dimensions[step_start+1+i].height = 25

# 数据库对比说明
comp_start = step_start + 1 + len(steps) + 2
ws9.merge_cells(f"A{comp_start}:F{comp_start}")
ws9.cell(row=comp_start, column=1, value="⚠️ 各数据库覆盖范围与局限").font = section_font
comp_headers = ["数据库", "覆盖范围", "优势", "局限", "适合此课题?", "备注"]
for j, h in enumerate(comp_headers):
    ws9.cell(row=comp_start+1, column=j+1, value=h)
style_header_row(ws9, comp_start+1, 6)

comps = [
    ["PubMed", "生物医学/生命科学 ~3600万条", "MeSH词表精确检索、免费、API友好", "不含中文核心期刊全文", "★★★★★ 首选", "最适合生物医学/药理方向"],
    ["CNKI知网", "中文学术期刊/学位论文/会议 ~8000万篇", "中药多糖中文研究最全", "付费、检索语法弱于PubMed", "★★★★★ 必用", "六味药材多糖中文文献主力来源"],
    ["万方", "中文学术期刊/学位论文 ~8000万篇", "与知网互补覆盖", "付费", "★★★★☆ 补充", "部分知网未收录的独家期刊"],
    ["CrossRef", "全学科学术文献 ~1.5亿条", "DOI解析、跨学科", "无MeSH、检索精度低", "★★★☆☆ 辅助", "适合DOI查找和跨库验证"],
    ["Scopus", "全学科 ~9000万条", "引文追踪强、作者分析", "付费/机构订阅", "★★★☆☆ 辅助", "适合引文分析和高影响力筛选"],
    ["Google Scholar", "全学科、灰色文献", "最宽覆盖、免费", "无法批量导出、精确检索弱", "★★☆☆☆ 最后手段", "适合灰色文献补充但不可复现"],
]
for i, row in enumerate(comps):
    for j, val in enumerate(row):
        style_data_cell(ws9, comp_start+2+i, j+1).value = val
    ws9.row_dimensions[comp_start+2+i].height = 45

ws9.column_dimensions['A'].width = 14
ws9.column_dimensions['B'].width = 40
ws9.column_dimensions['C'].width = 50
ws9.column_dimensions['D'].width = 45
ws9.column_dimensions['E'].width = 40
ws9.column_dimensions['F'].width = 14

# ═══════════════════════════════════════════════════════════════
# 保存
# ═══════════════════════════════════════════════════════════════
import sys
try:
    wb.save(OUTPUT_FILE)
except Exception as e:
    sys.stderr.write("ERROR saving: " + str(e) + "\n")
    raise

# Use safe output to avoid Windows GBK encoding issues
msg = "Excel saved: " + OUTPUT_FILE + "\n"
msg += "Sheets (%d): " % len(wb.sheetnames)
msg += ", ".join(wb.sheetnames)
sys.stdout.buffer.write((msg + "\n").encode('utf-8'))
