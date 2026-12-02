import os
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

SHOT_INDEX1 = r"C:\Users\user\.gemini\antigravity\brain\fa90c570-60fa-4f10-a10a-3b15dc1c7ff7\browser_sandbox\screenshots\step_6_shot_1.png"
SHOT_INDEX2 = r"C:\Users\user\.gemini\antigravity\brain\fa90c570-60fa-4f10-a10a-3b15dc1c7ff7\browser_evidence\63645e3c-cfde-4647-b9a3-0e34667df884\final_step_11.png"

def set_font(run, name="Microsoft JhengHei", size=11, bold=False, color=None):
    run.font.name = name
    run._element.rPr.rFonts.set(qn("w:eastAsia"), name)
    run.font.size = Pt(size)
    run.bold = bold
    if color:
        run.font.color.rgb = RGBColor(*color)

def add_heading_styled(doc, text, level=1):
    p = doc.add_heading(text, level=level)
    for r in p.runs:
        set_font(r, size=18 if level == 1 else 14, bold=True, color=(31, 78, 120))
    return p

def add_para(doc, text, bold=False, size=11, space_after=6):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.35
    r = p.add_run(text)
    set_font(r, size=size, bold=bold)
    return p

def add_boxed_code(doc, title, content, border_color="1F4E78", bg_color="F0F4F8"):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = tbl.cell(0, 0)
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{bg_color}"/>')
    tcPr.append(shd)
    borders = parse_xml(f'''
        <w:tcBorders {nsdecls("w")}>
            <w:top w:val="single" w:sz="12" w:space="0" w:color="{border_color}"/>
            <w:left w:val="single" w:sz="18" w:space="0" w:color="{border_color}"/>
            <w:bottom w:val="single" w:sz="12" w:space="0" w:color="{border_color}"/>
            <w:right w:val="single" w:sz="12" w:space="0" w:color="{border_color}"/>
        </w:tcBorders>
    ''')
    tcPr.append(borders)
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(4)
    r_title = p.add_run(f"【{title}】\n")
    set_font(r_title, size=10.5, bold=True, color=(31, 78, 120))
    r_body = p.add_run(content)
    set_font(r_body, name="Consolas", size=9.5, color=(30, 41, 59))
    doc.add_paragraph().paragraph_format.space_after = Pt(4)

def add_page_number(run):
    fldChar1 = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls('w'))
    instrText = parse_xml(r'<w:instrText %s xml:space="preserve"> PAGE </w:instrText>' % nsdecls('w'))
    fldChar2 = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls('w'))
    fldChar3 = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls('w'))
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    run._r.append(fldChar3)

def build_doc():
    doc = docx.Document()

    # Page numbers in footer
    section = doc.sections[0]
    footer = section.footer
    fp = footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fr1 = fp.add_run("第 ")
    set_font(fr1, size=9, color=(100, 116, 139))
    fr_pg = fp.add_run()
    set_font(fr_pg, size=9, color=(100, 116, 139))
    add_page_number(fr_pg)
    fr2 = fp.add_run(" 頁")
    set_font(fr2, size=9, color=(100, 116, 139))

    # ================= 封面 =================
    for _ in range(4):
        doc.add_paragraph()
    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p_title.add_run("AI Agent 應用於航港物流產業\n大數據分析實務操作教學手冊")
    set_font(r, size=26, bold=True, color=(31, 78, 120))

    p_sub = doc.add_paragraph()
    p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_sub = p_sub.add_run("\n從零開始：運用 AI Agent 打造互動式航運大數據數位儀表板")
    set_font(r_sub, size=14, color=(71, 85, 105))

    for _ in range(5):
        doc.add_paragraph()

    meta_lines = [
        "適用對象：航運行政人員（AI 初學者）",
        "開發環境：Windows 11 + Node.js + HTML5 / CSS3 / JavaScript + MS Excel",
        "示範工具：Gemini / Codex 類型 AI Agent 工具",
        "編製日期：2026 年 12 月"
    ]
    for line in meta_lines:
        pm = doc.add_paragraph()
        pm.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rm = pm.add_run(line)
        set_font(rm, size=12, color=(51, 65, 85))

    # ================= 章節目錄 & 圖表目錄 =================
    doc.add_page_break()
    add_heading_styled(doc, "章節目錄", level=1)
    toc_items = [
        "第一章  AI Agent 工具與基礎航港物流大數據常識",
        "第二章  情境案例與多工作表資料結構解析 (demo.xlsx)",
        "第三章  AI Agent 提示詞設計與數位儀表板實作 (index.htm)",
        "第四章  進階練習案例與冷鏈物流儀表板 (ex.xlsx 與 index2.html)",
        "第五章  初學者安裝、佈署與 run.bat 自動化啟閉教學",
        "參考資料與來源"
    ]
    for item in toc_items:
        add_para(doc, item, size=11.5, space_after=6)

    doc.add_paragraph()
    add_heading_styled(doc, "圖表目錄", level=1)
    lof_items = [
        "表 2-1  demo.xlsx 四張工作表與 SQL 資料表對應關係",
        "圖 3-1  index.htm 航港物流大數據 AI 智慧分析儀表板執行畫面（含高雄港篩選）",
        "圖 4-1  index2.html 冷鏈與散裝港口物流效率分析儀表板（ex.xlsx）執行畫面"
    ]
    for item in lof_items:
        add_para(doc, item, size=11.5, space_after=6)

    # ================= 第一章 =================
    doc.add_page_break()
    add_heading_styled(doc, "第一章  AI Agent 工具與基礎航港物流大數據常識", level=1)
    add_para(doc, "1.1 什麼是 AI Agent（人工智慧代理）？", bold=True, size=13)
    add_para(doc, "對於航運行政人員而言，傳統的聊天機器人（如一般網頁版對話）只能回答問題；而 AI Agent（如 Gemini CLI、OpenAI Codex、Antigravity 等）則具備「讀取本機檔案、撰寫程式碼、執行指令與建立網頁」的能力。您只需要用自然的繁體中文下達明確的「提示詞（Prompt）」，AI Agent 就能自動幫您解析 Excel 資料並產出互動式數位儀表板。")

    add_para(doc, "1.2 航港物流產業大數據分析基本常識", bold=True, size=13)
    add_para(doc, "在進行航港物流大數據分析前，行政人員應具備以下核心指標與概念：")
    concepts = [
        "• TEU（Twenty-foot Equivalent Unit）：20 呎標準貨櫃單位，是衡量船舶載運量與港口吞吐量的核心指標。",
        "• 航次準點率（On-Time Performance）：實際航程未超過標準航程的航次比例，直接影響客戶滿意度與合約罰則。",
        "• 延滯費（Demurrage & Detention）：貨櫃在港口或堆場超過免費天數（Free Time）所產生的額外費用，是航運成本控制的重要項目。",
        "• 關聯式資料表概念：實務上資料會分開存放於不同資料表（如船舶基本資料、航次紀錄），透過「主鍵（PK）」與「外鍵（FK）」進行跨表關聯分析。"
    ]
    for c in concepts:
        add_para(doc, c, space_after=4)

    # ================= 第二章 =================
    doc.add_page_break()
    add_heading_styled(doc, "第二章  情境案例與多工作表資料結構解析 (demo.xlsx)", level=1)
    add_para(doc, "2.1 案例情境故事：長風航運 2026 年營運健檢", bold=True, size=13)
    add_para(doc, "長風航運主要經營台灣高雄港、台中港與基隆港出發至東南亞、東北亞及美西的貨櫃航線。近期公司發現部分航次延誤頻繁，且目的港的貨櫃延滯費居高不下。營運部主管希望航運行政人員能整合過去半年的 Excel 紀錄，透過 AI Agent 建立一套可即時篩選港口、調整延誤門檻與模擬油價波動的數位儀表板。")

    add_para(doc, "2.2 demo.xlsx 多工作表結構說明（替代 SQL 資料表）", bold=True, size=13)
    add_para(doc, "為了方便初學者觀察，本教學以 Excel 檔案 demo.xlsx 內的 4 張工作表替代 SQL 資料庫：")

    tbl = doc.add_table(rows=5, cols=4)
    tbl.style = "Table Grid"
    headers = ["工作表名稱", "資料表類型", "關鍵欄位 (PK / FK)", "欄位代表意義"]
    for idx, h in enumerate(headers):
        r = tbl.cell(0, idx).paragraphs[0].add_run(h)
        set_font(r, size=10, bold=True, color=(31, 78, 120))
    rows_data = [
        ("船舶基本資料", "維度表 (Dim)", "船舶編號 (PK)", "船名、船型、載運量_TEU、船齡_年、所屬航商"),
        ("港口與航線", "維度表 (Dim)", "航線編號 (PK)", "起運港、目的港、航線區域、標準航程_天、基本運價"),
        ("航次作業紀錄", "事實表 (Fact)", "航次編號 (PK)\n船舶編號 / 航線編號 (FK)", "開航日期、裝載櫃量_TEU、延誤天數、延誤原因、燃油消耗、營收"),
        ("貨櫃延滯費紀錄", "事實表 (Fact)", "紀錄編號 (PK)\n航次編號 (FK)", "港口名稱、貨櫃類型、免費天數、實際滯留天數、延滯費_USD")
    ]
    for r_idx, row in enumerate(rows_data, start=1):
        for c_idx, val in enumerate(row):
            run = tbl.cell(r_idx, c_idx).paragraphs[0].add_run(val)
            set_font(run, size=9.5)

    # ================= 第三章 =================
    doc.add_page_break()
    add_heading_styled(doc, "第三章  AI Agent 提示詞設計與數位儀表板實作 (index.htm)", level=1)
    add_para(doc, "3.1 如何撰寫有效的 AI Agent 提示詞？", bold=True, size=13)
    add_para(doc, "對 AI Agent 下達指令時，建議包含四個要素：「角色設定」、「輸入資料格式」、「互動功能與可調控參數」、「輸出檔案名稱」。以下為本次實作 index.htm 的完整提示詞範本：")

    prompt_demo = (
        "請扮演資深航港物流大數據分析師與前端工程師。\n"
        "我有一份名為 demo.xlsx 的繁體中文 Excel 檔案，包含四張工作表：\n"
        "「船舶基本資料」、「港口與航線」、「航次作業紀錄」、「貨櫃延滯費紀錄」。\n"
        "請幫我設計並實作一個單頁互動式網頁 index.htm（使用 HTML5 + CSS3 + JavaScript + SheetJS + Chart.js）：\n"
        "1. 支援拖曳或按鈕上傳 demo.xlsx（並提供「載入範例 demo.xlsx」按鈕），正確解析繁體中文欄位。\n"
        "2. 自動透過「船舶編號」與「航線編號」進行跨表關聯，並產出「AI 智慧資料解析與分析建議」。\n"
        "3. 提供數位儀表板可調控參數：起運港篩選、航線區域篩選、延誤警示門檻滑桿(0-5天)、模擬燃油單價滑桿。\n"
        "4. 即時更新 KPI 卡片（航次總數、總 TEU、準點率、預估淨利）、雙軸圖表與明細表。"
    )
    add_boxed_code(doc, "完整提示詞範本：生成 index.htm", prompt_demo)

    add_para(doc, "3.2 index.htm 實際執行與參數調控驗證畫面", bold=True, size=13)
    add_para(doc, "下圖為實際啟動本機伺服器後，於瀏覽器開啟 index.htm 並載入 demo.xlsx，將「起運港篩選」調整為「高雄港」後的即時運算畫面：")
    if os.path.exists(SHOT_INDEX1):
        doc.add_picture(SHOT_INDEX1, width=Inches(6.2))
        p_cap = doc.add_paragraph("圖 3-1  index.htm 航港物流大數據 AI 智慧分析儀表板執行畫面（含高雄港篩選）")
        p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_font(p_cap.runs[0], size=9.5, color=(100, 116, 139))

    # ================= 第四章 =================
    doc.add_page_break()
    add_heading_styled(doc, "第四章  進階練習案例與冷鏈物流儀表板 (ex.xlsx 與 index2.html)", level=1)
    add_para(doc, "4.1 練習檔 ex.xlsx 情境說明", bold=True, size=13)
    add_para(doc, "為了讓初學者能舉一反三，我們另外準備了 ex.xlsx 練習檔，模擬「2026 年台灣主要港口散裝與冷鏈物流效率」資料，包含「貨主與客戶」、「港口碼頭資料」及「冷鏈與散裝託運單」三張工作表。")

    prompt_ex = (
        "請參考 index.htm 的架構，為另一份練習檔 ex.xlsx 實作新的互動式分析網頁 index2.html。\n"
        "ex.xlsx 包含「貨主與客戶」、「港口碼頭資料」、「冷鏈與散裝託運單」。\n"
        "請在 index2.html 中提供：港口碼頭篩選、貨物類別篩選、通關耗時警示門檻滑桿(4-18小時)、\n"
        "艙溫異常容忍上限滑桿(0-3次)，並繪製各碼頭平均通關耗時長條圖與各貨物類別運費收入圓餅圖。"
    )
    add_boxed_code(doc, "練習題參考提示詞：生成 index2.html", prompt_ex)

    if os.path.exists(SHOT_INDEX2):
        doc.add_picture(SHOT_INDEX2, width=Inches(6.2))
        p_cap2 = doc.add_paragraph("圖 4-1  index2.html 冷鏈與散裝港口物流效率分析儀表板（ex.xlsx）執行畫面")
        p_cap2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_font(p_cap2.runs[0], size=9.5, color=(100, 116, 139))

    # ================= 第五章 =================
    doc.add_page_break()
    add_heading_styled(doc, "第五章  初學者安裝、佈署與 run.bat 自動化啟閉教學", level=1)
    add_para(doc, "5.1 本機環境準備", bold=True, size=13)
    add_para(doc, "在 Windows 11 電腦上，確認已安裝 Node.js（或 Python）與 Microsoft Excel。將本教學的所有檔案（demo.xlsx、ex.xlsx、index.htm、index2.html、run.bat）放置於同一個資料夾（例如 C:\\week13-1）。")

    add_para(doc, "5.2 使用 run.bat 一鍵啟動與關閉網站", bold=True, size=13)
    add_para(doc, "由於瀏覽器安全性限制，直接雙擊 HTML 檔案可能無法使用「載入範例」功能，因此我們撰寫了 run.bat 自動化腳本，同時相容於 CMD 與 PowerShell。")

    cmd_box = (
        "# 在 CMD 命令提示字元中：\n"
        "run.bat start      # 自動啟動本機伺服器 (Port 8080) 並開啟瀏覽器\n"
        "run.bat stop       # 自動尋找並關閉 Port 8080 伺服器\n\n"
        "# 在 PowerShell 中：\n"
        ".\\run.bat start    # 啟動伺服器與瀏覽器\n"
        ".\\run.bat stop     # 關閉伺服器"
    )
    add_boxed_code(doc, "CMD 與 PowerShell 操作指令", cmd_box)

    # ================= 參考資料 =================
    doc.add_page_break()
    add_heading_styled(doc, "參考資料與來源", level=1)
    refs = [
        "1. SheetJS (xlsx.js) 官方文件：https://docs.sheetjs.com/",
        "2. Chart.js 官方視覺化圖表文件：https://www.chartjs.org/docs/latest/",
        "3. Node.js 官方網站與安裝指南：https://nodejs.org/",
        "4. 交通部航港局 — 台灣主要商港營運統計指標定義參考。"
    ]
    for ref in refs:
        add_para(doc, ref, space_after=6)

    out_path = r"c:\week13-1\航港物流AI_Agent大數據分析實務教學手冊.docx"
    doc.save(out_path)
    print(f"Saved {out_path}")

if __name__ == "__main__":
    build_doc()
