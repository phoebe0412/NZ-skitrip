from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_SECTION
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.enum.style import WD_STYLE_TYPE

OUT = "/Users/phoebechou/Documents/紐西蘭行程/紐西蘭行前準備確認清單.docx"

BLUE = "1F4E79"
LIGHT_BLUE = "E8F1F8"
PALE = "F5F8FA"
GRAY = "64748B"
INK = "1F2937"
GREEN = "2F6F5E"
FONT = "PingFang TC"

doc = Document()
sec = doc.sections[0]
sec.page_width = Inches(8.5)
sec.page_height = Inches(11)
sec.top_margin = Inches(0.68)
sec.bottom_margin = Inches(0.65)
sec.left_margin = Inches(0.78)
sec.right_margin = Inches(0.78)
sec.header_distance = Inches(0.3)
sec.footer_distance = Inches(0.3)

styles = doc.styles
normal = styles["Normal"]
normal.font.name = FONT
normal._element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
normal.font.size = Pt(10.5)
normal.font.color.rgb = RGBColor.from_string(INK)
normal.paragraph_format.space_after = Pt(4)
normal.paragraph_format.line_spacing = 1.15

for name, size, color, before, after in [
    ("Heading 1", 16, BLUE, 14, 6),
    ("Heading 2", 12.5, BLUE, 9, 4),
    ("Heading 3", 11.5, GREEN, 7, 3),
]:
    st = styles[name]
    st.font.name = FONT
    st._element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
    st.font.size = Pt(size)
    st.font.bold = True
    st.font.color.rgb = RGBColor.from_string(color)
    st.paragraph_format.space_before = Pt(before)
    st.paragraph_format.space_after = Pt(after)
    st.paragraph_format.keep_with_next = True

for name, color in [("Checklist", INK), ("Checklist Note", GRAY)]:
    if name not in styles:
        st = styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
    else:
        st = styles[name]
    st.font.name = FONT
    st._element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
    st.font.size = Pt(10.5 if name == "Checklist" else 9.3)
    st.font.color.rgb = RGBColor.from_string(color)
    st.paragraph_format.left_indent = Inches(0.28)
    st.paragraph_format.first_line_indent = Inches(-0.28)
    st.paragraph_format.space_after = Pt(4)
    st.paragraph_format.line_spacing = 1.15

def set_cell_shading(cell, fill):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = tcPr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tcPr.append(shd)
    shd.set(qn("w:fill"), fill)

def set_cell_margins(cell, top=110, start=130, bottom=110, end=130):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcMar = tcPr.first_child_found_in("w:tcMar")
    if tcMar is None:
        tcMar = OxmlElement("w:tcMar")
        tcPr.append(tcMar)
    for m, v in (("top", top), ("start", start), ("bottom", bottom), ("end", end)):
        node = tcMar.find(qn(f"w:{m}"))
        if node is None:
            node = OxmlElement(f"w:{m}")
            tcMar.append(node)
        node.set(qn("w:w"), str(v))
        node.set(qn("w:type"), "dxa")

def set_repeat_table_header(row):
    trPr = row._tr.get_or_add_trPr()
    tblHeader = OxmlElement("w:tblHeader")
    tblHeader.set(qn("w:val"), "true")
    trPr.append(tblHeader)

def add_hyperlink(paragraph, text, url):
    part = paragraph.part
    rid = part.relate_to(url, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink", is_external=True)
    h = OxmlElement("w:hyperlink")
    h.set(qn("r:id"), rid)
    r = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    color = OxmlElement("w:color"); color.set(qn("w:val"), BLUE)
    underline = OxmlElement("w:u"); underline.set(qn("w:val"), "single")
    rPr.append(color); rPr.append(underline)
    r.append(rPr)
    t = OxmlElement("w:t"); t.text = text
    r.append(t); h.append(r); paragraph._p.append(h)

def add_field(paragraph, field):
    run = paragraph.add_run()
    begin = OxmlElement("w:fldChar"); begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText"); instr.set(qn("xml:space"), "preserve"); instr.text = field
    separate = OxmlElement("w:fldChar"); separate.set(qn("w:fldCharType"), "separate")
    text = OxmlElement("w:t"); text.text = "1"
    end = OxmlElement("w:fldChar"); end.set(qn("w:fldCharType"), "end")
    run._r.extend([begin, instr, separate, text, end])

def checkbox(text, note=None):
    p = doc.add_paragraph(style="Checklist")
    r = p.add_run("☐  ")
    r.font.name = "Arial Unicode MS"
    r._element.rPr.rFonts.set(qn("w:eastAsia"), "Arial Unicode MS")
    p.add_run(text)
    if note:
        n = doc.add_paragraph(note, style="Checklist Note")
        n.paragraph_format.left_indent = Inches(0.43)
    return p

def heading(num, title):
    p = doc.add_paragraph(style="Heading 1")
    p.add_run(f"{num}  {title}")
    pPr = p._p.get_or_add_pPr()
    shd = OxmlElement("w:shd"); shd.set(qn("w:fill"), LIGHT_BLUE); pPr.append(shd)
    return p

def note_box(title, text, fill="FFF7E6"):
    t = doc.add_table(rows=1, cols=1)
    t.autofit = False
    t.columns[0].width = Inches(6.8)
    c = t.cell(0, 0); set_cell_shading(c, fill); set_cell_margins(c, 130, 160, 130, 160)
    p = c.paragraphs[0]; p.paragraph_format.space_after = Pt(0)
    rr = p.add_run(title + "  "); rr.bold = True; rr.font.color.rgb = RGBColor.from_string(BLUE)
    p.add_run(text)
    doc.add_paragraph().paragraph_format.space_after = Pt(0)

# Header/footer
hp = sec.header.paragraphs[0]
hp.text = "NEW ZEALAND · PRE-DEPARTURE CHECKLIST"
hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
hp.runs[0].font.name = "Arial"
hp.runs[0].font.size = Pt(8)
hp.runs[0].font.color.rgb = RGBColor.from_string(GRAY)
fp = sec.footer.paragraphs[0]
fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
rr = fp.add_run("紐西蘭行前準備確認清單  ·  "); rr.font.size = Pt(8); rr.font.color.rgb = RGBColor.from_string(GRAY)
add_field(fp, "PAGE")

# Opening block (workshop_agenda-inspired operational checklist)
p = doc.add_paragraph()
p.paragraph_format.space_before = Pt(10); p.paragraph_format.space_after = Pt(2)
r = p.add_run("紐西蘭行前準備確認清單")
r.font.name = FONT; r._element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
r.font.size = Pt(25); r.bold = True; r.font.color.rgb = RGBColor.from_string(BLUE)
p2 = doc.add_paragraph("台灣旅客適用｜短期觀光與自駕準備")
p2.paragraph_format.space_after = Pt(12)
p2.runs[0].font.size = Pt(12); p2.runs[0].font.color.rgb = RGBColor.from_string(GRAY)

meta = doc.add_table(rows=2, cols=4)
meta.autofit = False
widths = [0.75, 2.45, 0.75, 2.85]
for row in meta.rows:
    for i, cell in enumerate(row.cells):
        cell.width = Inches(widths[i]); set_cell_margins(cell, 90, 110, 90, 110)
for i, vals in enumerate([
    ("姓名", "________________", "出發日", "____ / ____ / ______"),
    ("同行者", "________________", "回程日", "____ / ____ / ______"),
]):
    for j, val in enumerate(vals):
        c = meta.cell(i, j); c.text = val
        if j % 2 == 0:
            set_cell_shading(c, LIGHT_BLUE); c.paragraphs[0].runs[0].bold = True
            c.paragraphs[0].runs[0].font.color.rgb = RGBColor.from_string(BLUE)
doc.add_paragraph().paragraph_format.space_after = Pt(1)

note_box("使用方式", "完成一項就在方框內打勾；可直接列印手寫，或在 Word 中將「☐」改成「☑」。官方規定可能更新，出發前請再次開啟文末連結確認。")

heading("01", "證件與入境手續")
checkbox("確認護照姓名與機票完全一致。")
checkbox("確認護照效期：建議離開紐西蘭後仍至少有 3 個月效期。")
checkbox("已取得 NZeTA（每位旅客各自申請，兒童也需要）。", "官方建議至少預留 72 小時；建議提早數週完成。")
checkbox("已支付適用的 International Visitor Conservation and Tourism Levy（IVL）。")
checkbox("已備妥回程或續程機票。")
checkbox("已備妥住宿、行程與財力證明，以備航空公司或移民官詢問。")
checkbox("已把護照、NZeTA、機票、住宿及保險資料存成離線版本，並另做雲端備份。")
checkbox("出發前 24 小時內完成免費 NZTD 入境申報。", "每位旅客都要填，包括嬰幼兒；最遲須在抵達後通過護照查驗前完成。")

heading("02", "生物安全與海關申報")
note_box("最重要原則", "不確定就申報。申報不代表一定會被沒收；未申報風險物品可能被當場罰款。", "FDECEC")
checkbox("已逐一檢查手提與托運行李中的所有食品。")
checkbox("若攜帶零食、泡麵、茶葉、咖啡、調味料、肉類、蛋、乳製品、蜂蜜、堅果或中藥材，已在 NZTD 誠實申報。")
checkbox("若攜帶種子、乾燥花、木／竹製品、羽毛、貝殼等動植物製品，已申報。")
checkbox("使用過的登山鞋、帳篷、登山杖、露營、釣魚、潛水或高爾夫用品已清洗乾淨並申報。")
checkbox("鞋底與戶外裝備沒有泥土、草籽或植物碎屑，且放在容易取出檢查的位置。")
checkbox("不把飛機上的水果、三明治或其他食物帶下飛機。")
checkbox("若抵達時仍不確定，將物品投入檢疫棄置箱或主動詢問檢疫人員。")
checkbox("已確認菸酒、現金、藥品及高價物品是否達到海關申報門檻。")

heading("03", "保險與健康")
checkbox("已投保海外旅遊保險，涵蓋海外醫療與緊急後送。")
checkbox("已確認班機延誤／取消、行李損失與租車自負額保障。")
checkbox("滑雪、跳傘、多日健行等特殊活動已納入保障範圍。")
checkbox("處方藥保留原包裝，並攜帶英文處方或醫師證明。")
checkbox("一般處方藥未超過 3 個月用量；管制藥品未超過 1 個月並已申報。")
checkbox("含偽麻黃鹼的感冒藥已確認規定，並備妥處方及申報資料。")
checkbox("保單號碼、慢性病與過敏資訊已提供給同行者。")
checkbox("已準備個人常用藥、暈車藥、防曬用品與簡易急救包。")

heading("04", "自駕準備（非自駕可略過）")
checkbox("已攜帶有效的台灣駕照正本。")
checkbox("已辦妥國際駕照或紐西蘭認可的英文譯本。", "國際駕照須與台灣駕照正本一起攜帶。")
checkbox("已確認租車駕駛人、年齡限制、押金、保險與自負額。")
checkbox("已確認信用卡持卡人與主要駕駛人規定。")
checkbox("已確認跨島、渡輪、異地還車與未鋪裝道路限制。")
checkbox("已熟悉左側行駛、圓環讓車、單線橋與速限規則。")
checkbox("每日行車時間留有餘裕，不只依照地圖估算時間。")
checkbox("冬季或前往南島山區時，已確認雪鏈、冬季輪胎與道路封閉資訊。")

heading("05", "金錢、通訊與電力")
checkbox("已準備可海外交易的 Visa／Mastercard，並確認海外交易功能。")
checkbox("已確認信用卡海外手續費與租車押金額度。")
checkbox("已準備少量紐幣現金，偏遠地區另留備用。")
checkbox("已購買 eSIM／SIM 卡或開通漫遊。")
checkbox("已下載離線地圖與重要預約資料。")
checkbox("已準備紐澳規格 Type I 八字扁腳轉接頭（230V、50Hz）。")
checkbox("行動電源放在隨身行李，不放托運行李。")

heading("06", "衣物與個人裝備")
checkbox("防水、防風外套。")
checkbox("保暖中層或輕羽絨外套。")
checkbox("快乾衣物與可分層穿著的內層。")
checkbox("好走、防滑且已穿習慣的鞋。")
checkbox("帽子、太陽眼鏡與高係數防曬乳。")
checkbox("水壺、小型雨具與個人盥洗用品。")
checkbox("冬季已加帶保暖帽、手套、發熱層及雪地用品。")
checkbox("健行者已準備頭燈、備用食物、急救包與離線步道資料。")
checkbox("進入無訊號偏遠步道時，已評估租用個人定位求救器（PLB）。")

heading("07", "訂位與行程確認")
checkbox("國際／國內航班與行李額度已確認。")
checkbox("住宿、租車、渡輪及接送已確認。")
checkbox("米佛峽灣、庫克山、Great Walk、冰河、觀星等熱門活動已預訂。")
checkbox("出發前再次查詢景點開放、道路施工、氣象與步道警示。")
checkbox("跨城移動已預留天候、封路與渡輪延誤時間。")
checkbox("已將完整行程與緊急聯絡方式提供給家人。")
checkbox("已記下紐西蘭警察、消防與救護車緊急電話：111。")

heading("08", "出門前最後確認")
final_items = [
    "護照", "NZeTA 核准資料", "NZTD 已提交", "機票／回程票", "旅遊保險",
    "信用卡／現金", "手機／充電器", "轉接頭", "處方藥文件", "台灣駕照／國際駕照",
]
t = doc.add_table(rows=1, cols=2)
t.autofit = False
t.columns[0].width = Inches(3.4); t.columns[1].width = Inches(3.4)
for idx, item in enumerate(final_items):
    if idx >= 2:
        if idx % 2 == 0: t.add_row()
    c = t.cell(idx // 2, idx % 2)
    set_cell_margins(c, 115, 150, 115, 150)
    if idx // 2 % 2 == 1: set_cell_shading(c, PALE)
    p = c.paragraphs[0]
    r = p.add_run("☐  "); r.font.name = "Arial Unicode MS"
    p.add_run(item)

doc.add_paragraph()
heading("官方查詢連結", "出發前再次核對")
sources = [
    ("紐西蘭移民局：免簽國家與台灣旅客資格", "https://www.immigration.govt.nz/visit/what-you-need-to-visit-new-zealand/visa-waiver-countries-and-territories/"),
    ("NZeTA 官方申請與費用", "https://www.immigration.govt.nz/visas/new-zealand-electronic-travel-authority-nzeta/"),
    ("New Zealand Traveller Declaration（NZTD）", "https://www.travellerdeclaration.govt.nz/"),
    ("紐西蘭生物安全：抵達申報規定", "https://www.mpi.govt.nz/bring-send-to-nz/bringing-and-posting-items-to-nz/how-to-declare-items-when-arriving-in-nz"),
    ("紐西蘭海關：攜帶藥品規定", "https://www.customs.govt.nz/travel-to-and-from-new-zealand/medicines"),
    ("NZTA：海外駕照與紐西蘭駕車規定", "https://nzta.govt.nz/travelling-on-our-roads/visitors-and-new-residents/driving-on-nz-roads"),
]
for label, url in sources:
    p = doc.add_paragraph(style="Checklist")
    p.add_run("↗  ")
    add_hyperlink(p, label, url)

p = doc.add_paragraph("資料核對日期：2026 年 7 月 10 日")
p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
p.runs[0].font.size = Pt(8.5); p.runs[0].font.color.rgb = RGBColor.from_string(GRAY)

# Prevent rows from splitting and set table borders/colors.
for table in doc.tables:
    tblPr = table._tbl.tblPr
    tblLayout = OxmlElement("w:tblLayout"); tblLayout.set(qn("w:type"), "fixed"); tblPr.append(tblLayout)
    for row in table.rows:
        trPr = row._tr.get_or_add_trPr()
        cantSplit = OxmlElement("w:cantSplit"); trPr.append(cantSplit)
        for cell in row.cells:
            for p in cell.paragraphs:
                for run in p.runs:
                    if run.font.name is None:
                        run.font.name = FONT
                        run._element.rPr.rFonts.set(qn("w:eastAsia"), FONT)

doc.core_properties.title = "紐西蘭行前準備確認清單"
doc.core_properties.subject = "台灣旅客紐西蘭行前檢查清單"
doc.core_properties.author = ""
doc.core_properties.keywords = "紐西蘭, 行前準備, NZeTA, NZTD, 自駕, 清單"
doc.save(OUT)
print(OUT)
