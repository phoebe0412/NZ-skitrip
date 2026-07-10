import fs from "node:fs/promises";
import { SpreadsheetFile, Workbook } from "@oai/artifact-tool";

const out = "/Users/phoebechou/Documents/紐西蘭行程/紐西蘭行前準備確認清單.xlsx";
const previewDir = "/Users/phoebechou/Documents/紐西蘭行程/.qa_nz_xlsx";

const items = [
  ["證件與入境", "確認護照姓名與機票完全一致", ""],
  ["證件與入境", "確認護照效期", "建議離開紐西蘭後仍至少有 3 個月效期"],
  ["證件與入境", "已取得 NZeTA", "每位旅客各自申請，兒童也需要；建議提早數週完成"],
  ["證件與入境", "已支付適用的 IVL 旅遊與保育費", "通常與 NZeTA 一起支付"],
  ["證件與入境", "已備妥回程或續程機票", ""],
  ["證件與入境", "已備妥住宿、行程與財力證明", "以備航空公司或移民官詢問"],
  ["證件與入境", "已將重要資料存成離線版本並另做雲端備份", "護照、NZeTA、機票、住宿與保險"],
  ["證件與入境", "出發前 24 小時內完成免費 NZTD 入境申報", "每位旅客都要填，包括嬰幼兒"],
  ["生物安全", "已逐一檢查手提與托運行李中的所有食品", "不確定就申報"],
  ["生物安全", "食品已在 NZTD 誠實申報", "包含零食、泡麵、茶葉、咖啡、調味料、肉、蛋、乳製品、蜂蜜、堅果與中藥材等"],
  ["生物安全", "動植物製品已申報", "包含種子、乾燥花、木／竹製品、羽毛與貝殼等"],
  ["生物安全", "使用過的戶外用品已清洗乾淨並申報", "登山鞋、帳篷、登山杖、露營、釣魚、潛水或高爾夫用品"],
  ["生物安全", "鞋底與戶外裝備無泥土、草籽或植物碎屑", "請放在容易取出檢查的位置"],
  ["生物安全", "不把飛機上的水果、三明治或其他食物帶下飛機", ""],
  ["生物安全", "已確認菸酒、現金、藥品及高價物品是否須申報", "不確定時主動詢問海關或檢疫人員"],
  ["保險與健康", "已投保海外旅遊保險", "涵蓋海外醫療與緊急後送"],
  ["保險與健康", "已確認班機延誤／取消、行李損失與租車自負額保障", ""],
  ["保險與健康", "特殊活動已納入保障範圍", "例如滑雪、跳傘或多日健行"],
  ["保險與健康", "處方藥保留原包裝並攜帶英文處方或醫師證明", ""],
  ["保險與健康", "藥品數量及申報符合規定", "一般處方藥通常不超過 3 個月；管制藥品通常不超過 1 個月"],
  ["保險與健康", "含偽麻黃鹼的感冒藥已確認規定", "備妥處方並申報"],
  ["保險與健康", "保單號碼、慢性病與過敏資訊已提供給同行者", ""],
  ["保險與健康", "已準備常用藥、防曬用品及簡易急救包", ""],
  ["自駕", "已攜帶有效的台灣駕照正本", "非自駕可略過本類別"],
  ["自駕", "已辦妥國際駕照或紐西蘭認可的英文譯本", "國際駕照須與台灣駕照正本一起攜帶"],
  ["自駕", "已確認租車駕駛人、年齡限制、押金、保險與自負額", ""],
  ["自駕", "已確認信用卡持卡人與主要駕駛人規定", ""],
  ["自駕", "已確認跨島、渡輪、異地還車與未鋪裝道路限制", ""],
  ["自駕", "已熟悉左側行駛、圓環讓車、單線橋與速限規則", ""],
  ["自駕", "每日行車時間留有餘裕", "紐西蘭道路常狹窄、多彎，地圖估時可能偏樂觀"],
  ["自駕", "冬季或南島山區已確認雪鏈、冬季輪胎與封路資訊", ""],
  ["金錢通訊", "已準備可海外交易的信用卡並確認海外交易功能", ""],
  ["金錢通訊", "已確認信用卡海外手續費與租車押金額度", ""],
  ["金錢通訊", "已準備少量紐幣現金", "偏遠地區另留備用"],
  ["金錢通訊", "已購買 eSIM／SIM 卡或開通漫遊", ""],
  ["金錢通訊", "已下載離線地圖與重要預約資料", ""],
  ["金錢通訊", "已準備 Type I 八字扁腳轉接頭", "紐西蘭電壓 230V、50Hz"],
  ["金錢通訊", "行動電源放在隨身行李", "不可放托運行李"],
  ["衣物裝備", "已準備防水、防風外套", ""],
  ["衣物裝備", "已準備保暖中層或輕羽絨外套", ""],
  ["衣物裝備", "已準備快乾衣物與可分層穿著的內層", ""],
  ["衣物裝備", "已準備好走、防滑且已穿習慣的鞋", ""],
  ["衣物裝備", "已準備帽子、太陽眼鏡與高係數防曬乳", ""],
  ["衣物裝備", "已準備水壺、小型雨具與個人盥洗用品", ""],
  ["衣物裝備", "冬季已加帶保暖帽、手套、發熱層及雪地用品", "非冬季可略過"],
  ["衣物裝備", "健行裝備已齊全", "頭燈、備用食物、急救包與離線步道資料"],
  ["衣物裝備", "偏遠步道已評估租用個人定位求救器 PLB", "無訊號或多日健行尤其重要"],
  ["行程確認", "國際／國內航班與行李額度已確認", ""],
  ["行程確認", "住宿、租車、渡輪及接送已確認", ""],
  ["行程確認", "熱門活動已預訂", "例如米佛峽灣、庫克山、Great Walk、冰河及觀星"],
  ["行程確認", "已再次查詢景點開放、道路施工、氣象與步道警示", "建議在出發前及活動當日再次確認"],
  ["行程確認", "跨城移動已預留天候、封路與渡輪延誤時間", ""],
  ["行程確認", "已將完整行程與緊急聯絡方式提供給家人", ""],
  ["行程確認", "已記下紐西蘭緊急電話 111", "警察、消防與救護車"],
];

const sources = [
  ["台灣旅客免簽資格", "https://www.immigration.govt.nz/visit/what-you-need-to-visit-new-zealand/visa-waiver-countries-and-territories/"],
  ["NZeTA 申請與費用", "https://www.immigration.govt.nz/visas/new-zealand-electronic-travel-authority-nzeta/"],
  ["NZTD 入境申報", "https://www.travellerdeclaration.govt.nz/"],
  ["生物安全申報規定", "https://www.mpi.govt.nz/bring-send-to-nz/bringing-and-posting-items-to-nz/how-to-declare-items-when-arriving-in-nz"],
  ["攜帶藥品規定", "https://www.customs.govt.nz/travel-to-and-from-new-zealand/medicines"],
  ["海外駕照與駕車規定", "https://nzta.govt.nz/travelling-on-our-roads/visitors-and-new-residents/driving-on-nz-roads"],
];

const wb = Workbook.create();
const sh = wb.worksheets.add("行前清單");
const src = wb.worksheets.add("官方連結");
sh.showGridLines = false;
src.showGridLines = false;

sh.mergeCells("A1:D1");
sh.getRange("A1").values = [["紐西蘭行前準備確認清單"]];
sh.getRange("A1:D1").format = { fill: "#1F4E79", font: { bold: true, color: "#FFFFFF", size: 20 }, horizontalAlignment: "center", verticalAlignment: "center" };
sh.getRange("A1:D1").format.rowHeight = 38;
sh.mergeCells("A2:D2");
sh.getRange("A2").values = [["在「完成狀態」欄選擇 ☑ 已完成，完成率會自動更新｜資料核對：2026-07-10"]];
sh.getRange("A2:D2").format = { fill: "#E8F1F8", font: { color: "#385A75", italic: true }, horizontalAlignment: "center", verticalAlignment: "center" };
sh.getRange("A2:D2").format.rowHeight = 25;

sh.getRange("A4:B5").values = [["已完成", null], ["總項目", null]];
sh.getRange("C4:D5").values = [["完成率", null], ["剩餘項目", null]];
sh.getRange("A4:A5").format = { fill: "#DDEBF7", font: { bold: true, color: "#1F4E79" } };
sh.getRange("C4:C5").format = { fill: "#DDEBF7", font: { bold: true, color: "#1F4E79" } };
sh.getRange("B4").formulas = [[`=COUNTIF(A8:A${7 + items.length},"☑ 已完成")`]];
sh.getRange("B5").formulas = [[`=COUNTA(C8:C${7 + items.length})`]];
sh.getRange("D4").formulas = [["=IF(B5=0,0,B4/B5)"]];
sh.getRange("D5").formulas = [["=B5-B4"]];
sh.getRange("B4:B5").format = { font: { bold: true, color: "#1F4E79", size: 14 }, horizontalAlignment: "center" };
sh.getRange("D4:D5").format = { font: { bold: true, color: "#2F6F5E", size: 14 }, horizontalAlignment: "center" };
sh.getRange("D4").format.numberFormat = "0%";
sh.getRange("A4:D5").format.borders = { preset: "outside", style: "thin", color: "#B8CAD8" };

sh.getRange("A7:D7").values = [["完成狀態", "類別", "確認項目", "提醒／備註"]];
const rows = items.map(([cat, item, note]) => ["☐ 未完成", cat, item, note]);
sh.getRange(`A8:D${7 + items.length}`).values = rows;
const table = sh.tables.add(`A7:D${7 + items.length}`, true, "NZChecklistTable");
table.style = "TableStyleMedium2";
table.showBandedRows = true;
table.showFilterButton = true;

sh.getRange(`A8:A${7 + items.length}`).dataValidation = { rule: { type: "list", values: ["☐ 未完成", "☑ 已完成", "— 不適用"] } };
sh.getRange(`A8:A${7 + items.length}`).format = { horizontalAlignment: "center", verticalAlignment: "center", font: { bold: true } };
sh.getRange(`B8:B${7 + items.length}`).format = { verticalAlignment: "center", font: { bold: true, color: "#1F4E79" } };
sh.getRange(`C8:D${7 + items.length}`).format = { wrapText: true, verticalAlignment: "center" };
sh.getRange(`A8:D${7 + items.length}`).conditionalFormats.addCustom('=$A8="☑ 已完成"', { fill: "#E2F0D9", font: { color: "#356044" } });
sh.getRange(`A8:D${7 + items.length}`).conditionalFormats.addCustom('=$A8="— 不適用"', { fill: "#F2F2F2", font: { color: "#808080", italic: true } });

sh.getRange("A:A").format.columnWidth = 14;
sh.getRange("B:B").format.columnWidth = 16;
sh.getRange("C:C").format.columnWidth = 44;
sh.getRange("D:D").format.columnWidth = 50;
sh.getRange(`A8:D${7 + items.length}`).format.rowHeight = 34;
sh.getRange("A7:D7").format.rowHeight = 27;
sh.freezePanes.freezeRows(7);

src.mergeCells("A1:B1");
src.getRange("A1").values = [["紐西蘭官方查詢連結"]];
src.getRange("A1:B1").format = { fill: "#1F4E79", font: { bold: true, color: "#FFFFFF", size: 18 }, horizontalAlignment: "center", verticalAlignment: "center" };
src.getRange("A1:B1").format.rowHeight = 36;
src.mergeCells("A2:B2");
src.getRange("A2").values = [["官方規定可能更新，出發前請再次開啟以下網址確認。"]];
src.getRange("A2:B2").format = { fill: "#E8F1F8", font: { color: "#385A75", italic: true }, horizontalAlignment: "center" };
src.getRange("A4:B4").values = [["主題", "官方網址"]];
src.getRange(`A5:B${4 + sources.length}`).values = sources;
const srcTable = src.tables.add(`A4:B${4 + sources.length}`, true, "OfficialSourcesTable");
srcTable.style = "TableStyleMedium2";
src.getRange("A:A").format.columnWidth = 28;
src.getRange("B:B").format.columnWidth = 88;
src.getRange(`B5:B${4 + sources.length}`).format = { wrapText: true, font: { color: "#0563C1" } };
src.getRange(`A5:B${4 + sources.length}`).format.rowHeight = 34;
src.freezePanes.freezeRows(4);

await fs.mkdir(previewDir, { recursive: true });
for (const [name, range, file] of [
  ["行前清單", "A1:D24", "checklist_top.png"],
  ["行前清單", `A25:D${7 + items.length}`, "checklist_bottom.png"],
  ["官方連結", `A1:B${4 + sources.length}`, "sources.png"],
]) {
  const p = await wb.render({ sheetName: name, range, scale: 1.2, format: "png" });
  await fs.writeFile(`${previewDir}/${file}`, new Uint8Array(await p.arrayBuffer()));
}

const inspect = await wb.inspect({ kind: "table", range: `行前清單!A1:D${7 + items.length}`, include: "values,formulas", tableMaxRows: 12, tableMaxCols: 4, maxChars: 6000 });
console.log(inspect.ndjson);
const errors = await wb.inspect({ kind: "match", searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A", options: { useRegex: true, maxResults: 100 }, summary: "final formula error scan" });
console.log(errors.ndjson);

const xlsx = await SpreadsheetFile.exportXlsx(wb);
await xlsx.save(out);
console.log(out);
