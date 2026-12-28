import fs from "node:fs/promises";
import os from "node:os";
import path from "node:path";
import { FileBlob, SpreadsheetFile } from "file:///C:/Users/Administrator/.cache/codex-runtimes/codex-primary-runtime/dependencies/node/node_modules/@oai/artifact-tool/dist/artifact_tool.mjs";
import JSZip from "file:///C:/Users/Administrator/.cache/codex-runtimes/codex-primary-runtime/dependencies/node/node_modules/jszip/lib/index.js";

const projectDir = "C:/Users/Administrator/Documents/ChatGPT/北九州之旅";
const inputPath = `${projectDir}/work/北九州10天9夜_建置來源.xlsx`;
const outputDir = `${projectDir}/outputs`;
const outputPath = `${outputDir}/北九州10天9夜_四人版.xlsx`;
const tempDir = path.join(os.tmpdir(), "north-kyushu-trip-verify");
const previewPath = path.join(tempDir, "詳細行程.png");

let previousPrepaidInputs = null;
let previousPrepaidTargetRows = [];
let previousHkdRate = null;
let previousPrepaidStatusIndex = 6;
try {
  const previousWorkbook = await SpreadsheetFile.importXlsx(await FileBlob.load(outputPath));
  const previousOverview = previousWorkbook.worksheets.getItem("總覽與設定");
  const previousPrepaid = previousWorkbook.worksheets.items.find((item) => ["支出", "出發前預付"].includes(item.name));
  if (previousPrepaid) {
    const rows = [10, 11, 16, 17, 18, 19, 20, 25, 26, 27, 28, 33, 34, 35];
    if (["JPY", "HKD", "TWD"].includes(String(previousPrepaid.getRange("C21").values[0][0] ?? ""))) rows.splice(7, 0, 21);
    previousPrepaidTargetRows = rows;
    previousPrepaidInputs = rows.map((row) => previousPrepaid.getRange(`A${row}:H${row}`).values[0]);
    previousHkdRate = previousPrepaid.getRange("B6").values[0][0];
    previousPrepaidStatusIndex = previousPrepaid.getRange("F9").values[0][0] === "付款狀態" ? 5 : 6;
  } else if (previousOverview.getRange("A34").values[0][0] === "出發前預付費用") {
    const rows = [38, 39, 44, 45, 46, 47, 48, 53, 54, 55, 56, 61, 62, 63];
    previousPrepaidTargetRows = [10, 11, 16, 17, 18, 19, 20, 25, 26, 27, 28, 33, 34, 35];
    previousPrepaidInputs = rows.map((row) => previousOverview.getRange(`A${row}:H${row}`).values[0]);
    previousHkdRate = previousOverview.getRange("B12").values[0][0];
  }
} catch {
  // First build or an older output without the prepaid section.
}

const workbook = await SpreadsheetFile.importXlsx(await FileBlob.load(inputPath));
const sheet = workbook.worksheets.getItem("詳細行程");

for (const table of [...sheet.tables.items]) table.delete();
const used = sheet.getUsedRange();
if (used) used.clear({ applyTo: "all" });
sheet.freezePanes.unfreeze();
sheet.showGridLines = false;

const rows = [
  ["項目", "1/4（一）", "1/5（二）", "1/6（三）", "1/7（四）", "1/8（五）", "1/9（六）", "1/10（日）", "1/11（一）", "1/12（二）", "1/13（三）"],
  ["城市", "別府", "由布院／熊本", "阿蘇／熊本", "熊本／長崎", "豪斯登堡／長崎", "長崎／福岡", "福岡", "福岡", "太宰府／小倉", "門司港／小倉／機場"],
  ["早餐", null, null, null, null, null, null, null, null, null, "小倉麗嘉皇家飯店早餐\n供應時間 06:30–10:00\n2027時間待出發前覆核"],
  ["上午", "3人：台北出發\n1/3 23:38 台北車站\n↓【機場捷運末班車｜49分；TWD160／人】\n1/4 00:27 桃園機場T1\n01:30前完成抵達機場\n03:00 星悅7G800台北起飛\n06:15 北九州機場抵達\n↓【機場巴士｜06:52→07:09】\n朽網站\n↓【Sonic 1號自由席｜07:24→08:33】\n別府站\n\n1人：香港出發\n00:25前抵達香港機場\n02:55 UO866香港起飛\n07:10 福岡機場國際線抵達\n↓【入境／領行李｜預留約60分】\n福岡機場國際線巴士站\n↓【西鐵機場巴士｜08:20目標；約15–25分；IC ¥380】\n博多站筑紫口\n↓【步行至JR月台／轉乘｜約25–35分】\n博多\n↓【Sonic 11號自由席｜09:21→11:33；¥6,380】\n別府站\n\n四人會合\n↓【步行｜約5分】\n別府住宿、寄放行李", "別府住宿退房\n↓【步行｜約5分】\n別府站\n↓【JR｜約15分】\n大分\n↓【由布2號｜08:20→09:08】\n由布院站寄放行李", "熊本住宿（辛島町）\n↓【步行｜約3分】\n辛島町\n↓【市電A系統｜約10分】\n熊本站\n↓【九州橫斷特急1號｜08:25→09:56】\n阿蘇站\n↓【產交巴士｜10:25→10:51】\n草千里", "熊本住宿退房、寄放行李\n↓【步行｜約12分】\n熊本城、加藤神社\n↓【步行】\n櫻之馬場城彩苑", "長崎住宿（大浦天主堂）\n↓【步行｜約2分】\n大浦天主堂\n↓【路面電車；新地中華街轉乘｜約25–30分】\n長崎站\n↓【快速Sea Side Liner｜07:40→09:09】\n豪斯登堡\n10:00開園、1 Day Passport入園", "長崎住宿（大浦天主堂）\n↓【路面電車；新地中華街轉乘｜約30分】\n和平公園\n↓【步行】\n原爆資料館", "福岡住宿（渡邊通）\n↓【依教會位置確認】\n教會\n10:00–13:00主日聚會", "福岡住宿（渡邊通）\n↓【地下鐵／步行｜約20–30分】\n大濠公園\n↓【步行】\n福岡城跡", "福岡住宿退房、寄放行李（渡邊通）\n↓【步行｜約10–12分】\n西鐵福岡（天神）\n↓【西鐵；二日市轉車｜約40–50分】\n太宰府站\n↓【步行】\n太宰府參道", "小倉住宿退房、寄放行李\n↓【空中走廊步行｜約3分】\n小倉站\n↓【JR普通車｜約15分】\n門司港\n↓【步行】\n門司港懷舊區"],
  ["午餐", null, null, null, null, null, null, null, null, null, null],
  ["下午", "別府站\n↓【龜之井巴士｜約25分】\n海地獄\n↓【龜之井巴士｜約25分】\n別府站\n↓【步行｜約5分】\n別府住宿", "由布院站\n↓【步行｜約25分】\n金鱗湖\n↓【步行】\n湯之坪街道、咖啡、小店\n↓【步行】\n由布院站", "草千里\n↓【火口線巴士】\n中岳火口\n↓【巴士】\n阿蘇火山博物館／草千里\n↓【產交巴士｜15:45→16:13】\n阿蘇站", "熊本城前\n↓【市電｜約25分】\n水前寺公園\n↓【步行】\n水前寺成趣園\n↓【市電】\n上通、下通商店街", "豪斯登堡園內\n遊樂設施、園區景點", "和平公園\n↓【路面電車】\n新地中華街\n↓【路面電車＋步行】\n大浦天主堂\n↓【步行】\n哥拉巴園", "教會\n↓【地鐵／步行】\n櫛田神社\n↓【步行】\n川端商店街\n↓【步行】\n博多運河城", "福岡城跡\n↓【地鐵】\n天神購物\n↓【JR至竹下＋步行約9分／巴士】\nLaLaport福岡\n1:1大型鋼彈", "太宰府參道\n↓【步行】\n太宰府天滿宮\n↓【西鐵｜約40–50分】\n西鐵福岡（天神）\n↓【步行｜約10–12分】\n福岡住宿取行李", "門司港懷舊區\n↓【JR｜約15分】\n小倉\n↓【步行】\n小倉城、商店街\n↓【步行至小倉站】\n小倉站\n↓【空中走廊步行｜約3分】\n小倉住宿取行李、四人分流"],
  ["晚餐", null, null, null, null, null, null, null, null, null, null],
  ["晚上", "別府住宿\n↓【步行】\n別府晚餐\n↓【步行】\n住宿休息", "由布院\n↓【由布院之森4號｜15:56→17:36】\n久留米\n↓【九州新幹線｜約30–40分】\n熊本站\n↓【市電A系統｜約10分】\n辛島町\n↓【步行｜約3分】\n熊本住宿、上下通晚餐", "阿蘇站\n↓【九州橫斷特急6號｜17:25→18:48】\n熊本站\n↓【市電A系統｜約10分】\n辛島町\n↓【步行｜約3分】\n晚餐、熊本住宿", "上通、下通商店街\n↓【步行】\n熊本住宿取行李\n↓【步行｜約3分】\n辛島町\n↓【市電A系統｜約10分】\n熊本站\n↓【九州新幹線＋Relay海鷗＋西九州新幹線｜19:38→21:34】\n長崎站\n↓【路面電車；新地中華街轉乘｜約25–30分】\n大浦天主堂\n↓【步行｜約2分】\n長崎住宿", "豪斯登堡園內步行\n燈飾、夜間表演\n20:35–20:45 光之盛宴\n21:00閉園\n↓【步行至豪斯登堡站｜約10–15分】\n↓【快速Sea Side Liner｜21:59→23:20】\n長崎站\n↓【路面電車；新地中華街轉乘｜約25–30分】\n長崎住宿（大浦天主堂）", "南山手\n↓【路面電車／巴士】\n稻佐山纜車站\n↓【纜車】\n稻佐山夜景\n19:40前開始下山\n↓【纜車＋市內交通】\n長崎住宿取行李\n↓【步行｜約2分】\n大浦天主堂\n↓【路面電車；新地中華街轉乘｜約25–30分】\n長崎站\n↓【西九州新幹線＋Relay海鷗｜21:18→22:47】\n博多\n↓【地下鐵七隈線｜約5–6分】\n渡邊通\n↓【步行｜約5分】\n福岡住宿", "博多運河城\n↓【步行／地鐵】\n博多／中洲牛腸鍋\n↓【地下鐵／步行】\n福岡住宿（渡邊通）", "LaLaport園內\n鋼彈夜間演出\n↓【步行至竹下站＋JR】\n博多\n↓【地下鐵七隈線｜約5–6分】\n渡邊通\n↓【步行｜約5分】\n福岡住宿", "福岡住宿（渡邊通）\n↓【步行｜約5分】\n渡邊通\n↓【地下鐵七隈線｜約5–6分】\n博多\n↓【山陽新幹線自由席｜約15–20分】\n小倉\n↓【空中走廊步行｜約3分】\n小倉住宿、商店街、晚餐", "1人：香港回程\n小倉住宿\n↓【空中走廊步行｜約3分】\n小倉站\n↓【山陽新幹線自由席｜約15–20分】\n博多\n↓【地下鐵｜約5分】\n18:25前抵達福岡機場\n20:55 UO695福岡起飛\n23:55 香港抵達\n\n3人：台北回程\n小倉住宿\n↓【空中走廊步行｜約3分】\n小倉站\n↓【機場巴士｜35–60分】\n21:20前抵達北九州機場\n23:50 星悅7G801北九州起飛\n1/14 01:30台北抵達"],
  ["行李", "抵達後帶往別府\n先寄放飯店", "全程帶4件行李\n由布院站寄放", "留在熊本飯店", "退房後留熊本飯店\n晚上取回並帶往長崎", "留在長崎飯店", "退房後留長崎飯店\n晚上取回並帶往福岡", "留在福岡飯店", "留在福岡飯店", "退房後留福岡飯店\n取回後帶往小倉", "退房後留小倉飯店\n前往機場前取回"],
  ["住宿", "別府", "熊本", "熊本", "長崎", "長崎", "福岡", "福岡", "福岡", "小倉", "機上"],
  ["預約／注意", "1/3 23:38機捷末班車\n1/4 01:30前到桃園機場T1\n台北3人：06:52機場巴士經朽網；錯過改走小倉\n香港1人：08:20西鐵機場巴士→Sonic 11號09:21→11:33\n後備：08:40巴士→Sonic 13號10:00→11:54\n西鐵2027班次待出發前覆核", "12/5 09:00（台港）\nKRP付費預約由布2號、由布院之森4號\n不計入6次免費指定席", "1/4別府站辦理\n九州橫斷特急1號、6號指定席\n先確認火口管制、積雪", "1/4別府站辦理\n熊本→新鳥栖、接力海鷗＋海鷗指定席\n19:38前抵達熊本站", "豪斯登堡1日護照\nSea Side Liner無指定席\n20:35光之盛宴；21:00閉園", "1/4別府站辦理\n海鷗＋接力海鷗指定席\n19:40前開始下山", "主日聚會固定\n餐廳另訂", "成人日假期\n預計人潮較多", "北九州Pass不含山陽新幹線\n另買附帶行李空間指定席", "福岡18:25前到機場\n北九州21:20前到機場\n1人山陽新幹線另買指定席"],
];

sheet.mergeCells("A1:K1");
sheet.getRange("A1").values = [["北九州10天9夜｜四人行程"]];
sheet.mergeCells("A2:K2");
sheet.getRange("A2").values = [["2027/1/4–1/13｜每格依序顯示景點、交通、下一景點；早餐、午餐、晚餐另列。"]];
sheet.getRange("A4:K14").values = rows;

const font = "Arial";
sheet.getRange("A1:K14").format.font = { name: font, size: 10, color: "#1F2937" };
sheet.getRange("A1").format.font = { name: font, size: 16, bold: true, color: "#17365D" };
sheet.getRange("A2").format.font = { name: font, size: 10, italic: true, color: "#5B6573" };
sheet.getRange("A4:K4").format = {
  fill: "#17365D",
  font: { name: font, size: 10, bold: true, color: "#FFFFFF" },
  horizontalAlignment: "center",
  verticalAlignment: "center",
  borders: { preset: "all", style: "thin", color: "#FFFFFF" },
};
sheet.getRange("A5:A14").format = {
  fill: "#D9EAF7",
  font: { name: font, size: 10, bold: true, color: "#17365D" },
  horizontalAlignment: "center",
  verticalAlignment: "center",
  borders: { preset: "all", style: "thin", color: "#B4C7DC" },
};
sheet.getRange("B5:K14").format = {
  fill: "#F7FAFC",
  font: { name: font, size: 10, color: "#1F2937" },
  horizontalAlignment: "left",
  verticalAlignment: "top",
  wrapText: true,
  borders: { preset: "all", style: "thin", color: "#D9E2F3" },
};
for (const col of ["C", "E", "G", "I", "K"]) {
  sheet.getRange(`${col}5:${col}14`).format.fill = "#F5F8FB";
}
sheet.getRange("B5:K5").format.font = { name: font, size: 10, bold: true, color: "#17365D" };
sheet.getRange("B13:K13").format.font = { name: font, size: 10, bold: true, color: "#17365D" };
sheet.getRange("B6:K11").format.font = { name: font, size: 10, bold: false, color: "#1F2937" };
for (const row of [6, 8, 10]) sheet.getRange(`B${row}:K${row}`).format.fill = "#FFFDF5";

sheet.getRange("A:A").format.columnWidth = 14;
sheet.getRange("B:K").format.columnWidth = 25;
sheet.getRange("1:1").format.rowHeight = 26;
sheet.getRange("2:2").format.rowHeight = 22;
sheet.getRange("3:3").format.rowHeight = 8;
sheet.getRange("4:4").format.rowHeight = 28;
sheet.getRange("5:5").format.rowHeight = 34;
sheet.getRange("6:6").format.rowHeight = 60;
sheet.getRange("7:7").format.rowHeight = 440;
sheet.getRange("8:8").format.rowHeight = 32;
sheet.getRange("9:9").format.rowHeight = 150;
sheet.getRange("10:10").format.rowHeight = 32;
sheet.getRange("11:11").format.rowHeight = 250;
sheet.getRange("12:12").format.rowHeight = 60;
sheet.getRange("13:13").format.rowHeight = 30;
sheet.getRange("14:14").format.rowHeight = 66;
sheet.freezePanes.freezeRows(4);
sheet.freezePanes.freezeColumns(1);

const overview = workbook.worksheets.getItem("總覽與設定");
const transit = workbook.worksheets.getItem("交通與寄物");
const hotels = workbook.worksheets.getItem("住宿預算");
const prepaid = workbook.worksheets.add("支出");
const d = (day) => 46387 + day;

// 總覽：保留工作用假設、完整預算及每日交通住宿拆分。
for (const table of [...overview.tables.items]) table.delete();
const overviewUsed = overview.getUsedRange();
if (overviewUsed) overviewUsed.clear({ applyTo: "all" });
overview.freezePanes.unfreeze();
overview.showGridLines = false;
overview.mergeCells("A1:F1");
overview.getRange("A1").values = [["北九州10天9夜｜預算與設定"]];
overview.mergeCells("A2:F2");
overview.getRange("A2").values = [["2027/1/4–1/13｜4位成人｜黃色為可修改輸入；金額以TWD顯示。"]];
overview.getRange("A4:B4").values = [["行程設定", "數值"]];
overview.getRange("A5:B11").values = [
  ["人數", 4],
  ["日圓匯率（TWD／JPY）", 0.21],
  ["北部九州JR五日券（JPY／人）", 16000],
  ["JR方案", "五日券"],
  ["住宿預算（TWD／晚）", 4000],
  ["餐飲預算（TWD／日）", 4000],
  ["旅遊日數", 10],
];
overview.getRange("D4:F4").values = [["完整預算", "金額（TWD）", "計算基礎"]];
overview.getRange("D5:D15").values = [["交通及寄物"],["住宿"],["餐飲"],["香港來回機票"],["台灣來回機票（3張）"],["豪斯登堡1日護照＋JR五日券"],["其他景點門票"],["住宿稅"],["零食"],["總預算"],["每人平均"]];
overview.getRange("E5:E15").formulas = [
  ["='交通與寄物'!H29*$B$6"],
  ["='住宿預算'!G10"],
  ["=$B$10*$B$11"],
  ["=8900"],
  ["=24969"],
  ["=SUM('支出'!E25,'支出'!E33)"],
  ["=4000"],
  ["=1260"],
  ["=10000"],
  ["=SUM(E5:E13)"],
  ["=E14/$B$5"],
];
overview.getRange("F5:F15").values = [
  ["採用交通方案×匯率"],["9晚×每晚預算"],["每日預算×10日"],["1張"],["3張合計"],["JR Pass：Trip.com HKD3,028.56；豪斯登堡：Klook HKD1,428"],["估算"],["估算"],["全程估算"],["不含購物、溫泉、臨時計程車"],["總預算÷4人"],
];
overview.getRange("A13:B16").values = [["交通住宿摘要", null],["交通及寄物（TWD）", null],["住宿預算（TWD）", null],["小計（TWD）", null]];
overview.getRange("B14:B16").formulas = [["=E5"],["=E6"],["=SUM(B14:B15)"]];
overview.getRange("A18:F18").values = [["日期","住宿地","交通及寄物（JPY）","交通（TWD）","住宿（TWD）","當日合計（TWD）"]];
const stays = ["別府","熊本①","熊本②","長崎①","長崎②","福岡①","福岡②","福岡③","小倉","機上"];
overview.getRange("A19:B28").values = stays.map((stay, index) => [d(4 + index), stay]);
for (let row = 19; row <= 28; row++) {
  overview.getRange(`C${row}`).formulas = [[`=SUMIFS('交通與寄物'!$H$5:$H$28,'交通與寄物'!$A$5:$A$28,A${row})`]];
  overview.getRange(`D${row}`).formulas = [[`=C${row}*$B$6`]];
  overview.getRange(`E${row}`).formulas = [[`=SUMIFS('住宿預算'!$F$5:$F$9,'住宿預算'!$A$5:$A$9,"<="&A${row},'住宿預算'!$B$5:$B$9,">"&A${row})`]];
  overview.getRange(`F${row}`).formulas = [[`=SUM(D${row}:E${row})`]];
}
overview.getRange("A30:F32").values = [
  ["注意事項", null, null, null, null, null],
  ["五日券效期1/5–1/9。由布2號及由布院之森需優先預約；2027正式班次及票價仍要覆核。", null, null, null, null, null],
  ["4件行李每件三邊約140cm，不屬JR特大行李；仍建議長途列車預約最後排附近座位。", null, null, null, null, null],
];

// 支出：預付款逐筆記錄；現金換匯只記實付 TWD，後續現金消費不重複入帳。
prepaid.showGridLines = false;
prepaid.mergeCells("A1:G1");
prepaid.getRange("A1").values = [["北九州10天9夜｜支出"]];
prepaid.mergeCells("A2:G2");
prepaid.getRange("A2").values = [["黃色為可修改輸入；每筆只填一種幣別。現金換匯只記實付TWD，該批日圓後續不再記細項。"]];
prepaid.getRange("A4:B4").values = [["匯率設定", "TWD"]];
prepaid.getRange("A5:A6").values = [["JPY → TWD"], ["HKD → TWD"]];
prepaid.getRange("B5").formulas = [["='總覽與設定'!B6"]];
prepaid.getRange("B6").values = [[typeof previousHkdRate === "number" ? previousHkdRate : 4]];

const prepaidHeader = [["項目／詳細資料", null, "幣別", "原幣金額", "換算TWD", "付款狀態", "備註"]];
const prepaidSections = [
  {
    bandRow: 8,
    headerRow: 9,
    title: "機票",
    rows: [
      [10, "星悅航空\n7G800｜1/4 台北 03:00 → 北九州 06:15\n7G801｜1/13 北九州 23:50 → 台北 01:30\n3人", "HKD", 6174, null, "已付", ""],
      [11, "香港快運\nUO866｜1/4 香港 02:55 → 福岡 07:10\nUO695｜1/13 福岡 20:55 → 香港 23:55\n1人", "HKD", 2225, null, "已付", ""],
    ],
    totalRow: 12,
  },
  {
    bandRow: 14,
    headerRow: 15,
    title: "住宿",
    rows: [
      [16, "別府龜之井飯店\n1/4–1/5｜1晚｜標準四人房", "JPY", 19931, null, "已付", ""],
      [17, "CANDEO HOTELS 熊本新市街\n1/5–1/7｜2晚｜豪華和洋式客房（邊間）", "JPY", 48447, null, "已付", ""],
      [18, "FAV LUX NAGASAKI\n1/7–1/9｜2晚｜豪華單室套房", "HKD", 2057.84, null, "已付", ""],
      [19, "Residence Hotel Hakata 20\n1/9–1/12｜3晚｜高級房（兩床）", "HKD", 4140.49, null, "已付", ""],
      [20, "小倉麗嘉皇家飯店\n1/12–1/13｜1晚｜豪華房（含4人早餐）", "HKD", 1388.18, null, "已付", ""],
      [21, "別府龜之井飯店\n沐浴稅（到店付款）", "HKD", 49.56, null, "未付", "到店付款"],
    ],
    totalRow: 22,
  },
  {
    bandRow: 23,
    headerRow: 24,
    title: "交通票券",
    rows: [
      [25, "北部九州JR五日券\nTrip.com會員價｜4位成人", "HKD", 3028.56, null, "已付", ""],
      [26, "熱門列車指定席／附加費", "JPY", null, null, "", ""],
      [27, "機場交通", "JPY", null, null, "", ""],
      [28, "其他預付交通", "JPY", null, null, "", ""],
    ],
    totalRow: 29,
  },
  {
    bandRow: 31,
    headerRow: 32,
    title: "門票／活動",
    rows: [
      [33, "豪斯登堡1日護照\nKlook｜HKD 357／人 × 4人", "HKD", 1428, null, "已付", ""],
      [34, "其他景點門票", "JPY", null, null, "", ""],
      [35, "其他預約活動", "JPY", null, null, "", ""],
    ],
    totalRow: 36,
  },
];

const prepaidInputRows = [];
for (const section of prepaidSections) {
  prepaid.mergeCells(`A${section.bandRow}:G${section.bandRow}`);
  prepaid.getRange(`A${section.bandRow}`).values = [[section.title]];
  prepaid.mergeCells(`A${section.headerRow}:B${section.headerRow}`);
  prepaid.getRange(`A${section.headerRow}:G${section.headerRow}`).values = prepaidHeader;
  const firstDataRow = section.rows[0][0];
  const lastDataRow = section.rows.at(-1)[0];
  for (const [row, details, currency, amount, _paidDate, status, note] of section.rows) {
    prepaidInputRows.push(row);
    prepaid.mergeCells(`A${row}:B${row}`);
    prepaid.getRange(`A${row}`).values = [[details]];
    prepaid.getRange(`C${row}:G${row}`).values = [[currency, amount, null, status, note]];
    prepaid.getRange(`E${row}`).formulas = [[`=IF(D${row}="","",IF(C${row}="TWD",D${row},IF(C${row}="JPY",D${row}*$B$5,IF(C${row}="HKD",D${row}*$B$6,""))))`]];
    prepaid.getRange(`C${row}`).dataValidation = { rule: { type: "list", values: ["JPY", "HKD", "TWD"] } };
    prepaid.getRange(`F${row}`).dataValidation = { rule: { type: "list", values: ["未付", "已付", "部分付款", "已退款"] } };
  }
  prepaid.mergeCells(`A${section.totalRow}:D${section.totalRow}`);
  prepaid.getRange(`A${section.totalRow}`).values = [[`${section.title}已付小計（TWD）`]];
  prepaid.getRange(`E${section.totalRow}`).formulas = [[`=SUMIFS(E${firstDataRow}:E${lastDataRow},F${firstDataRow}:F${lastDataRow},"已付")+SUMIFS(E${firstDataRow}:E${lastDataRow},F${firstDataRow}:F${lastDataRow},"部分付款")`]];
}

if (previousPrepaidInputs) {
  for (const row of prepaidInputRows) {
    const priorIndex = previousPrepaidTargetRows.indexOf(row);
    if (priorIndex < 0) continue;
    const prior = previousPrepaidInputs[priorIndex];
    if (!prior || prior.every((value) => value === null || value === "")) continue;
    if (row === 19 && String(prior[0] ?? "").startsWith("福岡住宿")) continue;
    if (row === 20 && String(prior[0] ?? "").startsWith("小倉住宿")) continue;
    if (row === 25 && String(prior[0] ?? "") === "北部九州JR五日券" && !prior[3]) continue;
    if (row === 25 && String(prior[0] ?? "").startsWith("豪斯登堡1日護照＋北部九州JR五日券")) continue;
    if (row === 33 && String(prior[0] ?? "") === "豪斯登堡1 Day Passport" && !prior[3]) continue;
    prepaid.getRange(`A${row}`).values = [[prior[0]]];
    prepaid.getRange(`C${row}:D${row}`).values = [[prior[2], prior[3]]];
    prepaid.getRange(`F${row}:G${row}`).values = [[prior[previousPrepaidStatusIndex], prior[previousPrepaidStatusIndex + 1]]];
  }
}

prepaid.getRange("A25").values = [["北部九州JR五日券\nTrip.com｜4位成人"]];
prepaid.getRange("A33").values = [["豪斯登堡1日護照\nKlook｜HKD 357／人 × 4人"]];
prepaid.getRange("F25:G25").values = [["已付", ""]];
prepaid.getRange("F33:G33").values = [["已付", ""]];
prepaid.getRange("A27").values = [["Nippon Rent-A-Car 熊本站新幹線口\n1/6｜08:00取車、20:00前還車｜冬胎｜安心コース＋CDW＋ECO"]];
prepaid.getRange("C27:D27").values = [["JPY", 12320]];
prepaid.getRange("F27:G27").values = [["已付", "固定租車款；油費、停車、火口道路另付｜付款卡別：另一張卡"]];

prepaid.mergeCells("A38:G38");
prepaid.getRange("A38").values = [["其他支出／現金換匯"]];
prepaid.mergeCells("A39:B39");
prepaid.getRange("A39:G39").values = prepaidHeader;
for (let row = 40; row <= 45; row++) {
  prepaid.mergeCells(`A${row}:B${row}`);
  prepaid.getRange(`E${row}`).formulas = [[`=IF(D${row}=\"\",\"\",IF(C${row}=\"TWD\",D${row},IF(C${row}=\"JPY\",D${row}*$B$5,IF(C${row}=\"HKD\",D${row}*$B$6,\"\"))))`]];
  prepaid.getRange(`C${row}`).dataValidation = { rule: { type: "list", values: ["JPY", "HKD", "TWD"] } };
  prepaid.getRange(`F${row}`).dataValidation = { rule: { type: "list", values: ["未付", "已付", "部分付款", "已退款"] } };
}
prepaid.getRange("A40").values = [["日圓換匯\n日期 2026/11/20"]];
prepaid.getRange("C40:D40").values = [["TWD", 5228]];
prepaid.getRange("F40:G40").values = [["已付", "換得 JPY 25,000｜實際匯率 0.20912 TWD／JPY｜付款方式待補｜後續現金消費不逐筆記帳"]];
prepaid.getRange("A41").values = [["SIM卡\n吃到飽／10天｜1張"]];
prepaid.getRange("C41:D41").values = [["TWD", 951]];
prepaid.getRange("F41:G41").values = [["已付", "付款卡別：另一張卡"]];
prepaid.mergeCells("A46:D46");
prepaid.getRange("A46").values = [["其他支出／現金換匯已付小計（TWD）"]];
prepaid.getRange("E46").formulas = [["=SUMIFS(E40:E45,F40:F45,\"已付\")+SUMIFS(E40:E45,F40:F45,\"部分付款\")"]];

prepaid.mergeCells("A48:G48");
prepaid.getRange("A48").values = [["已付摘要"]];
prepaid.getRange("A49:A52").values = [["JPY 已付原幣"], ["HKD 已付原幣"], ["TWD 已付原幣"], ["全部換算 TWD"]];
prepaid.getRange("B49:B52").formulas = [
  ["=SUMIFS(D10:D35,C10:C35,\"JPY\",F10:F35,\"已付\")+SUMIFS(D10:D35,C10:C35,\"JPY\",F10:F35,\"部分付款\")+SUMIFS(D40:D45,C40:C45,\"JPY\",F40:F45,\"已付\")+SUMIFS(D40:D45,C40:C45,\"JPY\",F40:F45,\"部分付款\")"],
  ["=SUMIFS(D10:D35,C10:C35,\"HKD\",F10:F35,\"已付\")+SUMIFS(D10:D35,C10:C35,\"HKD\",F10:F35,\"部分付款\")+SUMIFS(D40:D45,C40:C45,\"HKD\",F40:F45,\"已付\")+SUMIFS(D40:D45,C40:C45,\"HKD\",F40:F45,\"部分付款\")"],
  ["=SUMIFS(D10:D35,C10:C35,\"TWD\",F10:F35,\"已付\")+SUMIFS(D10:D35,C10:C35,\"TWD\",F10:F35,\"部分付款\")+SUMIFS(D40:D45,C40:C45,\"TWD\",F40:F45,\"已付\")+SUMIFS(D40:D45,C40:C45,\"TWD\",F40:F45,\"部分付款\")"],
  ["=SUM(E12,E22,E29,E36,E46)"],
];
prepaid.getRange("D49:D51").values = [["尚未付款項數"], ["總預算（TWD）"], ["扣除已付參考餘額"]];
prepaid.getRange("E49:E51").formulas = [["=COUNTIFS(F10:F35,\"未付\")+COUNTIFS(F40:F45,\"未付\")"], ["='總覽與設定'!E14"], ["=E50-B52"]];

overview.getRange("A1:F32").format.font = { name: font, size: 10, color: "#1F2937" };
overview.getRange("A1").format.font = { name: font, size: 16, bold: true, color: "#17365D" };
overview.getRange("A2").format.font = { name: font, size: 10, italic: true, color: "#5B6573" };
for (const address of ["A4:B4", "D4:F4", "A18:F18"]) overview.getRange(address).format = { fill: "#17365D", font: { name: font, size: 10, bold: true, color: "#FFFFFF" }, horizontalAlignment: "center", verticalAlignment: "center", borders: { preset: "all", style: "thin", color: "#FFFFFF" } };
overview.getRange("A5:B11").format.borders = { preset: "inside", style: "thin", color: "#D9E2F3" };
overview.getRange("B5:B11").format.fill = "#FFF2CC";
overview.getRange("D5:F15").format.borders = { preset: "inside", style: "thin", color: "#D9E2F3" };
overview.getRange("E14:E15").format = { fill: "#D9EAD3", font: { name: font, size: 11, bold: true, color: "#17365D" }, numberFormat: "#,##0" };
overview.getRange("A13:B13").format = { fill: "#D9EAF7", font: { name: font, size: 10, bold: true, color: "#17365D" } };
overview.getRange("A16:B16").format.font = { name: font, size: 10, bold: true, color: "#17365D" };
overview.getRange("A19:F28").format.borders = { preset: "inside", style: "thin", color: "#E5E7EB" };
overview.getRange("A30:F30").format = { fill: "#D9EAF7", font: { name: font, size: 10, bold: true, color: "#17365D" } };
overview.getRange("A31:F32").format = { fill: "#F7FAFC", font: { name: font, size: 10, color: "#5B6573" }, wrapText: true };
prepaid.getRange("A1:G52").format.font = { name: font, size: 10, color: "#1F2937" };
prepaid.getRange("A1").format.font = { name: font, size: 16, bold: true, color: "#17365D" };
prepaid.getRange("A2").format.font = { name: font, size: 10, italic: true, color: "#5B6573" };
prepaid.getRange("A4:B4").format = { fill: "#17365D", font: { name: font, size: 10, bold: true, color: "#FFFFFF" }, horizontalAlignment: "center", verticalAlignment: "center", borders: { preset: "all", style: "thin", color: "#FFFFFF" } };
prepaid.getRange("A5:B6").format.borders = { preset: "inside", style: "thin", color: "#D9E2F3" };
prepaid.getRange("B5").format.fill = "#F3F4F6";
prepaid.getRange("B6").format.fill = "#FFF2CC";
for (const section of prepaidSections) {
  prepaid.getRange(`A${section.bandRow}:G${section.bandRow}`).format = { fill: "#B4C7DC", font: { name: font, size: 11, bold: true, color: "#17365D" }, borders: { preset: "outside", style: "thin", color: "#9FBAD0" } };
  prepaid.getRange(`A${section.headerRow}:G${section.headerRow}`).format = { fill: "#17365D", font: { name: font, size: 10, bold: true, color: "#FFFFFF" }, horizontalAlignment: "center", verticalAlignment: "center", wrapText: true, borders: { preset: "all", style: "thin", color: "#FFFFFF" } };
  const firstDataRow = section.rows[0][0];
  const lastDataRow = section.rows.at(-1)[0];
  prepaid.getRange(`A${firstDataRow}:G${lastDataRow}`).format.borders = { preset: "inside", style: "thin", color: "#E5E7EB" };
  prepaid.getRange(`A${firstDataRow}:D${lastDataRow}`).format.fill = "#FFF2CC";
  prepaid.getRange(`F${firstDataRow}:G${lastDataRow}`).format.fill = "#FFF2CC";
  prepaid.getRange(`E${firstDataRow}:E${lastDataRow}`).format.fill = "#F3F4F6";
  prepaid.getRange(`A${firstDataRow}:B${lastDataRow}`).format = { wrapText: true, verticalAlignment: "top" };
  prepaid.getRange(`A${section.totalRow}:E${section.totalRow}`).format = { fill: "#D9EAF7", font: { name: font, size: 10, bold: true, color: "#17365D" }, borders: { preset: "outside", style: "thin", color: "#B4C7DC" } };
}
prepaid.getRange("A38:G38").format = { fill: "#B4C7DC", font: { name: font, size: 11, bold: true, color: "#17365D" }, borders: { preset: "outside", style: "thin", color: "#9FBAD0" } };
prepaid.getRange("A39:G39").format = { fill: "#17365D", font: { name: font, size: 10, bold: true, color: "#FFFFFF" }, horizontalAlignment: "center", verticalAlignment: "center", wrapText: true, borders: { preset: "all", style: "thin", color: "#FFFFFF" } };
prepaid.getRange("A40:G45").format.borders = { preset: "inside", style: "thin", color: "#E5E7EB" };
prepaid.getRange("A40:D45").format.fill = "#FFF2CC";
prepaid.getRange("F40:G45").format.fill = "#FFF2CC";
prepaid.getRange("E40:E45").format.fill = "#F3F4F6";
prepaid.getRange("A40:B45").format = { wrapText: true, verticalAlignment: "top" };
prepaid.getRange("G40:G45").format = { wrapText: true, verticalAlignment: "top" };
prepaid.getRange("A46:E46").format = { fill: "#D9EAF7", font: { name: font, size: 10, bold: true, color: "#17365D" }, borders: { preset: "outside", style: "thin", color: "#B4C7DC" } };
prepaid.getRange("A48:G48").format = { fill: "#17365D", font: { name: font, size: 11, bold: true, color: "#FFFFFF" }, borders: { preset: "outside", style: "thin", color: "#17365D" } };
prepaid.getRange("A49:B52").format.borders = { preset: "inside", style: "thin", color: "#D9E2F3" };
prepaid.getRange("D49:E51").format.borders = { preset: "inside", style: "thin", color: "#D9E2F3" };
prepaid.getRange("A52:B52").format = { fill: "#D9EAD3", font: { name: font, size: 11, bold: true, color: "#17365D" } };
prepaid.getRange("D51:E51").format.font = { name: font, size: 10, bold: true, color: "#17365D" };
overview.getRange("B5").format.numberFormat = "0";
overview.getRange("B6").format.numberFormat = "0.00";
overview.getRange("B7:B11").format.numberFormat = "#,##0";
overview.getRange("E5:E15").format.numberFormat = "#,##0";
overview.getRange("B14:B16").format.numberFormat = "#,##0";
overview.getRange("A19:A28").format.numberFormat = "m/d";
overview.getRange("C19:F28").format.numberFormat = "#,##0";
prepaid.getRange("B5:B6").format.numberFormat = "0.00";
prepaid.getRange("D10:E36").format.numberFormat = "#,##0.00";
prepaid.getRange("D40:E46").format.numberFormat = "#,##0.00";
prepaid.getRange("B49:B52").format.numberFormat = "#,##0.00";
prepaid.getRange("E49:E51").format.numberFormat = "#,##0.00";
overview.getRange("A:A").format.columnWidth = 27;
overview.getRange("B:B").format.columnWidth = 16;
overview.getRange("C:C").format.columnWidth = 20;
overview.getRange("D:D").format.columnWidth = 25;
overview.getRange("E:E").format.columnWidth = 16;
overview.getRange("F:F").format.columnWidth = 30;
overview.getRange("31:32").format.rowHeight = 32;
overview.freezePanes.freezeRows(2);
prepaid.getRange("A:A").format.columnWidth = 34;
prepaid.getRange("B:B").format.columnWidth = 18;
prepaid.getRange("C:C").format.columnWidth = 12;
prepaid.getRange("D:E").format.columnWidth = 15;
prepaid.getRange("F:F").format.columnWidth = 14;
prepaid.getRange("G:G").format.columnWidth = 28;
prepaid.getRange("2:2").format.rowHeight = 24;
for (const row of prepaidInputRows) prepaid.getRange(`${row}:${row}`).format.rowHeight = 62;
prepaid.getRange("40:40").format.rowHeight = 62;
prepaid.getRange("41:45").format.rowHeight = 42;
prepaid.freezePanes.unfreeze();

// 交通：摘要、JR Pass、Pass以外交通、寄物四區。
const rawTransitRows = transit.getRange("A5:J28").values;
const fastestRouteOverrides = new Map([
  ["原三人：北九州機場→小倉→別府", { name: "原三人：北九州機場→朽網→別府", unitPrice: 4760, note: "主方案：機場巴士06:52→07:09；Sonic 1號自由席07:24→08:33；正常票價¥4,760／人。錯過時改走小倉備案", source: "北九州機場、JR九州（2026-11-10確認）" }],
  ["第四位：福岡機場→博多→別府", { unitPrice: 6760, note: "西鐵機場巴士IC優惠¥380＋博多→別府Sonic正常自由席¥6,380；巴士約15–25分，Sonic 11號09:21→11:33", source: "西鐵、JR九州（2026-11-10確認；2027巴士班次待覆核）" }],
  ["別府→大分→由布院→久留米→熊本JR單買估算", { note: "由布院後最快實用接法；非別府直達熊本最快", source: "JR九州官方時刻表" }],
  ["熊本往返阿蘇JR指定席", { note: "九州橫斷特急1號 08:25→09:56；6號 17:25→18:48；最快直達", source: "JR九州官方時刻表" }],
  ["熊本至長崎JR網路票", { note: "九州新幹線→Relay海鷗→西九州新幹線；最快約2小時04分；轉乘2次" }],
  ["長崎往返豪斯登堡JR單買估算", { note: "JR快速經早岐方向；約1小時30分；最快JR接法" }],
  ["長崎至博多JR網路票", { note: "西九州新幹線＋Relay海鷗；最快約1小時20分" }],
  ["由布2號KRP提前劃位", { note: "2026/12/5 09:00（台港）付費預約；不計入6次免費指定席", source: "JR九州PASS Online Booking" }],
  ["由布院之森4號KRP提前劃位", { note: "2026/12/5 09:00（台港）付費預約；不計入6次免費指定席", source: "JR九州PASS Online Booking" }],
  ["阿蘇站往返草千里巴士", { note: "¥1,000／程；4人來回¥8,000；2027班次尚未公布", source: "產交巴士（2026-11-10確認）" }],
  ["長崎市電一日券", { note: "成人一日乘車券¥600；4人¥2,400", source: "長崎電氣軌道（2026-11-10確認）" }],
  ["西鐵天神往返太宰府", { note: "西鐵福岡（天神）↔太宰府¥480／程；4人來回¥3,840", source: "西日本鐵道（2026-11-10確認）" }],
  ["博多往返天神地鐵", { name: "渡邊通→博多地下鐵", unitPrice: 210, count: 1, note: "實際行程只搭一次；酒店↔天神步行", source: "福岡市地下鐵（2026-11-10確認）" }],
  ["博多至小倉Sonic網路票", { name: "博多至小倉山陽新幹線自由席", unitPrice: 2160, note: "乘車券¥1,170＋自由席特急券¥990；約15–20分；北九州Pass不涵蓋", source: "JR西日本（2026-11-10確認）" }],
  ["小倉往返門司港普通列車", { note: "¥340／程；4人來回¥2,720", source: "JR九州（2026-11-10確認）" }],
  ["分流至福岡及北九州機場", { name: "分流：1人山陽新幹線至福岡機場；3人北九州機場巴士", unitPrice: 4550, note: "1人：新幹線¥2,160＋地下鐵¥260；3人：機場巴士¥2,130", source: "JR西日本、福岡市地下鐵、北九州機場（2026-11-10確認）" }],
]);
const normalizedTransitRows = rawTransitRows.map((row) => {
  const override = fastestRouteOverrides.get(String(row[1] ?? ""));
  if (!override) return row;
  const next = [...row];
  if (override.name) next[1] = override.name;
  if (override.unitPrice) next[2] = override.unitPrice;
  if (override.count) next[4] = override.count;
  if (override.note) next[8] = override.note;
  if (override.source) next[9] = override.source;
  return next;
});
const ordinaryTransitRows = normalizedTransitRows.filter((row) => Number(row[4] ?? 0) !== 0 && !String(row[1] ?? "").match(/寄物|KRP提前|五日券/));
const passCoveredRows = ordinaryTransitRows.filter((row) => row[6] === "是");
const otherTransitRows = ordinaryTransitRows.filter((row) => row[6] !== "是");
const passTransitRows = normalizedTransitRows.filter((row) => String(row[1] ?? "").match(/KRP提前|五日券/));
const baggageTransitRows = normalizedTransitRows.filter((row) => String(row[1] ?? "").includes("寄物"));
const sourceLabel = (source) => {
  const value = String(source ?? "");
  if (value.includes("railpass")) return "JR九州通票";
  if (value.includes("jrkyushu-kippu")) return "JR九州網路票";
  if (value.includes("sankobus")) return "產交巴士";
  if (value.includes("naga-den")) return "長崎電氣軌道";
  if (value.includes("at-nagasaki")) return "長崎觀光";
  if (value.includes("subway.city.fukuoka")) return "福岡市地下鐵";
  if (value.includes("nishitetsu")) return "西鐵";
  return value;
};
const jrBookingRows = [
  ["1/4｜北九州機場→朽網→別府（3人）", "機場巴士＋Sonic 1號", "PASS外／另購", "Sonic自由席", "06:52巴士；07:24列車", 0, "公共行李區", "主方案；錯過改走小倉", "北九州機場、JR九州"],
  ["1/4｜福岡機場國際線→博多→別府（1人）", "西鐵機場巴士＋Sonic 11號", "PASS外／另購", "Sonic自由席", "08:20巴士；09:21列車", 0, "巴士行李艙＋列車公共行李區", "當天購買；錯過改Sonic 13號", "西鐵、JR九州"],
  ["1/5｜別府→大分", "JR普通車", "PASS涵蓋", "普通車", "不需劃位", 0, "一般行李", "直接乘車", "JR九州"],
  ["1/5｜大分→由布院", "由布2號", "KRP線上付費", "指定席", "12/5 09:00（台港）", 0, "無專用行李區；行李尚輕", "待線上預約", "JR九州PASS Online Booking"],
  ["1/5｜由布院→久留米", "由布院之森4號", "KRP線上付費", "全車指定席", "12/5 09:00（台港）", 0, "公共行李區", "待線上預約", "JR九州PASS Online Booking"],
  ["1/5｜久留米→熊本", "九州新幹線", "PASS涵蓋", "指定席", "1/4別府站窗口", 1, "要求附帶行李放置處座位", "待車站辦理", "JR九州"],
  ["1/6｜熊本→阿蘇", "九州橫斷特急1號", "PASS涵蓋", "指定席", "1/4別府站窗口", 1, "大行李留在熊本飯店", "待車站辦理", "JR九州"],
  ["1/6｜阿蘇→熊本", "九州橫斷特急6號", "PASS涵蓋", "指定席", "1/4別府站窗口", 1, "大行李留在熊本飯店", "待車站辦理", "JR九州"],
  ["1/7｜熊本→新鳥栖", "九州新幹線", "PASS涵蓋", "指定席", "1/4別府站窗口", 1, "要求附帶行李放置處座位", "待車站辦理", "JR九州"],
  ["1/7｜新鳥栖→長崎", "接力海鷗＋海鷗", "PASS涵蓋", "連續轉乘指定席", "1/4別府站窗口", 1, "接力海鷗公共行李區；海鷗要求行李座位", "待車站辦理", "JR九州"],
  ["1/8｜長崎↔豪斯登堡", "Sea Side Liner", "PASS涵蓋", "普通／快速車", "無指定席", 0, "大行李留在長崎飯店", "直接乘車", "JR九州"],
  ["1/9｜長崎→博多", "海鷗＋接力海鷗", "PASS涵蓋", "連續轉乘指定席", "1/4別府站窗口", 1, "海鷗要求行李座位；接力海鷗公共行李區", "待車站辦理", "JR九州"],
  ["1/11｜博多↔竹下", "JR普通車", "PASS外／IC卡", "普通車", "不需劃位", 0, "一般行李", "當天乘車", "JR九州"],
  ["1/12｜博多→小倉", "山陽新幹線", "PASS外／另購", "指定席", "12/12起可預約", 0, "要求附帶行李空間座位", "待另購", "JR西日本"],
  ["1/13｜小倉↔門司港", "JR普通車", "PASS外／IC卡", "普通車", "不需劃位", 0, "大行李留在小倉飯店", "當天乘車", "JR九州"],
  ["1/13｜小倉→博多（1人）", "山陽新幹線", "PASS外／另購", "指定席", "12/13起可預約", 0, "要求附帶行李空間座位", "待另購", "JR西日本"],
];
const dayName = { 4: "一", 5: "二", 6: "三", 7: "四", 8: "五", 9: "六", 10: "日", 11: "一", 12: "二", 13: "三" };
const dayOf = (value) => new Date(value).getUTCDate();
const dateRefs = new Map();
const singleRefs = [];
const adoptedRefs = [];

for (const table of [...transit.tables.items]) table.delete();
const transitUsed = transit.getUsedRange();
if (transitUsed) transitUsed.clear({ applyTo: "all" });
transit.getRange("A1:Z100").dataValidation = null;
transit.freezePanes.unfreeze();
transit.showGridLines = false;
transit.mergeCells("A1:I1");
transit.getRange("A1").values = [["交通與寄物｜採用方案及明細"]];
transit.mergeCells("A2:I2");
transit.getRange("A2").values = [["JR Pass涵蓋車程獨立顯示；黃色為可修改輸入，綠色為目前採用金額。"]];
transit.getRange("A4:B4").values = [["方案摘要", "數值"]];
transit.getRange("A5:A10").values = [["採用方案"],["通票效期"],["全程單買（JPY）"],["採用方案（JPY）"],["節省（JPY）"],["採用方案（TWD）"]];
transit.getRange("B5:B10").values = [["五日券"],["1/5–1/9"],[null],[null],[null],[null]];
transit.getRange("B5").dataValidation = { rule: { type: "list", values: ["五日券", "單買"] } };

transit.mergeCells("D4:I4");
transit.getRange("D4").values = [["訂位摘要"]];
transit.getRange("D5:D9").values = [["KRP Reservation No."],["付費提前預約"],["免費指定席"],["1/4辦理地點"],["行李尺寸"]];
transit.getRange("E5:I5").merge();
transit.getRange("E6:I6").merge();
transit.getRange("E7:I7").merge();
transit.getRange("E8:I8").merge();
transit.getRange("E9:I9").merge();
transit.getRange("E5").values = [["已取得（完整號碼不寫入Excel）"]];
transit.getRange("E6").values = [["由布2號、由布院之森4號｜12/5 09:00台港時間"]];
transit.getRange("E7").values = [["6／6次｜1/4於別府站窗口辦理"]];
transit.getRange("E8").values = [["別府站｜兌換PASS、領取線上預約票、辦理6次免費指定席"]];
transit.getRange("E9").values = [["4件，每件三邊約140cm；不屬強制預約特大行李"]];

const passHeader = [["日期／JR路線／項目","單價（JPY）","人數／件數","次數","涵蓋方式","單買金額","採用金額","指定席／限制","來源"]];
const otherHeader = [["路線／項目","單價（JPY）","人數／件數","次數","付款方式","單買金額","採用金額","估算／限制","來源"]];
let transitRow = 12;
transit.mergeCells(`A${transitRow}:I${transitRow}`);
transit.getRange(`A${transitRow}`).values = [["JR車票與劃位總表"]];
const bookingSectionRow = transitRow;
transitRow++;
transit.getRange(`A${transitRow}:I${transitRow}`).values = [["日期／路段","列車","通票／付款","座位","辦理時間","6次額度","行李安排","狀態／動作","來源"]];
const bookingHeaderRow = transitRow;
transitRow++;
const bookingDataStartRow = transitRow;
transit.getRange(`A${transitRow}:I${transitRow + jrBookingRows.length - 1}`).values = jrBookingRows;
const bookingDataEndRow = transitRow + jrBookingRows.length - 1;
transit.getRange("E7").formulas = [[`=SUM(F${bookingDataStartRow}:F${bookingDataEndRow})&"／6次｜1/4於別府站窗口辦理"`]];
transitRow = bookingDataEndRow + 2;

transit.mergeCells(`A${transitRow}:I${transitRow}`);
transit.getRange(`A${transitRow}`).values = [["JR PASS｜涵蓋車程及預約"]];
const passSectionRow = transitRow;
transitRow++;
transit.getRange(`A${transitRow}:I${transitRow}`).values = passHeader;
const passHeaderRow = transitRow;
transitRow++;

const passDataRows = [];
for (const row of passCoveredRows) {
  const current = transitRow;
  const day = dayOf(row[0]);
  transit.getRange(`A${current}:I${current}`).values = [[`1/${day}（${dayName[day]}）\n${row[1]}`, row[2], row[3], row[4], "JR Pass涵蓋", null, null, row[8], sourceLabel(row[9])]];
  transit.getRange(`F${current}`).formulas = [[`=B${current}*C${current}*D${current}`]];
  transit.getRange(`G${current}`).formulas = [[`=IF($B$5="五日券",0,F${current})`]];
  singleRefs.push(`F${current}`);
  adoptedRefs.push(`G${current}`);
  passDataRows.push(current);
  const refs = dateRefs.get(day) ?? [];
  refs.push(`G${current}`);
  dateRefs.set(day, refs);
  transitRow++;
}

transit.mergeCells(`A${transitRow}:I${transitRow}`);
transit.getRange(`A${transitRow}`).values = [["指定席預約與通票"]];
const passBookingSectionRow = transitRow;
transitRow++;
for (const row of passTransitRows) {
  const current = transitRow;
  const day = dayOf(row[0]);
  const isPassPurchase = String(row[1] ?? "").includes("五日券");
  const item = isPassPurchase ? "北部九州JR五日券" : row[1];
  const note = isPassPurchase ? "Trip.com購買HKD3,028.56／4人，另列於總預算" : row[8];
  const source = isPassPurchase ? "Trip.com" : sourceLabel(row[9]);
  transit.getRange(`A${current}:I${current}`).values = [[`1/${day}（${dayName[day]}）\n${item}`, row[2], row[3], row[4], isPassPurchase ? "已另行購買" : "預約附加費", null, null, note, source]];
  transit.getRange(`F${current}`).formulas = [["=0"]];
  transit.getRange(`G${current}`).formulas = [[`=IF($B$5="五日券",B${current}*C${current}*D${current},0)`]];
  singleRefs.push(`F${current}`);
  adoptedRefs.push(`G${current}`);
  passDataRows.push(current);
  const refs = dateRefs.get(day) ?? [];
  refs.push(`G${current}`);
  dateRefs.set(day, refs);
  transitRow++;
}

transitRow++;
transit.mergeCells(`A${transitRow}:I${transitRow}`);
transit.getRange(`A${transitRow}`).values = [["JR PASS 以外交通"]];
const otherSectionRow = transitRow;
transitRow++;
transit.getRange(`A${transitRow}:I${transitRow}`).values = otherHeader;
const otherHeaderRow = transitRow;
transitRow++;
const otherDataRows = [];
for (const day of [...new Set(otherTransitRows.map((row) => dayOf(row[0])))]) {
  transit.mergeCells(`A${transitRow}:I${transitRow}`);
  transit.getRange(`A${transitRow}`).values = [[`1/${day}（${dayName[day]}）`]];
  const bandRow = transitRow;
  transitRow++;
  const rowsForDay = otherTransitRows.filter((row) => dayOf(row[0]) === day);
  for (const row of rowsForDay) {
    const current = transitRow;
    transit.getRange(`A${current}:I${current}`).values = [[row[1], row[2], row[3], row[4], "另外付款", null, null, row[8], sourceLabel(row[9])]];
    transit.getRange(`F${current}`).formulas = [[`=B${current}*C${current}*D${current}`]];
    transit.getRange(`G${current}`).formulas = [[`=F${current}`]];
    singleRefs.push(`F${current}`);
    adoptedRefs.push(`G${current}`);
    otherDataRows.push(current);
    const refs = dateRefs.get(day) ?? [];
    refs.push(`G${current}`);
    dateRefs.set(day, refs);
    transitRow++;
  }
  transit.getRange(`A${bandRow}:I${bandRow}`).format = { fill: "#D9EAF7", font: { name: font, size: 10, bold: true, color: "#17365D" }, borders: { bottom: { style: "thin", color: "#B4C7DC" } } };
}

transitRow++;
transit.mergeCells(`A${transitRow}:I${transitRow}`);
transit.getRange(`A${transitRow}`).values = [["行李寄放"]];
const baggageSectionRow = transitRow;
transitRow++;
transit.getRange(`A${transitRow}:I${transitRow}`).values = otherHeader;
const baggageHeaderRow = transitRow;
transitRow++;
const baggageDataRows = [];
for (const row of baggageTransitRows) {
  const current = transitRow;
  transit.getRange(`A${current}:I${current}`).values = [[row[1], row[2], row[3], row[4], "另外付款", null, null, `${row[8]}；4件行李每件三邊約140cm`, sourceLabel(row[9])]];
  transit.getRange(`F${current}`).formulas = [[`=B${current}*C${current}*D${current}`]];
  transit.getRange(`G${current}`).formulas = [[`=F${current}`]];
  singleRefs.push(`F${current}`);
  adoptedRefs.push(`G${current}`);
  baggageDataRows.push(current);
  const day = dayOf(row[0]);
  const refs = dateRefs.get(day) ?? [];
  refs.push(`G${current}`);
  dateRefs.set(day, refs);
  transitRow++;
}

const totalRow = transitRow + 1;
transit.getRange(`A${totalRow}:I${totalRow}`).values = [["全程合計",null,null,null,null,null,null,"F欄為單買；G欄為目前採用方案。",null]];
transit.getRange(`F${totalRow}`).formulas = [[`=SUM(${singleRefs.join(",")})`]];
transit.getRange(`G${totalRow}`).formulas = [[`=SUM(${adoptedRefs.join(",")})`]];
transit.getRange("B7").formulas = [[`=F${totalRow}`]];
transit.getRange("B8").formulas = [[`=G${totalRow}`]];
transit.getRange("B9").formulas = [["=B7-B8"]];
transit.getRange("B10").formulas = [["=B8*'總覽與設定'!$B$6"]];

overview.getRange("E5").formulas = [["='交通與寄物'!B8*$B$6"]];
overview.getRange("B14").formulas = [["=E5"]];
for (let day = 4; day <= 13; day++) {
  const row = 19 + day - 4;
  const refs = dateRefs.get(day) ?? [];
  overview.getRange(`C${row}`).formulas = [[refs.length ? `=SUM(${refs.map((ref) => `'交通與寄物'!${ref}`).join(",")})` : "=0"]];
}

transit.getRange(`A1:I${totalRow}`).format.font = { name: font, size: 10, color: "#1F2937" };
transit.getRange("A1").format.font = { name: font, size: 16, bold: true, color: "#17365D" };
transit.getRange("A2").format.font = { name: font, size: 10, italic: true, color: "#5B6573" };
transit.getRange("A4:B4").format = { fill: "#17365D", font: { name: font, size: 10, bold: true, color: "#FFFFFF" }, horizontalAlignment: "center", verticalAlignment: "center" };
transit.getRange("D4:I4").format = { fill: "#17365D", font: { name: font, size: 10, bold: true, color: "#FFFFFF" }, horizontalAlignment: "center", verticalAlignment: "center" };
transit.getRange("D5:D9").format = { fill: "#D9EAF7", font: { name: font, size: 10, bold: true, color: "#17365D" }, verticalAlignment: "center" };
transit.getRange("E5:I9").format = { wrapText: true, verticalAlignment: "center", borders: { preset: "inside", style: "thin", color: "#E5E7EB" } };
transit.getRange("E5:I5").format.fill = "#E2F0D9";
transit.getRange("E6:I6").format.fill = "#FFF2CC";
transit.getRange("E7:I7").format.fill = "#D9EAF7";
transit.getRange("B5").format.fill = "#FFF2CC";
transit.getRange("B7:B10").format.numberFormat = "#,##0";
transit.getRange("A7:B10").format.font = { name: font, size: 10, bold: true, color: "#17365D" };
for (const sectionRow of [bookingSectionRow, passSectionRow, otherSectionRow, baggageSectionRow]) transit.getRange(`A${sectionRow}:I${sectionRow}`).format = { fill: "#B4C7DC", font: { name: font, size: 11, bold: true, color: "#17365D" }, borders: { preset: "outside", style: "thin", color: "#9FBAD0" } };
transit.getRange(`A${passBookingSectionRow}:I${passBookingSectionRow}`).format = { fill: "#D9EAF7", font: { name: font, size: 10, bold: true, color: "#17365D" }, borders: { bottom: { style: "thin", color: "#B4C7DC" } } };
for (const headerRow of [bookingHeaderRow, passHeaderRow, otherHeaderRow, baggageHeaderRow]) transit.getRange(`A${headerRow}:I${headerRow}`).format = { fill: "#17365D", font: { name: font, size: 10, bold: true, color: "#FFFFFF" }, horizontalAlignment: "center", verticalAlignment: "center", wrapText: true, borders: { preset: "all", style: "thin", color: "#FFFFFF" } };
transit.getRange(`A${bookingDataStartRow}:I${bookingDataEndRow}`).format = { wrapText: true, verticalAlignment: "center", borders: { preset: "inside", style: "thin", color: "#E5E7EB" } };
transit.getRange(`F${bookingDataStartRow}:F${bookingDataEndRow}`).format.numberFormat = "0";
for (let row = bookingDataStartRow; row <= bookingDataEndRow; row++) {
  const status = String(transit.getRange(`H${row}`).values[0][0] ?? "");
  if (status.includes("線上預約")) transit.getRange(`H${row}`).format.fill = "#FFF2CC";
  else if (status.includes("車站辦理")) transit.getRange(`H${row}`).format.fill = "#D9EAF7";
  else if (status.includes("另購")) transit.getRange(`H${row}`).format.fill = "#FCE8D5";
  else transit.getRange(`H${row}`).format.fill = "#F3F4F6";
}
for (const rowRef of passDataRows) {
  transit.getRange(`B${rowRef}:E${rowRef}`).format.fill = "#FFF2CC";
  transit.getRange(`A${rowRef}`).format = { wrapText: true, verticalAlignment: "center" };
  transit.getRange(`F${rowRef}`).format.fill = "#F3F4F6";
  transit.getRange(`G${rowRef}`).format.fill = "#E2F0D9";
  transit.getRange(`A${rowRef}:I${rowRef}`).format.borders = { preset: "inside", style: "thin", color: "#E5E7EB" };
}
for (const rowRef of [...otherDataRows, ...baggageDataRows]) {
  transit.getRange(`B${rowRef}:E${rowRef}`).format.fill = "#FFF2CC";
  transit.getRange(`F${rowRef}`).format.fill = "#F3F4F6";
  transit.getRange(`G${rowRef}`).format.fill = "#E2F0D9";
  transit.getRange(`A${rowRef}:I${rowRef}`).format.borders = { preset: "inside", style: "thin", color: "#E5E7EB" };
}
transit.getRange(`A${totalRow}:I${totalRow}`).format = { fill: "#D9EAF7", font: { name: font, size: 10, bold: true, color: "#17365D" }, borders: { preset: "outside", style: "thin", color: "#B4C7DC" } };
transit.getRange(`B14:G${totalRow}`).format.numberFormat = "#,##0";
transit.getRange("A:A").format.columnWidth = 42;
transit.getRange("B:B").format.columnWidth = 20;
transit.getRange("C:C").format.columnWidth = 18;
transit.getRange("D:D").format.columnWidth = 18;
transit.getRange("E:E").format.columnWidth = 23;
transit.getRange("F:F").format.columnWidth = 13;
transit.getRange("G:G").format.columnWidth = 34;
transit.getRange("H:H").format.columnWidth = 32;
transit.getRange("I:I").format.columnWidth = 22;
transit.getRange("5:10").format.rowHeight = 24;
transit.getRange(`12:${totalRow}`).format.rowHeight = 24;
transit.getRange(`${bookingDataStartRow}:${bookingDataEndRow}`).format.rowHeight = 42;
for (const rowRef of passDataRows) transit.getRange(`${rowRef}:${rowRef}`).format.rowHeight = 36;
transit.freezePanes.unfreeze();

// 住宿：加入實際房價及差額，僅黃色欄位可人工修改。
for (const table of [...hotels.tables.items]) table.delete();
const hotelsUsed = hotels.getUsedRange();
if (hotelsUsed) hotelsUsed.clear({ applyTo: "all" });
hotels.freezePanes.unfreeze();
hotels.showGridLines = false;
hotels.mergeCells("A1:L1");
hotels.getRange("A1").values = [["住宿預算｜四人房"]];
hotels.mergeCells("A2:L2");
hotels.getRange("A2").values = [["黃色為可修改輸入；已付住宿的實際總價連結至「支出」。"]];
hotels.getRange("A4:L4").values = [["入住","退房","城市","建議位置","晚數","預算／晚","預算小計","實際總價（TWD）","差額","飯店／連結","訂房狀態","備註"]];
hotels.getRange("A5:L9").values = [
  [d(4),d(5),"別府","別府站附近",null,4000,null,null,null,"別府龜之井飯店","已付","標準四人房｜JPY 19,931｜沐浴稅 HKD 49.56 到店付款"],
  [d(5),d(7),"熊本","熊本市中心",null,4000,null,null,null,"CANDEO HOTELS 熊本新市街","已付","豪華和洋式客房（邊間）｜JPY 48,447"],
  [d(7),d(9),"長崎","大浦天主堂附近",null,4000,null,null,null,"FAV LUX NAGASAKI","已付","豪華單室套房｜HKD 2,057.84"],
  [d(9),d(12),"福岡","博多站附近",null,4000,null,null,null,"Residence Hotel Hakata 20","已付","高級房（兩床）｜HKD 4,140.49"],
  [d(12),d(13),"小倉","小倉站新幹線口附近",null,4000,null,null,null,"小倉麗嘉皇家飯店","已付","豪華房（含4人早餐）｜HKD 1,388.18"],
];
for (let row = 5; row <= 9; row++) {
  hotels.getRange(`E${row}`).formulas = [[`=B${row}-A${row}`]];
  hotels.getRange(`G${row}`).formulas = [[`=E${row}*F${row}`]];
  hotels.getRange(`I${row}`).formulas = [[`=IF(H${row}="","",H${row}-G${row})`]];
}
hotels.getRange("H5:H7").formulas = [["='支出'!E16"], ["='支出'!E17"], ["='支出'!E18"]];
hotels.getRange("H8").formulas = [["='支出'!E19"]];
hotels.getRange("H9").formulas = [["='支出'!E20"]];
hotels.getRange("D10:I10").values = [["合計",null,null,null,null,null]];
hotels.getRange("E10").formulas = [["=SUM(E5:E9)"]];
hotels.getRange("G10").formulas = [["=SUM(G5:G9)"]];
hotels.getRange("H10").formulas = [["=IF(COUNT(H5:H9)=0,\"\",SUM(H5:H9))"]];
hotels.getRange("I10").formulas = [["=IF(H10=\"\",\"\",SUM(I5:I9))"]];
hotels.getRange("A1:L10").format.font = { name: font, size: 10, color: "#1F2937" };
hotels.getRange("A1").format.font = { name: font, size: 16, bold: true, color: "#17365D" };
hotels.getRange("A2").format.font = { name: font, size: 10, italic: true, color: "#5B6573" };
hotels.getRange("A4:L4").format = { fill: "#17365D", font: { name: font, size: 10, bold: true, color: "#FFFFFF" }, horizontalAlignment: "center", verticalAlignment: "center", wrapText: true, borders: { preset: "all", style: "thin", color: "#FFFFFF" } };
hotels.getRange("A5:L9").format.borders = { preset: "inside", style: "thin", color: "#E5E7EB" };
for (const address of ["F5:F9", "J5:K9"]) hotels.getRange(address).format.fill = "#FFF2CC";
hotels.getRange("H5:H7").format.fill = "#F3F4F6";
hotels.getRange("H8").format.fill = "#F3F4F6";
hotels.getRange("H9").format.fill = "#F3F4F6";
hotels.getRange("E5:E10").format.fill = "#F3F4F6";
hotels.getRange("G5:G10").format.fill = "#F3F4F6";
hotels.getRange("I5:I10").format.fill = "#F3F4F6";
hotels.getRange("D10:I10").format.font = { name: font, size: 10, bold: true, color: "#17365D" };
hotels.getRange("A5:B9").format.numberFormat = "m/d";
hotels.getRange("E5:E10").format.numberFormat = "0";
hotels.getRange("F5:I10").format.numberFormat = "#,##0";
hotels.getRange("A:B").format.columnWidth = 11;
hotels.getRange("C:C").format.columnWidth = 12;
hotels.getRange("D:D").format.columnWidth = 24;
hotels.getRange("E:E").format.columnWidth = 8;
hotels.getRange("F:I").format.columnWidth = 14;
hotels.getRange("J:J").format.columnWidth = 28;
hotels.getRange("K:K").format.columnWidth = 18;
hotels.getRange("L:L").format.columnWidth = 34;
hotels.getRange("4:4").format.rowHeight = 30;
hotels.getRange("5:9").format.rowHeight = 34;
hotels.freezePanes.freezeRows(4);

workbook.recalculate();
const formulaErrorPattern = /#REF!|#DIV\/0!|#VALUE!|#NAME\?|#N\/A|#NUM!|#NULL!|#SPILL!|#CALC!/;
const assertNoFormulaErrors = (book) => {
  for (const worksheet of book.worksheets.items) {
    const usedRange = worksheet.getUsedRange();
    if (!usedRange) continue;
    for (const row of usedRange.values) {
      for (const value of row) {
        if (formulaErrorPattern.test(String(value ?? ""))) throw new Error(`${worksheet.name} 發現公式錯誤：${value}`);
      }
    }
  }
};
assertNoFormulaErrors(workbook);
const checks = {
  totalBudgetTwd: overview.getRange("E14").values[0][0],
  prepaidJpy: prepaid.getRange("B49").values[0][0],
  prepaidHkd: prepaid.getRange("B50").values[0][0],
  prepaidTwd: prepaid.getRange("B52").values[0][0],
  packageTwd: prepaid.getRange("E25").values[0][0] + prepaid.getRange("E33").values[0][0],
  unpaidCount: prepaid.getRange("E49").values[0][0],
  singleTicketsJpy: transit.getRange("B7").values[0][0],
  adoptedTransportJpy: transit.getRange("B8").values[0][0],
  hotelNights: hotels.getRange("E10").values[0][0],
  hotelActualTwd: hotels.getRange("H10").values[0][0],
  bookedHotelVarianceTwd: hotels.getRange("I10").values[0][0],
};
if (Math.round(checks.totalBudgetTwd) !== 161341) throw new Error("總預算驗證失敗");
if (Math.round(checks.prepaidJpy * 100) !== 6837800) throw new Error("JPY已付合計驗證失敗");
if (Math.round(checks.prepaidHkd * 100) !== 2044207) throw new Error("HKD已付合計驗證失敗");
if (Math.round(checks.prepaidTwd * 100) !== 9612766) throw new Error("已付換算TWD驗證失敗");
if (Math.round(checks.packageTwd * 100) !== 1782624) throw new Error("豪斯登堡與JR Pass換算驗證失敗");
if (checks.unpaidCount !== 1) throw new Error("未付款項數驗證失敗");
if (checks.singleTicketsJpy !== 194550) throw new Error("單買交通費驗證失敗");
if (checks.adoptedTransportJpy !== 87550) throw new Error("採用交通費驗證失敗");
if (checks.hotelNights !== 9) throw new Error("住宿晚數驗證失敗");
if (Math.round(checks.hotelActualTwd * 100) !== 4470542) throw new Error("住宿實付合計驗證失敗");
if (Math.round(checks.bookedHotelVarianceTwd * 100) !== 870542) throw new Error("已訂住宿差額驗證失敗");
if (workbook.worksheets.items.length !== 5) throw new Error("工作表數量驗證失敗");
for (const [address, expected] of [["B7", "1/3 23:38 台北車站"], ["B7", "Sonic 11號自由席"], ["B7", "09:21→11:33"], ["B7", "別府住宿、寄放行李"], ["B14", "08:20西鐵機場巴士"], ["E7", "步行｜約12分"], ["E11", "新地中華街轉乘"], ["F7", "新地中華街轉乘"], ["G11", "大浦天主堂"], ["J11", "渡邊通"], ["K7", "空中走廊步行"], ["K11", "18:25前抵達福岡機場"], ["K11", "21:20前抵達北九州機場"], ["K11", "1/14 01:30台北抵達"]]) {
  if (!String(sheet.getRange(address).values[0][0] ?? "").includes(expected)) throw new Error(`詳細行程位置驗證失敗：${address}`);
}
if (sheet.getRange("A6:A11").values.flat().join("｜") !== "早餐｜上午｜午餐｜下午｜晚餐｜晚上") throw new Error("每日順序驗證失敗");
if (!String(sheet.getRange("K6").values[0][0] ?? "").includes("供應時間 06:30–10:00")) throw new Error("最後一天早餐驗證失敗");
for (const range of ["B6:J6", "B8:K8", "B10:K10"]) {
  if (sheet.getRange(range).values.flat().some((value) => value !== null && value !== "")) throw new Error("未安排餐飲應保持空白");
}
transit.getRange("B5").values = [["單買"]];
workbook.recalculate();
if (transit.getRange("B8").values[0][0] !== 194550) throw new Error("交通方案切換驗證失敗");
transit.getRange("B5").values = [["五日券"]];
workbook.recalculate();
assertNoFormulaErrors(workbook);
console.log(JSON.stringify(checks));

await fs.mkdir(outputDir, { recursive: true });
await fs.mkdir(tempDir, { recursive: true });
const preview = await workbook.render({ sheetName: "詳細行程", range: "A1:K14", scale: 1.2, format: "png" });
await fs.writeFile(previewPath, new Uint8Array(await preview.arrayBuffer()));
const output = await SpreadsheetFile.exportXlsx(workbook);
await output.save(outputPath);

const escapeXml = (value) => value
  .replaceAll("&", "&amp;")
  .replaceAll("<", "&lt;")
  .replaceAll(">", "&gt;");
const richText = (value) => value
  .split(/(↓【[^】\n]*】)/)
  .filter((part) => part.length > 0)
  .map((part) => {
    const isTransit = /^↓【[^】\n]*】$/.test(part);
    const props = isTransit
      ? '<x:rPr><x:rFont val="Arial"/><x:i/><x:sz val="10"/><x:color rgb="FF9CA3AF"/></x:rPr>'
      : '<x:rPr><x:rFont val="Arial"/><x:sz val="10"/><x:color rgb="FF1F2937"/></x:rPr>';
    return `<x:r>${props}<x:t xml:space="preserve">${escapeXml(part)}</x:t></x:r>`;
  }).join("");

const zip = await JSZip.loadAsync(await fs.readFile(outputPath));
const workbookXml = await zip.file("xl/workbook.xml").async("string");
const relsXml = await zip.file("xl/_rels/workbook.xml.rels").async("string");
const sheetMatch = workbookXml.match(/<(?:\w+:)?sheet\b[^>]*name="詳細行程"[^>]*r:id="([^"]+)"[^>]*\/>/);
if (!sheetMatch) throw new Error("找不到詳細行程工作表");
const relTag = [...relsXml.matchAll(/<Relationship\b[^>]*\/>/g)].map((match) => match[0]).find((tag) => tag.includes(`Id="${sheetMatch[1]}"`));
if (!relTag) throw new Error("找不到詳細行程工作表關聯");
const target = relTag.match(/Target="([^"]+)"/)?.[1];
if (!target) throw new Error("找不到詳細行程工作表路徑");
const sheetPath = target.startsWith("/") ? target.slice(1) : `xl/${target}`;
let sheetXml = await zip.file(sheetPath).async("string");
let richCellCount = 0;

for (let row = 5; row <= 14; row++) {
  for (let col = 1; col <= 10; col++) {
    const value = rows[row - 4]?.[col];
    if (typeof value !== "string" || !value.includes("↓【")) continue;
    const addr = `${String.fromCharCode(65 + col)}${row}`;
    const cellPattern = new RegExp(`<x:c\\b[^>]*\\br="${addr}"[^>]*>[\\s\\S]*?<\\/x:c>`);
    const cellMatch = sheetXml.match(cellPattern);
    if (!cellMatch) throw new Error(`找不到儲存格 ${addr}`);
    const styleId = cellMatch[0].match(/\bs="([^"]+)"/)?.[1];
    const styleAttr = styleId ? ` s="${styleId}"` : "";
    const updatedCell = `<x:c r="${addr}"${styleAttr} t="inlineStr"><x:is>${richText(value)}</x:is></x:c>`;
    sheetXml = sheetXml.replace(cellMatch[0], updatedCell);
    richCellCount++;
  }
}

zip.file(sheetPath, sheetXml);
await fs.writeFile(outputPath, await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }));

const verified = await SpreadsheetFile.importXlsx(await FileBlob.load(outputPath));
assertNoFormulaErrors(verified);
const verifiedPreview = await verified.render({ sheetName: "詳細行程", range: "A1:K14", scale: 1.2, format: "png" });
await fs.writeFile(previewPath, new Uint8Array(await verifiedPreview.arrayBuffer()));
for (const [name, range] of [["總覽與設定", "A1:F32"], ["支出", "A1:G52"], ["交通與寄物", `A1:I${totalRow}`], ["住宿預算", "A1:L10"]]) {
  const rendered = await verified.render({ sheetName: name, range, scale: 1, format: "png" });
  await fs.writeFile(path.join(tempDir, `${name}.png`), new Uint8Array(await rendered.arrayBuffer()));
}
await fs.rm(tempDir, { recursive: true, force: true });
await fs.rm(`${outputPath}.inspect.ndjson`, { force: true });
console.log(JSON.stringify({ outputPath, richCellCount }));
