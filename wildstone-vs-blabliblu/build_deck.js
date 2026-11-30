const pptxgen = require("pptxgenjs");
const fs = require("fs");
const path = require("path");

const IMG = path.join(__dirname, "img");
const SIZES = JSON.parse(fs.readFileSync(path.join(IMG, "sizes.json")));
const LINKS = JSON.parse(fs.readFileSync(path.join(IMG, "links.json")));
const L = (k) => LINKS[k].link;

const C = { dark: "151B1E", bg: "FAFAFA", ink: "1C1F21", muted: "62686B", ws: "0E8C8A", bbb: "C8102E", card: "EEF1F2", line: "DDE2E4", white: "FFFFFF", wsTint: "E2F2F1", bbbTint: "F8E3E6", soft: "9AA3A6" };
const HEAD = "Cambria", BODY = "Calibri";

const pres = new pptxgen();
pres.layout = "LAYOUT_16x9";
pres.title = "Wild Stone vs BlaBliBlu: Competitive Analysis";

function base(dark) { const s = pres.addSlide(); s.background = { color: dark ? C.dark : C.bg }; return s; }
function title(s, t) { s.addText(t, { x: 0.5, y: 0.3, w: 9, h: 0.95, fontFace: HEAD, fontSize: 24, bold: true, color: C.ink, valign: "top", margin: 0, isTextBox: true }); }
function source(s, t) { s.addText(t, { x: 0.5, y: 5.2, w: 9, h: 0.3, fontFace: BODY, fontSize: 9, color: C.muted, margin: 0, isTextBox: true }); }
function img(s, key, x, y, w, h, link) {
  const [iw, ih] = SIZES[key]; const r = Math.min(w / iw, h / ih); const pw = iw * r, ph = ih * r;
  const o = { path: path.join(IMG, key + ".jpg"), x: x + (w - pw) / 2, y: y + (h - ph) / 2, w: pw, h: ph };
  if (link) o.hyperlink = { url: link, tooltip: "Open source" };
  s.addImage(o);
}
function caption(s, x, y, w, head, sub, link, lt, color) {
  const runs = [{ text: head, options: { bold: true, color: color || C.ink, fontSize: 11.5, breakLine: true } }];
  if (sub) runs.push({ text: sub, options: { color: C.muted, fontSize: 10.5, breakLine: !!link } });
  if (link) runs.push({ text: lt || "View", options: { color: C.ws, underline: true, fontSize: 10.5, hyperlink: { url: link } } });
  s.addText(runs, { x, y, w, h: 0.75, fontFace: BODY, valign: "top", margin: 0, isTextBox: true });
}
function bullets(s, items, x, y, w, h, size) {
  const runs = [];
  items.forEach(([b, t], i) => { runs.push({ text: b, options: { bold: true, bullet: true } }); runs.push({ text: t, options: { breakLine: i < items.length - 1 } }); });
  s.addText(runs, { x, y, w, h, fontFace: BODY, fontSize: size || 13, color: C.ink, valign: "top", paraSpaceAfter: 7, margin: 0, isTextBox: true });
}
function divider(num, name, sub) {
  const s = base(true);
  s.addText(num, { x: 0.6, y: 1.5, w: 2, h: 0.8, fontFace: HEAD, fontSize: 40, bold: true, color: "7FD1CF", margin: 0, isTextBox: true });
  s.addText(name, { x: 0.6, y: 2.3, w: 8.8, h: 0.9, fontFace: HEAD, fontSize: 32, bold: true, color: C.white, margin: 0, isTextBox: true });
  if (sub) s.addText(sub, { x: 0.6, y: 3.2, w: 8.8, h: 0.8, fontFace: BODY, fontSize: 15, color: "C5CDD0", margin: 0, isTextBox: true, valign: "top" });
}
function table(s, header, rows, o) {
  const al = o.align || [];
  const hdr = header.map((t, i) => ({ text: t, options: { bold: true, align: al[i] || "left", color: o.hdrColors ? o.hdrColors[i] || C.ink : C.ink } }));
  const body = rows.map((r) => r.map((t, i) => ({ text: t, options: { bold: i === 0, align: al[i] || "left", valign: "top" } })));
  s.addTable([hdr, ...body], { x: o.x || 0.5, y: o.y || 1.3, w: o.w || 9, colW: o.colW, fontFace: BODY, fontSize: o.size || 11, color: C.ink, rowH: [0.32].concat(rows.map(() => o.rowH || 0.3)), valign: "top", border: { type: "solid", pt: 0.75, color: C.line }, margin: 0.05 });
}
function pair(s, labels, ws, bbb, o) {
  s.addChart(pres.charts.BAR, [{ name: "Wild Stone", labels, values: ws }, { name: "BlaBliBlu", labels, values: bbb }], {
    x: o.x, y: o.y, w: o.w, h: o.h, barDir: "bar", barGrouping: "clustered", chartColors: [C.ws, C.bbb],
    catAxisLabelColor: C.ink, catAxisLabelFontSize: 11, catAxisLabelFontFace: BODY, catAxisOrientation: "maxMin",
    valAxisHidden: true, valGridLine: { style: "none" }, catGridLine: { style: "none" },
    showValue: true, dataLabelPosition: "outEnd", dataLabelColor: C.ink, dataLabelFontSize: 10, dataLabelFontFace: BODY, dataLabelFormatCode: o.fmt || "#,##0",
    showLegend: true, legendPos: "t", legendFontSize: 11, legendFontFace: BODY, legendColor: C.ink, barGapWidthPct: 40,
  });
}
function vsHeader(s, y) {
  s.addText("Wild Stone", { x: 0.5, y, w: 4.4, h: 0.35, fontFace: HEAD, fontSize: 15, bold: true, color: C.ws, margin: 0, isTextBox: true });
  s.addText("BlaBliBlu", { x: 5.1, y, w: 4.4, h: 0.35, fontFace: HEAD, fontSize: 15, bold: true, color: C.bbb, margin: 0, isTextBox: true });
}

// ---------- 1 Title ----------
{
  const s = base(true);
  s.addText("Wild Stone vs BlaBliBlu", { x: 0.6, y: 1.25, w: 8.8, h: 0.9, fontFace: HEAD, fontSize: 40, bold: true, color: C.white, margin: 0, isTextBox: true });
  s.addText("Competitive analysis: positioning, content, consumer sentiment and paid media", { x: 0.6, y: 2.15, w: 8.8, h: 0.5, fontFace: BODY, fontSize: 18, color: "7FD1CF", margin: 0, isTextBox: true });
  s.addText("30 August to 30 November 2026 · India", { x: 0.6, y: 2.75, w: 8.8, h: 0.4, fontFace: BODY, fontSize: 14, color: "C5CDD0", margin: 0, isTextBox: true });
  s.addText("Prepared for Wild Stone · December 2026", { x: 0.6, y: 4.6, w: 8.8, h: 0.4, fontFace: BODY, fontSize: 13, color: "C5CDD0", margin: 0, isTextBox: true });
}

// ---------- 2 Objective ----------
{
  const s = base(false);
  title(s, "Objective");
  s.addText("Understand how BlaBliBlu is competing for Wild Stone's customers in the ₹200–₹1,000 fragrance segment, and decide where Wild Stone should respond.", { x: 0.5, y: 1.25, w: 9, h: 0.75, fontFace: BODY, fontSize: 16, color: C.ink, margin: 0, isTextBox: true });
  const qs = [["Positioning", "Where does each brand sit on price and message?"], ["Content and sentiment", "What do they post, and what do people really say about them?"], ["Paid media", "How do they split spend across awareness, consideration and conversion?"], ["Threats and edges", "Where is BlaBliBlu taking ground, and where is Wild Stone stronger?"]];
  qs.forEach(([h, t], i) => {
    const x = 0.5 + (i % 2) * 4.6, y = 2.25 + Math.floor(i / 2) * 1.35;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w: 4.4, h: 1.15, fill: { color: C.card }, line: { color: C.card }, rectRadius: 0.08 });
    s.addText([{ text: h, options: { bold: true, fontSize: 15, color: C.ws, fontFace: HEAD, breakLine: true } }, { text: t, options: { fontSize: 13, color: C.ink } }], { x: x + 0.18, y: y + 0.1, w: 4.05, h: 0.95, fontFace: BODY, valign: "middle", margin: 0, isTextBox: true });
  });
}

// ---------- 3 What we analysed ----------
{
  const s = base(false);
  title(s, "We read every ad, post and review the two brands generated in three months");
  const stats = [["188", "Meta ads"], ["263", "Google ad creatives"], ["106", "Instagram posts"], ["20", "YouTube videos"], ["460", "Reddit mentions"], ["1,037", "Amazon and Flipkart reviews"]];
  stats.forEach(([n, l], i) => {
    const x = 0.5 + (i % 3) * 3.05, y = 1.3 + Math.floor(i / 3) * 1.25;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w: 2.85, h: 1.05, fill: { color: C.card }, line: { color: C.card }, rectRadius: 0.08 });
    s.addText([{ text: n, options: { fontSize: 28, bold: true, color: C.ws, fontFace: HEAD, breakLine: true } }, { text: l, options: { fontSize: 12, color: C.muted } }], { x: x + 0.15, y: y + 0.08, w: 2.6, h: 0.9, fontFace: BODY, valign: "middle", margin: 0, isTextBox: true });
  });
  s.addText("Sources: Meta Ad Library, Google Ads Transparency Center, Instagram Graph API, YouTube, Google Trends, Reddit (r/DesiFragranceAddicts, r/PerfumeIndia and others), Amazon.in and Flipkart reviews, brand websites for prices, press.", { x: 0.5, y: 3.95, w: 9, h: 0.7, fontFace: BODY, fontSize: 12, color: C.ink, margin: 0, isTextBox: true });
  source(s, "Quick-commerce apps (Blinkit, Zepto, Instamart) show star ratings but almost no written reviews, so review analysis uses Amazon and Flipkart.");
}

// ---------- 4 Snapshot ----------
{
  const s = base(false);
  title(s, "At a glance: Wild Stone wins on reach and trust; BlaBliBlu out-advertises and out-engages it");
  table(s, ["Measure (30 Aug–30 Nov 2026)", "Wild Stone", "BlaBliBlu", "Edge"], [
    ["Google search interest (index)", "49", "6", "Wild Stone, 8x"],
    ["Instagram followers", "229K", "165K", "Wild Stone"],
    ["Instagram posts / median engagement", "42 / 0.07%", "64 / 0.12%", "BlaBliBlu"],
    ["Biggest single post", "36.6K likes (Piyush reel)", "1.3K likes (quiz)", "Wild Stone"],
    ["Meta ads running", "51", "137", "BlaBliBlu, 2.7x"],
    ["Google ad creatives / median days live", "42 / 125 days", "221 / 12 days", "BlaBliBlu"],
    ["YouTube views (mostly paid)", "4.2M", "8.3M", "BlaBliBlu"],
    ["Reddit mentions that are negative", "8%", "16%", "Wild Stone"],
    ["Hero 100 ml perfume price", "Edge ₹799", "Love Drunk ₹735", "Even"],
  ], { y: 1.25, colW: [3.3, 2.0, 2.0, 1.7], size: 11.5, rowH: 0.36, hdrColors: [C.ink, C.ws, C.bbb, C.ink] });
  source(s, "Engagement = (likes + comments) ÷ followers per post. Reddit sentiment coded from keywords in 460 mentions. Prices from brand websites, 30 Nov 2026.");
}

// ===== 2 Positioning map =====
divider("1", "Positioning map", "Price against how much each brand leans on offers");
{
  const s = base(false);
  title(s, "Wild Stone and BlaBliBlu sit in the same corner: ₹8–10 per ml, almost all offer-led ads");
  // plot area
  const X0 = 0.6, Y0 = 1.65, PW = 5.9, PH = 3.2;
  s.addShape(pres.shapes.RECTANGLE, { x: X0, y: Y0, w: PW, h: PH, fill: { color: "FFFFFF" }, line: { color: C.line, width: 1 } });
  s.addShape(pres.shapes.LINE, { x: X0 + PW / 2, y: Y0, w: 0, h: PH, line: { color: C.line, width: 0.75, dashType: "dash" } });
  s.addShape(pres.shapes.LINE, { x: X0, y: Y0 + PH / 2, w: PW, h: 0, line: { color: C.line, width: 0.75, dashType: "dash" } });
  const px = (v) => X0 + (Math.log(v) - Math.log(5)) / (Math.log(40) - Math.log(5)) * PW; // log price 5..40
  const py = (v) => Y0 + PH - (v / 100) * PH; // offer share 0..100
  const pts = [["Wild Stone", 8.3, 97, C.ws, 0.34], ["BlaBliBlu", 9.67, 79, C.bbb, 0.34], ["Denver", 9.81, 63, C.soft, 0.22], ["Beardo", 9.98, 62, C.soft, 0.22], ["Bellavita", 7.99, 37, C.soft, 0.22], ["Ajmal", 29.4, 30, C.soft, 0.22], ["Fraganote", 23.98, 18, C.soft, 0.22]];
  pts.forEach(([n, p, o, col, d]) => {
    s.addShape(pres.shapes.OVAL, { x: px(p) - d / 2, y: py(o) - d / 2, w: d, h: d, fill: { color: col }, line: { color: "FFFFFF", width: 1 } });
    const right = n === "BlaBliBlu" || n === "Beardo" || n === "Wild Stone";
    s.addText(n, { x: right ? px(p) + d / 2 + 0.05 : px(p) - d / 2 - 1.35, y: py(o) - 0.14, w: 1.3, h: 0.28, fontFace: BODY, fontSize: 11, bold: col !== C.soft, color: col === C.soft ? C.muted : col, align: right ? "left" : "right", margin: 0, isTextBox: true });
  });
  s.addText("Median price per ml of perfumes (₹, log scale)  →", { x: X0, y: Y0 + PH + 0.05, w: PW, h: 0.28, fontFace: BODY, fontSize: 10.5, color: C.muted, align: "center", margin: 0, isTextBox: true });
  s.addText("₹5", { x: X0 - 0.15, y: Y0 + PH + 0.05, w: 0.4, h: 0.25, fontFace: BODY, fontSize: 9.5, color: C.muted, margin: 0, isTextBox: true });
  s.addText("₹40", { x: X0 + PW - 0.25, y: Y0 + PH + 0.05, w: 0.4, h: 0.25, fontFace: BODY, fontSize: 9.5, color: C.muted, margin: 0, isTextBox: true });
  s.addText("↑ Share of Meta ads that are offer-led (0–100%)", { x: X0, y: Y0 - 0.3, w: 4, h: 0.26, fontFace: BODY, fontSize: 10, color: C.muted, margin: 0, isTextBox: true });
  s.addText("Mass, deal-driven", { x: X0 + 0.1, y: Y0 + PH / 2 - 0.32, w: 2.5, h: 0.25, fontFace: BODY, fontSize: 10, italic: true, color: C.muted, margin: 0, isTextBox: true });
  s.addText("Premium, story-driven", { x: X0 + PW - 2.6, y: Y0 + PH - 0.33, w: 2.5, h: 0.25, fontFace: BODY, fontSize: 10, italic: true, color: C.muted, align: "right", margin: 0, isTextBox: true });
  bullets(s, [["Same corner, same shopper. ", "Both price hero perfumes at ₹7–10 per ml and sell mainly through offers."], ["Wild Stone's paid voice is almost all discount ", "(97% of ads), while its brand story lives in TV-style films and organic content."], ["Open space: ", "premium-but-accessible storytelling at ₹10–20 per ml, where Wild Stone Privé now sits alone among mass brands."]], 6.85, 1.35, 2.65, 3.7, 12);
  source(s, "Prices: brand websites, 30 Nov 2026. Offer share: Wild Stone and BlaBliBlu ads 30 Aug–30 Nov; others' top 60 ads 15 Jul–15 Oct 2026 (earlier scan).");
}
{
  const s = base(false);
  title(s, "The brands overlap from ₹250 minis to ₹800 bottles, and BlaBliBlu is moving into grooming");
  table(s, ["Price point", "Wild Stone", "BlaBliBlu"], [
    ["Entry (30 ml)", "Edge, Ultra Sensual, Red, Hydra: ₹249", "Love Drunk, Old Money, My Wingman: ₹275"],
    ["Bundle", "3 for ₹999 (Black Friday)", "Any 3 × 30 ml for ₹600–750; 6 × 7 ml trial ₹399"],
    ["Hero 100 ml", "Edge, Ultra Sensual, Hydra Energy: ₹799; CODE EDPs ₹714", "Love Drunk, Old Money, My Wingman: ₹735; By the Beach ₹575"],
    ["Premium", "Privé W°1–W°4 True Parfum: ₹999 / 100 ml", "Oud gift set, perfume + oil combos: ₹725–790"],
    ["Body perfume / deo", "CODE body perfume ₹350 / 150 ml; deos ₹199–220", "None"],
    ["Body wash", "Edge shower gel ₹198 / 200 ml (buy 1 get 1)", "Perfumed body wash ₹349 / 500 ml; 2 for ₹450"],
    ["Car fragrance", "None", "“Car de Parfum” ₹599–650 / 40 ml"],
  ], { y: 1.4, colW: [1.8, 3.6, 3.6], size: 11, rowH: 0.42, hdrColors: [C.ink, C.ws, C.bbb] });
  source(s, "List prices on brand websites, 30 Nov 2026. BlaBliBlu claims “25% perfume oil”; Wild Stone Privé is sold as “True Parfum”.");
}

// ===== 3 Marketing, content, sentiment =====
divider("2", "Content and consumer sentiment", "Instagram, YouTube, Reddit, and Amazon and Flipkart reviews");
{
  const s = base(false);
  title(s, "Content: Wild Stone rides one viral moment; BlaBliBlu posts more often with steady, meme-led engagement");
  vsHeader(s, 1.25);
  bullets(s, [["42 posts, 0.07% median engagement. ", ""], ["“Piyush” aura meme (17–26 Nov): ", "three posts at 12K–37K likes, 80–230x a normal post; bio now reads “Fan Page of Piyush”."], ["Comedy series: ", "Wild Stone × Loose Emotions with Rajat Sood and Vivek Samtani."], ["Regional and festive: ", "#PujoReady (Durga Puja), Diwali gift boxes, Privé launch."], ["Gap: ", "most other posts sit at 60–270 likes."]], 0.5, 1.7, 4.4, 3.4, 11.5);
  bullets(s, [["64 posts, 0.12% median engagement. ", ""], ["Gourmand drop: ", "4 fruity scents, one a day (21–24 Sep)."], ["Diwali “Boring gifts are retiring”: ", "soan papdi and dry fruits “retire”, with actor Brijendra Kala."], ["Interactive: ", "quizzes, giveaways, “Chingari” party cards, GIVA Men collab."], ["Tone: ", "Hinglish memes, Gen Z, unisex and women-friendly."]], 5.1, 1.7, 4.4, 3.4, 11.5);
  source(s, "Instagram Graph API, every post 30 Aug–30 Nov 2026.");
}
{
  const s = base(false);
  title(s, "Wild Stone's “Piyush” posts were the biggest content moment of the quarter for either brand");
  const cards = [["ws_piyush_reel", "Wild Stone: Edge “aura edit” reel", "36.6K likes · 20 Nov"], ["ws_piyush_contest", "Wild Stone: recreate-the-aura contest", "20.8K likes · 26 Nov"], ["bbb_quiz", "BlaBliBlu: “Does your boyfriend know you?”", "1.3K likes · 3 Sep (its top post)"], ["bbb_retire", "BlaBliBlu: “Boring gifts are retiring”", "652 likes, 146 comments · 12 Oct"]];
  cards.forEach(([k, h, t], i) => {
    const x = 0.5 + i * 2.3;
    img(s, k, x, 1.3, 2.05, 2.7, L(k));
    caption(s, x, 4.07, 2.05, h, t, L(k), "View post", i < 2 ? C.ws : C.bbb);
  });
  source(s, "Instagram Graph API. Click an image to open the post.");
}
{
  const s = base(false);
  title(s, "On YouTube, both brands buy views; BlaBliBlu's Diwali films got twice Wild Stone's reach");
  img(s, "yt_ws_oud", 0.5, 1.3, 4.3, 2.4, L("yt_ws_oud"));
  caption(s, 0.5, 3.78, 4.3, "Wild Stone Oud “Log Toh Notice Karenge” film (13 Sep)", "4.2M views, 100 likes: almost all paid. Other 14 videos average ~1K views.", L("yt_ws_oud"), "Watch", C.ws);
  img(s, "yt_bbb_retire", 5.2, 1.3, 4.3, 2.4, L("yt_bbb_retire"));
  caption(s, 5.2, 3.78, 4.3, "BlaBliBlu “Some legends never fade” Diwali film (14 Oct)", "5.9M views, 25 likes: paid. Plus “Mukesh ji” short 1.3M and House Party 1.0M.", L("yt_bbb_retire"), "Watch", C.bbb);
  source(s, "YouTube channel data, uploads 30 Aug–30 Nov 2026, views to date. Paid views inferred from very low like rates.");
}
{
  const s = base(false);
  title(s, "Reddit: Wild Stone is seen as honest value; BlaBliBlu is distrusted as a marketing brand");
  pair(s, ["Positive", "Mixed / neutral", "Negative"], [44, 48, 8], [42, 42, 16], { x: 0.4, y: 1.25, w: 4.2, h: 2.6, fmt: "0\"%\"" });
  s.addText("Share of mentions (Wild Stone 291, BlaBliBlu 169)", { x: 0.5, y: 3.85, w: 4.1, h: 0.3, fontFace: BODY, fontSize: 10.5, color: C.muted, margin: 0, isTextBox: true });
  s.addText([{ text: "“Wild Stone has survived twenty years by knowing exactly what it is. They don't make wild claims.”", options: { italic: true, color: C.ws, breakLine: true } }, { text: "97 upvotes, r/DesiFragranceAddicts", options: { fontSize: 10, color: C.muted, breakLine: true } }, { text: " ", options: { breakLine: true, fontSize: 6 } },
    { text: "“10/10 packaging, 8/10 atomiser, 3/10 perfume quality. You are just paying for their marketing.”", options: { italic: true, color: C.bbb, breakLine: true } }, { text: "12 upvotes, r/DesiFragranceAddicts", options: { fontSize: 10, color: C.muted, breakLine: true } }, { text: " ", options: { breakLine: true, fontSize: 6 } },
    { text: "“Bla Bli Blu running ads on Instagram and using fake Reddit posts.”", options: { italic: true, color: C.bbb, breakLine: true } }, { text: "85 upvotes", options: { fontSize: 10, color: C.muted } }], { x: 4.9, y: 1.3, w: 4.6, h: 3.7, fontFace: BODY, fontSize: 13, valign: "top", margin: 0, isTextBox: true });
  source(s, "Reddit posts and comments mentioning either brand, last 12 months (2,141 items scraped). Sentiment coded from keywords; treat as directional.");
}
{
  const s = base(false);
  title(s, "What Reddit says, brand by brand");
  vsHeader(s, 1.2);
  bullets(s, [["Praised: ", "value and “clones”: Code Steel as an Acqua di Gio alternative, Edge as Invictus, Icon as CDNIM, Boss as Aventus."], ["Criticised: ", "Edge “synthetic” (top post, 367 upvotes); weak longevity on Code Acqua and Ultra Sensual."], ["Fakes: ", "“Got a fake Wild Stone Edge from Amazon” (179 upvotes)."], ["Image: ", "“I had a bad image of this brand”; seen as a deo or college brand by some."], ["Privé: ", "early, curious reviews of W°2 and W°3."]], 0.5, 1.65, 4.4, 3.5, 11.5);
  bullets(s, [["Praised: ", "Love Drunk and Old Money; packaging and gift boxes."], ["Criticised: ", "“synthetic”, “headache”, “smells cheap”; trial pack longevity below the claimed 10–12 hours."], ["Trust: ", "accused of fake Reddit posts, founders “bashing designer perfumes”, bottle copying BTSO."], ["Discounting: ", "“₹250 for 90 ml”, “got them for ₹195” undercuts its premium look."], ["Reach: ", "showing up as gifts for teens."]], 5.1, 1.65, 4.4, 3.5, 11.5);
  source(s, "Reddit, r/DesiFragranceAddicts, r/PerfumeIndia and others. Upvote counts as of 30 Nov 2026.");
}
{
  const s = base(false);
  title(s, "E-commerce reviews: longevity and fake or damaged stock are the top complaints for both");
  table(s, ["Product (latest 100 Amazon reviews)", "Avg stars", "1–2 star", "Top complaint"], [
    ["Wild Stone CODE Terra EDP", "4.2", "16%", "Smell divides; some weak longevity"],
    ["Wild Stone CODE Steel body perfume", "3.7", "25%", "Duplicate, leaking or damaged bottles"],
    ["Wild Stone CODE Titanium body perfume", "3.3", "37%", "Damaged, “used” stock; smell"],
    ["Wild Stone CODE Acqua EDP", "2.9", "43%", "Longevity: “hardly lasts 15 minutes”"],
    ["BlaBliBlu Love Drunk", "3.9", "21%", "Too strong, headache; empty bottles"],
    ["BlaBliBlu men's gift set (3 × 30 ml)", "3.7", "27%", "Opened or used-looking bottles; smells of alcohol"],
    ["BlaBliBlu By the Beach", "3.2", "41%", "Synthetic smell; fades in 3–5 hours"],
    ["BlaBliBlu 6 × 7 ml trial pack", "3.1", "40%", "“Smells like any cheap perfume”"],
  ], { y: 1.3, colW: [3.4, 1.0, 1.0, 3.6], size: 11, rowH: 0.34, align: ["left", "right", "right", "left"] });
  source(s, "Amazon.in, latest 100 reviews per product (769 total). Lifetime ratings are higher: CODE Titanium 4.2 (17.8K), Love Drunk 4.2 (2.0K). Flipkart: CODE Acqua 4.2 (10.9K ratings), BlaBliBlu Peaches 4.6 (107).");
}

// ===== 4 Paid media =====
divider("3", "Paid media strategy", "Awareness (TOFU), consideration (MOFU) and conversion (BOFU)");
{
  const s = base(false);
  title(s, "BlaBliBlu runs 2.7x the Meta ads and 5x the Google creatives, and refreshes them constantly");
  pair(s, ["Meta ads running", "Google ad creatives", "New Meta ads in November"], [51, 42, 18], [137, 221, 50], { x: 0.4, y: 1.25, w: 5.6, h: 3.4 });
  bullets(s, [["BlaBliBlu tests fast: ", "median Google creative lives 12 days; 142 new in September alone."], ["Wild Stone runs long: ", "median Google creative is 125 days old; many Meta ads date from April."], ["Spend is not public ", "for either brand; volume and freshness are the best available proxy."]], 6.3, 1.4, 3.2, 3.5, 12.5);
  source(s, "Meta Ad Library and Google Ads Transparency Center, India, 30 Aug–30 Nov 2026. Wild Stone Google ads are bought as McNroe Consumer Products.");
}
{
  const s = base(false);
  title(s, "Both brands spend almost all paid media at the bottom of the funnel");
  s.addChart(pres.charts.BAR, [{ name: "TOFU (awareness)", labels: ["Wild Stone", "BlaBliBlu"], values: [3, 11] }, { name: "MOFU (consideration)", labels: ["Wild Stone", "BlaBliBlu"], values: [0, 10] }, { name: "BOFU (conversion)", labels: ["Wild Stone", "BlaBliBlu"], values: [97, 79] }], {
    x: 0.4, y: 1.2, w: 9.0, h: 1.85, barDir: "bar", barGrouping: "percentStacked", chartColors: ["7FD1CF", "9AA3A6", "1C1F21"],
    catAxisLabelColor: C.ink, catAxisLabelFontSize: 12, catAxisLabelFontFace: BODY, catAxisOrientation: "maxMin", valAxisHidden: true, valGridLine: { style: "none" },
    showValue: true, dataLabelPosition: "ctr", dataLabelColor: "FFFFFF", dataLabelFontSize: 11, dataLabelFormatCode: "0\"%\";;", showLegend: true, legendPos: "b", legendFontSize: 11, legendFontFace: BODY, barGapWidthPct: 35,
  });
  table(s, ["Stage", "Wild Stone", "BlaBliBlu"], [
    ["TOFU", "Little paid; awareness comes from TV-style films (Oud, 4.2M views), Bigg Boss tie-in, organic Piyush meme", "Creator UGC (“I've been gatekeeping this brand”), Rakhi and Christmas gifting stories"],
    ["MOFU", "None found on Meta", "Scent notes (“cinnamon, dates, praline”), “25% oil”, find-your-scent, trial pack"],
    ["BOFU", "Black Friday: Privé 23% off, Edge buy 1 get 1, 3 for ₹999, up to 50% off; Blinkit and Zepto catalogue ads", "Any 3 for ₹600–750 (52 of 137 ads), ₹735 hero bottles, body wash 2 for ₹450, cart reminders"],
  ], { x: 0.5, y: 3.1, w: 9, colW: [0.9, 4.05, 4.05], size: 10, rowH: 0.5, hdrColors: [C.ink, C.ws, C.bbb] });
  source(s, "Each ad classified by its message and call to action. Wild Stone: 35 ads read; BlaBliBlu: 137.");
}
{
  const s = base(false);
  title(s, "BlaBliBlu's funnel: creators at the top, scent stories in the middle, bundles at the bottom");
  [["ad_bbb_trial", "TOFU", "Creator video ads from customers' handles", "ad_bbb_trial"], ["ad_bbb_watermelon", "MOFU", "Watermelon Buddy: notes and personality", "ad_bbb_watermelon"], ["ad_bbb_650", "BOFU", "Any 3 for ₹650: its most-used ad", "ad_bbb_650"], ["ad_bbb_car", "BOFU", "New category: Car de Parfum ₹599", "ad_bbb_car"]].forEach(([k, st, t], i) => {
    const x = 0.5 + i * 2.3;
    img(s, k, x, 1.3, 2.05, 2.6, L(k));
    caption(s, x, 3.97, 2.05, st, t, L(k), "View ad", C.bbb);
  });
  source(s, "Meta Ad Library, India. Click an image to open the ad.");
}
{
  const s = base(false);
  title(s, "Wild Stone's funnel: brand films and quick commerce, with deep discounts at Black Friday");
  [["ad_ws_biggboss", "TOFU / BOFU", "Bigg Boss tie-in for Privé, up to 30% off", "ad_ws_biggboss"], ["ad_ws_prive_bf", "BOFU", "Privé Black Friday, 23% off", "ad_ws_prive_bf"], ["ad_ws_edge_bogo", "BOFU", "Edge buy 1 get 1 free", "ad_ws_edge_bogo"], ["ad_ws_blinkit", "BOFU", "Blinkit catalogue ads, “in 10 minutes”", "ad_ws_blinkit"]].forEach(([k, st, t], i) => {
    const x = 0.5 + i * 2.3;
    img(s, k, x, 1.3, 2.05, 2.6, L(k));
    caption(s, x, 3.97, 2.05, st, t, L(k), "View ad", C.ws);
  });
  source(s, "Meta Ad Library, India. Click an image to open the ad.");
}

// ===== 5 Competitive analysis =====
divider("4", "Competitive analysis", "Where BlaBliBlu threatens Wild Stone, and where Wild Stone holds an edge");
{
  const s = base(false);
  title(s, "Where BlaBliBlu threatens Wild Stone");
  const items = [
    ["Same shelf, cheaper entry", "Hero 100 ml at ₹735 vs Edge ₹799; any 3 × 30 ml for ₹600–750 vs Wild Stone's 3 for ₹999."],
    ["“Parfum” framing", "“25% perfume oil” on every ad makes Wild Stone EDPs look lighter, despite similar price."],
    ["Paid media scale and speed", "2.7x the Meta ads, 5x the Google creatives, refreshed every 12 days."],
    ["Gen Z, women and unisex", "Gourmand drops, women's gift sets, memes; Wild Stone speaks only to men."],
    ["Gifting", "Diwali “retirement” films (8.3M YouTube views) made perfume the new mithai box."],
    ["Adjacent categories", "Body wash (₹349 / 500 ml) and car fragrance, next to Wild Stone's grooming range."],
  ];
  items.forEach(([h, t], i) => {
    const x = 0.5 + (i % 2) * 4.6, y = 1.3 + Math.floor(i / 2) * 1.27;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w: 4.4, h: 1.12, fill: { color: C.bbbTint }, line: { color: C.bbbTint }, rectRadius: 0.08 });
    s.addText([{ text: h, options: { bold: true, fontSize: 13.5, color: C.bbb, breakLine: true } }, { text: t, options: { fontSize: 11.5, color: C.ink } }], { x: x + 0.15, y: y + 0.08, w: 4.1, h: 0.98, fontFace: BODY, valign: "top", margin: 0, isTextBox: true });
  });
}
{
  const s = base(false);
  title(s, "Where Wild Stone holds an edge");
  const items = [
    ["Brand salience", "8x BlaBliBlu's Google search interest; 229K Instagram followers."],
    ["Trust", "Half the negative share on Reddit (8% vs 16%); seen as honest value, not hype."],
    ["Scale of proof", "17.8K Amazon ratings on CODE Titanium, 10.9K on Flipkart for CODE Acqua, both 4.2."],
    ["Full price ladder", "₹199 deos to ₹999 Privé; body perfume, soap, face wash, gel."],
    ["Distribution", "Grocery, Blinkit, Zepto, Myntra, Amazon, Flipkart; BlaBliBlu is mostly D2C."],
    ["Cultural moments", "Piyush meme (36.6K likes) and “wild stone privé” as a breakout search."],
  ];
  items.forEach(([h, t], i) => {
    const x = 0.5 + (i % 2) * 4.6, y = 1.3 + Math.floor(i / 2) * 1.27;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w: 4.4, h: 1.12, fill: { color: C.wsTint }, line: { color: C.wsTint }, rectRadius: 0.08 });
    s.addText([{ text: h, options: { bold: true, fontSize: 13.5, color: C.ws, breakLine: true } }, { text: t, options: { fontSize: 11.5, color: C.ink } }], { x: x + 0.15, y: y + 0.08, w: 4.1, h: 0.98, fontFace: BODY, valign: "top", margin: 0, isTextBox: true });
  });
}
{
  const s = base(false);
  title(s, "Wild Stone's search lead is large but slipped in November, while BlaBliBlu held flat");
  s.addChart(pres.charts.LINE, [
    { name: "Wild Stone", labels: ["30 Aug", "6 Sep", "13 Sep", "20 Sep", "27 Sep", "4 Oct", "11 Oct", "18 Oct", "25 Oct", "1 Nov", "8 Nov", "15 Nov", "22 Nov", "29 Nov"], values: [53, 51, 50, 53, 56, 56, 57, 54, 44, 43, 44, 41, 42, 42] },
    { name: "BlaBliBlu", labels: ["30 Aug", "6 Sep", "13 Sep", "20 Sep", "27 Sep", "4 Oct", "11 Oct", "18 Oct", "25 Oct", "1 Nov", "8 Nov", "15 Nov", "22 Nov", "29 Nov"], values: [6, 5, 5, 4, 7, 7, 8, 8, 6, 6, 8, 5, 5, 6] },
  ], { x: 0.4, y: 1.25, w: 6.0, h: 3.8, chartColors: [C.ws, C.bbb], lineSize: 2.5, lineDataSymbol: "none", catAxisLabelColor: C.muted, catAxisLabelFontSize: 9.5, valAxisLabelColor: C.muted, valAxisLabelFontSize: 9.5, valGridLine: { color: "E6E9EA", size: 0.5 }, catGridLine: { style: "none" }, showLegend: true, legendPos: "t", legendFontSize: 11, legendFontFace: BODY, valAxisMinVal: 0 });
  bullets(s, [["Wild Stone fell ~25% ", "from its October peak, even during the Piyush moment and Black Friday."], ["Rising searches: ", "“wild stone privé” and “wild stone w2” (breakout), “icon” +1,500%, “boss” +200%."], ["Beardo ", "(83) and Bellavita (35) are the other names Wild Stone competes with in search."]], 6.7, 1.35, 2.8, 3.7, 12);
  source(s, "Google Trends, India, weekly, same comparison set (index 0–100 across Wild Stone, BlaBliBlu, Bellavita, Denver, Beardo).");
}

// ===== 6 Recommendations =====
divider("5", "Recommendations for Wild Stone", "");
{
  const s = base(false);
  title(s, "Recommendations for Wild Stone");
  const items = [
    ["Answer the ₹650 bundle.", "Launch a build-your-own “any 3 × 30 ml” at ₹649–699 with Edge, Ultra Sensual, Hydra and Red, on D2C, Blinkit and Zepto."],
    ["Fund the middle of the funnel.", "Today ~97% of Meta ads are discounts. Add always-on notes, comparisons and “which Wild Stone are you” content."],
    ["Turn the Piyush moment into paid.", "Run the best Piyush posts as partnership ads, and brief 20–30 new creatives a month to match BlaBliBlu's pace."],
    ["Prove longevity with numbers.", "Publish concentration and tested hours; fix CODE Acqua, the most-criticised product."],
    ["Shut down fakes.", "Use Amazon Transparency or Brand Registry codes and push official stores; fakes drive 1–2 star reviews."],
    ["Make Privé the credible trade-up.", "It is a breakout search. Seed it to Reddit and YouTube reviewers for honest reviews, the opposite of BlaBliBlu's paid buzz."],
    ["Defend the grooming range.", "Bundle a perfume with Edge shower gel before BlaBliBlu's body wash gains ground; consider a car fragrance."],
    ["Test a unisex gifting box.", "Privé Praline & Musk and Peach & Amber as a gourmand gift set, for Valentine's Day and Rakhi."],
  ];
  items.forEach(([b, t], i) => {
    const col = i % 2, row = Math.floor(i / 2);
    const x = 0.5 + col * 4.6, y = 1.25 + row * 0.98;
    s.addShape(pres.shapes.OVAL, { x, y: y + 0.05, w: 0.4, h: 0.4, fill: { color: C.ws }, line: { color: C.ws } });
    s.addText(String(i + 1), { x, y: y + 0.05, w: 0.4, h: 0.4, fontFace: HEAD, fontSize: 13, bold: true, color: C.white, align: "center", valign: "middle", margin: 0, isTextBox: true });
    s.addText([{ text: b + " ", options: { bold: true } }, { text: t, options: { color: C.muted } }], { x: x + 0.55, y, w: 3.85, h: 0.9, fontFace: BODY, fontSize: 11.5, color: C.ink, valign: "top", margin: 0, isTextBox: true });
  });
}

// ===== 7 Key takeaways =====
{
  const s = base(true);
  s.addText("Key takeaways", { x: 0.6, y: 0.45, w: 8.8, h: 0.6, fontFace: HEAD, fontSize: 28, bold: true, color: C.white, margin: 0, isTextBox: true });
  const items = [
    ["BlaBliBlu competes for the same shopper at the same price,", " with a cheaper bundle entry and a “parfum” story."],
    ["It out-advertises Wild Stone 3–5x and refreshes ads every 12 days;", " Wild Stone's paid media is almost all discounts."],
    ["Wild Stone still owns search (8x), trust (half the negative sentiment) and distribution;", " BlaBliBlu is distrusted as a marketing brand."],
    ["Longevity and fake stock are the shared weak spots,", " and the cheapest place for Wild Stone to pull ahead."],
    ["Privé and the Piyush moment are Wild Stone's best openings:", " back them with paid media and honest reviewer seeding."],
  ];
  const runs = [];
  items.forEach(([b, t], i) => { runs.push({ text: b, options: { bold: true, color: C.white, bullet: true } }); runs.push({ text: t, options: { color: "C5CDD0", breakLine: i < items.length - 1 } }); });
  s.addText(runs, { x: 0.6, y: 1.3, w: 8.8, h: 3.8, fontFace: BODY, fontSize: 16, valign: "top", paraSpaceAfter: 12, margin: 0, isTextBox: true });
}

// ===== Appendix =====
{
  const s = base(false);
  title(s, "Appendix: method and caveats");
  table(s, ["Layer", "Source", "Coverage"], [
    ["Meta ads", "Meta Ad Library", "All BlaBliBlu ads (137); 35 of Wild Stone's 51 read in full"],
    ["Google ads", "Google Ads Transparency Center", "BlaBliBlu 221, Wild Stone (McNroe) 42 creatives"],
    ["Instagram", "Instagram Graph API", "Every post: Wild Stone 42, BlaBliBlu 64"],
    ["YouTube", "Channel uploads", "Wild Stone 15, BlaBliBlu 5 videos"],
    ["Reddit", "Posts and comments, 12 months", "2,141 items; 291 Wild Stone, 169 BlaBliBlu mentions"],
    ["Reviews", "Amazon.in and Flipkart", "769 Amazon (8 products), 268 Flipkart (2 products)"],
    ["Search", "Google Trends, India", "Weekly, 12 months, 5 brands"],
    ["Prices", "Brand websites", "List prices, 30 Nov 2026"],
  ], { colW: [1.5, 3.0, 4.5], size: 11, rowH: 0.3 });
  s.addText("Caveats: ad spend and reach are not public for any brand. Funnel stages and sentiment are coded from ad copy and keywords. Paid YouTube views are inferred from like rates. Latest-100 Amazon reviews skew more negative than lifetime ratings. Quick-commerce apps have almost no written reviews.", { x: 0.5, y: 4.3, w: 9, h: 0.8, fontFace: BODY, fontSize: 11, color: C.muted, margin: 0, isTextBox: true });
}

pres.writeFile({ fileName: path.join(__dirname, "WildStone-vs-BlaBliBlu.pptx") }).then((f) => console.log("wrote", f));
