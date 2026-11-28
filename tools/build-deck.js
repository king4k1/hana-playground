// 하나원큐 놀이터 최종 발표 자료 생성기 (8장, 하나은행 PPT 템플릿)
// 실행: tools 폴더에서 npm install 후 npm run build
const pptxgen = require("pptxgenjs");
const fs = require("fs");
const path = require("path");
const { applyTheme } = require("./lib/apply_theme.js");

const ROOT = path.join(__dirname, "..");
const LOGO = path.join(ROOT, "assets", "hana-logo.png").split(path.sep).join("/");
const OUT = path.join(ROOT, "04_발표", process.env.OUT_NAME || "놀이터-최종발표자료-하나은행.pptx");
const LR = 302 / 340;

const HEX = { green: "008C8C", deep: "1A8576", red: "E5004F", black: "231816", gray: "8C8C88", gold: "E0A81C", navy: "2B2E4A", brown: "8B6F47" };
const TINT = { g15: "D9EEEE", g8: "EDF7F7", r8: "FDEDF3", gray15: "EEEEED", gray8: "F6F6F5", gold15: "FAF0D6" };
const THEME = {
  name: "Hana Bank", headFontFace: "맑은 고딕", bodyFontFace: "맑은 고딕",
  colors: { dk1: HEX.black, lt1: "FFFFFF", dk2: HEX.green, lt2: "F2F2F2", accent1: HEX.green, accent2: HEX.red, accent3: HEX.gold, accent4: HEX.navy, accent5: HEX.brown, accent6: HEX.gray, hlink: HEX.green, folHlink: HEX.deep },
};

const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE";
pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
pres.title = "하나원큐 놀이터 개선 프로젝트";
pres.company = "하나은행";
const C = pres.SchemeColor;
const GREEN = C.accent1, RED = C.accent2, BLACK = C.text1, GRAY = C.accent6, GOLD = C.accent3, WHITE = C.background1;
const H = 7.5;

pres.defineSlideMaster({ title: "COVER", background: { color: "FFFFFF" }, objects: [] });
pres.defineSlideMaster({ title: "TOC", background: { color: "FFFFFF" }, objects: [{ rect: { x: 0, y: 0, w: 0.14, h: H, fill: { color: GREEN }, line: { color: GREEN, width: 0 } } }] });
pres.defineSlideMaster({
  title: "CONTENT", background: { color: "FFFFFF" }, margin: [0.4, 0.6, 0.5, 0.6],
  objects: [
    { rect: { x: 0, y: 0, w: 0.14, h: H, fill: { color: GREEN }, line: { color: GREEN, width: 0 } } },
    { image: { path: LOGO, x: 11.62, y: 0.36, w: 0.4, h: 0.4 * LR } },
    { text: { text: "하나은행", options: { x: 12.06, y: 0.33, w: 0.95, h: 0.42, fontSize: 13, bold: true, color: GREEN, margin: 0, valign: "middle" } } },
    { line: { x: 0.6, y: 1.42, w: 12.13, h: 0, line: { color: "D9D9D7", width: 0.75 } } },
    { text: { text: "하나원큐 놀이터 개선 프로젝트", options: { x: 0.6, y: 7.05, w: 6, h: 0.3, fontSize: 9, color: GRAY, margin: 0 } } },
    { placeholder: { options: { name: "title", type: "title", x: 0.6, y: 0.3, w: 10.8, h: 0.62, fontSize: 26, bold: true, color: GREEN, margin: 0, valign: "middle", align: "left" }, text: "" } },
    { placeholder: { options: { name: "msg", type: "body", x: 0.6, y: 0.92, w: 12.1, h: 0.42, fontSize: 14, color: GRAY, margin: 0, valign: "middle", align: "left" }, text: "" } },
  ],
  slideNumber: { x: 12.33, y: 7.02, w: 0.4, h: 0.3, fontSize: 9, color: GRAY, align: "right" },
});

const T = (s, text, o) => s.addText(text, Object.assign({ isTextBox: true, margin: 0, fontSize: 12, color: BLACK, valign: "top" }, o));
const box = (s, o) => s.addShape(pres.shapes.ROUNDED_RECTANGLE, Object.assign({ rectRadius: 0.08, line: { color: GREEN, width: 1.25 }, fill: { color: "FFFFFF" } }, o));
const rect = (s, o) => s.addShape(pres.shapes.RECTANGLE, Object.assign({ line: { color: "FFFFFF", width: 0 } }, o));
const circle = (s, o) => s.addShape(pres.shapes.OVAL, Object.assign({ line: { color: "FFFFFF", width: 0 } }, o));
const title = (s, num, txt, msg) => { s.addText([{ text: num + " ", options: { color: RED } }, { text: txt }], { placeholder: "title" }); if (msg) s.addText(msg, { placeholder: "msg" }); };
const numTag = (s, n, x, y) => { rect(s, { x, y, w: 0.42, h: 0.34, fill: { color: GREEN } }); T(s, n, { x, y, w: 0.42, h: 0.34, fontSize: 13, bold: true, color: WHITE, align: "center", valign: "middle" }); };
const bullets = (arr, o) => arr.map((t, i) => ({ text: t, options: Object.assign({ bullet: true, breakLine: i < arr.length - 1 }, o || {}) }));
const cell = (t, o) => ({ text: t, options: Object.assign({ fontSize: 11, color: HEX.black, valign: "middle", margin: [3, 6, 3, 6] }, o || {}) });
const head = (t) => cell(t, { bold: true, color: "FFFFFF", fill: { color: HEX.green }, fontSize: 11.5 });
const tableOpts = (o) => Object.assign({ border: { type: "solid", pt: 0.75, color: "D9D9D7" }, fontFace: "맑은 고딕", autoPage: false }, o);
const chevron = (s, x, y, w, h, fill) => s.addShape(pres.shapes.CHEVRON, { x, y, w, h, fill: { color: fill }, line: { color: "FFFFFF", width: 0 } });

// ========== 1 표지 ==========
pres.addSection({ title: "표지" });
let s = pres.addSlide({ masterName: "COVER", sectionTitle: "표지" });
s.addImage({ path: LOGO, x: 1.7, y: 2.35, w: 2.3, h: 2.3 * LR, altText: "하나은행 로고" });
T(s, "하나은행", { x: 4.55, y: 2.0, w: 3, h: 0.45, fontSize: 18, bold: true, color: GREEN });
T(s, "손님들은 하나원큐 '놀이터'에서\n진짜로 노나?", { x: 4.55, y: 2.5, w: 8.2, h: 1.55, fontSize: 38, bold: true, color: GREEN, valign: "middle" });
T(s, "놀이터 인입 유도를 통한 하나원큐 이용 생활화, 그리고 상품 가입까지", { x: 4.55, y: 4.12, w: 8.2, h: 0.45, fontSize: 18, color: GREEN });
T(s, "적립은 거래에서, 수령은 놀이터에서", { x: 4.55, y: 4.72, w: 8.2, h: 0.4, fontSize: 16, bold: true, color: RED });
T(s, "2026. 11. 28", { x: 4.55, y: 5.55, w: 8.2, h: 0.35, fontSize: 12, color: GRAY });
s.addNotes("하나원큐 놀이터 개선 프로젝트입니다. 손님들은 놀이터에서 진짜로 놀까라는 질문에서 출발했습니다. 핵심은 손님이 이미 하는 거래를 놀이터에 오는 이유로 바꾸는 것, 적립은 거래에서, 수령은 놀이터에서입니다.");

// ---- 압축본 슬라이드 2, 3 (build2.js의 목차~사업 구조 구간을 대체) ----
// ========== 2 하나. 왜 놀이터인가 + 문제 증명 지표 ==========
pres.addSection({ title: "하나. 왜 놀이터인가" });
s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "하나. 왜 놀이터인가" });
title(s, "하나.", "왜 놀이터인가, 그리고 문제를 어떻게 증명하나", "이미 있는 자산 위에서 가장 큰 격차를 메우는 영역입니다. 출시 전 4주 동안 진단 지표 6개로 문제를 숫자로 확정합니다");
T(s, "하나원큐 MAU", { x: 0.6, y: 1.68, w: 4.3, h: 0.28, fontSize: 12, color: GRAY });
rect(s, { x: 0.6, y: 1.98, w: 4.3, h: 0.5, fill: { color: GREEN } });
T(s, "650만", { x: 0.75, y: 1.98, w: 2, h: 0.5, fontSize: 20, bold: true, color: WHITE, valign: "middle" });
T(s, "놀이터 구독자", { x: 0.6, y: 2.6, w: 4.3, h: 0.28, fontSize: 12, color: GRAY });
rect(s, { x: 0.6, y: 2.9, w: 0.43, h: 0.5, fill: { color: RED } });
T(s, "65만 (약 10%)", { x: 1.15, y: 2.9, w: 3, h: 0.5, fontSize: 20, bold: true, color: RED, valign: "middle" });
rect(s, { x: 0.6, y: 3.55, w: 4.3, h: 0.62, fill: { color: TINT.r8 } });
T(s, [{ text: "585만 명  ", options: { bold: true, color: RED, fontSize: 16 } }, { text: "놀이터에 오지 않는 손님", options: { fontSize: 12 } }], { x: 0.78, y: 3.55, w: 4.0, h: 0.62, valign: "middle" });
T(s, "선택 이유", { x: 0.6, y: 4.35, w: 4.3, h: 0.3, fontSize: 14, bold: true, color: GREEN });
[["격차가 가장 크다", "도달률 약 10%, 585만 명 미도달"], ["자산이 이미 있다", "데일리 리워드 · 구독자 65만"], ["금융으로 이어진다", "보상을 기대하고 오는 공간 (가정)"], ["개인화가 비어 있다", "작은 변화로도 체감이 큼"]].forEach((r, i) => {
  const y = 4.75 + i * 0.5;
  circle(s, { x: 0.6, y: y + 0.06, w: 0.32, h: 0.32, fill: { color: GREEN } });
  T(s, String(i + 1), { x: 0.6, y: y + 0.06, w: 0.32, h: 0.32, fontSize: 11, bold: true, color: WHITE, align: "center", valign: "middle" });
  T(s, [{ text: r[0] + "  ", options: { bold: true } }, { text: r[1], options: { color: GRAY, fontSize: 11 } }], { x: 1.05, y, w: 3.9, h: 0.44, fontSize: 12.5, valign: "middle" });
});
T(s, "문제 증명 진단 지표 (출시 전 4주 측정)", { x: 5.25, y: 1.68, w: 7.4, h: 0.32, fontSize: 14, bold: true, color: GREEN });
const drows = [[head("#"), head("진단 지표"), head("정의"), head("증명할 문제"), head("판단 기준")]];
[["1", "놀이터 도달률", "월 방문 손님 ÷ MAU", "손님이 안 온다", "20% 미만"], ["2", "진입 경로 비중", "경로별 유입 ÷ 전체 유입", "거래와 단절", "거래 완료 경로 0%"], ["3", "거래 후 즉시 이탈률", "거래 완료 30초 내 종료 ÷ 거래 완료", "거래만 하고 나감", "70% 이상 (가정)"], ["4", "홈 → 세부 진입률", "상세 클릭 ÷ 놀이터 방문", "직관적이지 않음", "기준값 측정"], ["5", "이벤트 노출 동일도", "손님 간 같은 이벤트 노출 비율", "개인화 없음", "90% 이상 (가정)"], ["6", "경유 가입 전환율", "방문 후 30일 내 가입 ÷ 방문", "상품 연결 없음", "기준값 측정"]].forEach((d, i) => drows.push([
  cell(d[0], { align: "center", bold: true, color: HEX.red, fontSize: 10.5 }), cell(d[1], { bold: true, fontSize: 10.5 }), cell(d[2], { fontSize: 10.5 }), cell(d[3], { color: HEX.red, bold: true, fontSize: 10.5 }), cell(d[4], { fontSize: 10.5 }),
].map((c) => { if (i % 2) c.options.fill = { color: TINT.gray8 }; return c; })));
s.addTable(drows, tableOpts({ x: 5.25, y: 2.08, w: 7.48, colW: [0.4, 1.7, 2.65, 1.43, 1.3], rowH: 0.48 }));
rect(s, { x: 5.25, y: 5.68, w: 7.48, h: 1.07, fill: { color: TINT.g8 } });
T(s, [{ text: "판단 방식  ", options: { bold: true, color: GREEN } }, { text: "6개 중 4개 이상이 기준을 넘으면 구조적 문제로 확정합니다. 측정값은 그대로 출시 후 비교의 기준값이 됩니다.", options: { breakLine: true } }, { text: "데이터 출처: 앱 행동 로그 · 유입 태그 · 캠페인 관리 시스템 · 계정계", options: { color: GRAY, fontSize: 10.5 } }], { x: 5.45, y: 5.68, w: 7.1, h: 1.07, fontSize: 12, valign: "middle", paraSpaceAfter: 3 });
s.addNotes("놀이터를 고른 이유는 격차가 가장 크고, 자산이 이미 있고, 금융으로 이어지기 좋고, 개인화가 비어 있기 때문입니다. MAU 650만 중 585만 명이 놀이터에 오지 않습니다. 이것이 문제임을 증명하기 위해 현업 진단 지표 6개를 정했습니다. 출시 전 4주 동안 측정해 6개 중 4개 이상이 기준을 넘으면 구조적 문제로 확정하고, 그 값이 출시 후 비교 기준이 됩니다.");

// ========== 3 둘. 사업적 타당성 + 비즈니스 구조 ==========
pres.addSection({ title: "둘. 사업적 타당성" });
s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "둘. 사업적 타당성" });
title(s, "둘.", "사업적 타당성과 비즈니스 구조", "거래가 보상을, 보상이 방문을, 방문이 가입을, 가입이 다시 거래를 만드는 플라이휠입니다");
[["시장", "금융 앱 앱테크 경쟁 심화. 놀이터가 약하면 비금융 접점을 다른 앱에 빼앗깁니다"], ["전략", "주거래·저원가성 예금 확보가 수익의 기반. 계좌이동·급여·재예치를 놀이터로"], ["투자", "기존 리워드·거래 완료 화면을 재활용해 적은 개발로 시작"]].forEach((w, i) => {
  const x = 0.6 + i * 4.13;
  rect(s, { x, y: 1.68, w: 3.87, h: 1.1, fill: { color: TINT.gray8 } });
  T(s, w[0], { x: x + 0.2, y: 1.78, w: 3.5, h: 0.32, fontSize: 14, bold: true, color: GREEN });
  T(s, w[1], { x: x + 0.2, y: 2.12, w: 3.5, h: 0.6, fontSize: 11.5 });
});
T(s, "기회 규모 (보수적 가정)", { x: 0.6, y: 3.0, w: 5.6, h: 0.32, fontSize: 14, bold: true, color: GREEN });
[["650만", "하나원큐 MAU", 5.6, GREEN], ["390만", "월 거래 손님 (MAU의 60%)", 4.9, GREEN], ["월 11.7만 명", "카드 클릭 3% (H2)", 4.2, C.accent5], ["월 2,340건", "놀이터 경유 가입 2%", 3.5, RED]].forEach((f, i) => {
  const w = f[2], x = 0.6 + (5.6 - w) / 2, y = 3.4 + i * 0.52;
  rect(s, { x, y, w, h: 0.45, fill: { color: f[3] } });
  T(s, [{ text: f[0] + "  ", options: { bold: true, fontSize: 13.5 } }, { text: f[1], options: { fontSize: 10.5 } }], { x, y, w, h: 0.45, color: WHITE, align: "center", valign: "middle" });
});
box(s, { x: 0.6, y: 5.55, w: 5.6, h: 1.2 });
T(s, [
  { text: "적금 1계좌 ≈ 연 2.9만 원", options: { bold: true, color: GREEN, breakLine: true } },
  { text: "월 30만 원 × 12개월, 평균 잔액 195만 원 × 예대마진 1.5% (가정)", options: { fontSize: 10.5, color: GRAY, breakLine: true } },
  { text: "월 2,340건 × 12 × 2.9만 원 ≈ " }, { text: "연 약 8억 원 이자이익 기회", options: { bold: true, color: RED } },
], { x: 0.8, y: 5.6, w: 5.25, h: 1.1, fontSize: 12, valign: "middle", paraSpaceAfter: 2 });
T(s, "수익 구조", { x: 6.5, y: 3.0, w: 6.2, h: 0.32, fontSize: 14, bold: true, color: GREEN });
const brow = [[head("수익원"), head("놀이터에서 만드는 행동"), head("은행 효과")]];
[["수신 이자이익", "도장판 쿠폰 → 적금, 만기 → 재예치", "신규 잔액 · 이탈 방지"], ["주거래 전환", "계좌이동 보상, 급여일 룰렛", "저원가성 예금"], ["환전 수수료", "해외결제 손님에게 우대 환전", "우대 후 수수료 수익"], ["대출 자산", "타행 대출 불러와 갈아타기", "자산 증가 (리워드 없음)"], ["그룹사 연계", "하나카드 · 하나증권 미션", "그룹 교차판매"]].forEach((r, i) => brow.push([cell(r[0], { bold: true, color: HEX.green, fontSize: 10.5 }), cell(r[1], { fontSize: 10.5 }), cell(r[2], { fontSize: 10.5 })].map((c) => { if (i % 2) c.options.fill = { color: TINT.gray8 }; return c; })));
s.addTable(brow, tableOpts({ x: 6.5, y: 3.4, w: 6.23, colW: [1.35, 2.88, 2.0], rowH: 0.36 }));
rect(s, { x: 6.5, y: 5.75, w: 2.95, h: 1.0, fill: { color: TINT.r8 } });
T(s, [{ text: "비용", options: { bold: true, color: RED, breakLine: true } }, { text: "돈통 리워드 (1인 월 1,500원 상한, 가정), 개발비", options: { fontSize: 10.5 } }], { x: 6.68, y: 5.75, w: 2.65, h: 1.0, fontSize: 13, valign: "middle" });
rect(s, { x: 9.6, y: 5.75, w: 3.13, h: 1.0, fill: { color: GREEN } });
T(s, [{ text: "성공 조건  ", options: { fontSize: 12 } }, { text: "리워드 ROI ≥ 1.0", options: { bold: true, fontSize: 16, breakLine: true } }, { text: "놀이터 경유 가입 이익 ≥ 리워드 비용", options: { fontSize: 10.5 } }], { x: 9.78, y: 5.75, w: 2.85, h: 1.0, color: WHITE, valign: "middle" });
s.addNotes("사업적 타당성입니다. 앱테크 경쟁은 심해지고, 주거래와 저원가성 예금 확보가 수익의 기반이며, 기존 자산을 재활용해 투자는 작습니다. 보수적으로 가정해도 월 2,340건의 놀이터 경유 가입, 적금만으로 연 8억 원 수준의 이자이익 기회입니다. 수익은 수신, 주거래, 환전, 대출, 그룹사 다섯 군데서 나오고, 놀이터 경유 가입 이익이 리워드 비용보다 크면 성공입니다.");

// ========== 7 셋. Critical path 최적 경로 ==========
pres.addSection({ title: "셋. 서비스 설계" });
s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "셋. 서비스 설계" });
title(s, "셋.", "Critical path로 고른 최적의 신규 서비스 경로", "손님이 가장 많이 오는 순간에, 가장 짧은 경로로 놀이터와 상품을 잇습니다");
const crows = [[head("유입 경로 후보"), head("노출 규모"), head("손님 맥락"), head("피로도 · 리스크"), head("측정 용이성"), head("판단")]];
[["A. 앱 홈 배너", "큼", "약함 (다른 목적)", "배너 무시", "보통", "보조"], ["B. 푸시 알림", "큼", "약함 (갑자기 옴)", "수신 거부 위험", "쉬움", "보조"], ["C. 거래 완료 화면 연결", "매우 큼 (매일)", "강함 (방금 거래, 보상 기대)", "하루 1회로 제한", "쉬움 (경로 태그)", "선택"]].forEach((r, i) => {
  const sel = i === 2;
  brow; crows.push(r.map((t, k) => cell(t, { bold: sel || k === 0, color: sel ? HEX.red : HEX.black, fill: sel ? { color: TINT.r8 } : undefined, align: k === 5 ? "center" : "left" })));
});
s.addTable(crows, tableOpts({ x: 0.6, y: 1.68, w: 12.13, colW: [2.6, 1.7, 2.75, 2.0, 1.85, 1.23], rowH: 0.42 }));
T(s, "선택한 경로: 3탭 안에 수령부터 가입까지", { x: 0.6, y: 3.65, w: 8, h: 0.35, fontSize: 15, bold: true, color: GREEN });
const flowSteps = [["거래 완료", "이체·급여·만기\n가입·계좌이동·환전", false], ["카드 노출", "하루 1회\n대상 거래만", true], ["카드 클릭", "1탭\n문구 A/B 테스트", true], ["놀이터 진입", "딥링크\n로그인 유지", true], ["돈통 수령", "1탭 · 수령 기한\n→ 메인지표 발생", true], ["맞춤 혜택", "1탭 · 추천 이유\n함께 표시", false], ["상품 가입", "상품설명서 확인\n→ 다시 거래로 ↻", false]];
flowSteps.forEach((p, k) => {
  const x = 0.6 + k * 1.72;
  chevron(s, x, 4.08, 1.78, 0.62, p[2] ? RED : TINT.g15);
  T(s, p[0], { x: x + 0.25, y: 4.08, w: 1.3, h: 0.62, fontSize: 12, bold: true, color: p[2] ? WHITE : GREEN, align: "center", valign: "middle" });
  T(s, p[1], { x: x + 0.1, y: 4.8, w: 1.6, h: 0.65, fontSize: 10.5, color: BLACK, align: "center" });
});
rect(s, { x: 0.6, y: 5.65, w: 12.13, h: 1.05, fill: { color: TINT.g8 } });
T(s, [{ text: "왜 최적인가  ", options: { bold: true, color: GREEN } }, { text: "빨간 4단계(노출 → 클릭 → 진입 → 수령)가 끊기면 메인지표가 생기지 않습니다. 그래서 이 구간에 개발·운영 점검을 집중하고, 나머지 단계는 2차 고도화 대상으로 둡니다." }], { x: 0.85, y: 5.65, w: 11.7, h: 1.05, fontSize: 13, valign: "middle" });
s.addNotes("어디서 손님을 데려올지 세 가지 경로를 비교했습니다. 앱 홈 배너와 푸시는 규모는 크지만 손님 맥락이 약하고 피로도가 큽니다. 거래 완료 화면은 매일 가장 많이 보는 화면이고, 손님이 방금 거래를 마쳐 보상을 기대하는 순간이라 이 경로를 골랐습니다. 거래 완료에서 수령, 혜택, 가입까지 3탭 안에 끝나도록 설계했고, 끊기면 안 되는 노출, 클릭, 진입, 수령 4단계를 critical path로 두고 집중 관리합니다.");

// ========== 8 셋. 프로토타입 ==========
s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "셋. 서비스 설계" });
title(s, "셋.", "그 경로를 그대로 구현한 클릭형 프로토타입", "현행 놀이터 화면을 분석해 톤을 맞췄고, 마이데이터 동의·미동의 손님을 비교할 수 있습니다");
const phones = [
  { n: "01", t: "거래 완료 → 놀이터 카드", d: [{ text: "거래 완료 화면마다", options: { breakLine: true } }, { text: "놀이터로 가는 한 줄 카드", options: { bold: true } }] },
  { n: "02", t: "새 놀이터 홈", d: [{ text: "돈통 · 맞춤 배너 · 오늘의 리워드", options: { breakLine: true } }, { text: "나를 위한 혜택", options: { bold: true } }, { text: " · 도장판" }] },
  { n: "03", t: "혜택 상세 → 가입", d: [{ text: "계좌이동 · 적금 상품몰 · 환전", options: { breakLine: true } }, { text: "타행 대출 불러오기", options: { bold: true } }, { text: "까지 연결" }] },
];
phones.forEach((p, i) => {
  const x = 0.6 + i * 4.13, cw = 3.85;
  numTag(s, p.n, x, 1.68);
  T(s, p.t, { x: x + 0.52, y: 1.68, w: cw - 0.52, h: 0.34, fontSize: 15, bold: true, valign: "middle" });
  const px = x + (cw - 1.75) / 2, py = 2.15, pw = 1.75, ph = 3.2, ix = px + 0.12, iw = pw - 0.24;
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: px, y: py, w: pw, h: ph, rectRadius: 0.18, fill: { color: "FFFFFF" }, line: { color: "2A2A2A", width: 3 } });
  const rr = (yy, hh, fill, line) => s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: ix, y: yy, w: iw, h: hh, rectRadius: 0.05, fill: { color: fill || "FFFFFF" }, line: { color: line || "D0D0D0", width: 0.75 } });
  if (i === 0) {
    circle(s, { x: px + pw / 2 - 0.25, y: py + 0.35, w: 0.5, h: 0.5, fill: { color: GREEN } });
    T(s, "✓", { x: px + pw / 2 - 0.25, y: py + 0.35, w: 0.5, h: 0.5, fontSize: 16, bold: true, color: WHITE, align: "center", valign: "middle" });
    T(s, "김하나님에게\n50,000원을 보냈어요", { x: ix, y: py + 0.95, w: iw, h: 0.5, fontSize: 9, bold: true, align: "center" });
    [0, 1, 2].forEach((k) => rect(s, { x: ix, y: py + 1.6 + k * 0.22, w: iw, h: 0.02, fill: { color: "E5E5E5" } }));
    rr(py + 2.3, 0.5, TINT.g15, HEX.green);
    T(s, "이체 도장 +1\n놀이터에서 받기 ›", { x: ix + 0.05, y: py + 2.3, w: iw - 0.1, h: 0.5, fontSize: 8, bold: true, color: GREEN, valign: "middle" });
  } else if (i === 1) {
    rect(s, { x: ix, y: py + 0.2, w: iw, h: 0.42, fill: { color: TINT.g15 } });
    T(s, "내 돈통  12,450원", { x: ix + 0.06, y: py + 0.2, w: iw - 0.1, h: 0.42, fontSize: 9, bold: true, color: GREEN, valign: "middle" });
    rr(py + 0.7, 0.26);
    T(s, "맞춤  급여 손님 적금 +0.5%p", { x: ix + 0.05, y: py + 0.7, w: iw - 0.1, h: 0.26, fontSize: 6.5, valign: "middle" });
    [TINT.g15, TINT.gold15, "E3EAF5", "EEE8F7"].forEach((c, k) => rect(s, { x: ix + (k % 2) * (iw / 2 + 0.02), y: py + 1.04 + Math.floor(k / 2) * 0.36, w: iw / 2 - 0.02, h: 0.32, fill: { color: c } }));
    ["OX퀴즈", "행운 동전", "축구", "건강자산"].forEach((l, k) => T(s, l, { x: ix + (k % 2) * (iw / 2 + 0.02) + 0.04, y: py + 1.04 + Math.floor(k / 2) * 0.36, w: iw / 2 - 0.08, h: 0.32, fontSize: 6.5, bold: true, valign: "middle" }));
    ["이동  계좌이동 1,000원", "적금  우대금리 +0.5%p", "FX  환전 90% 우대", "대출  갈아타기 금리 확인"].forEach((l, k) => { rr(py + 1.85 + k * 0.3, 0.26); T(s, l, { x: ix + 0.05, y: py + 1.85 + k * 0.3, w: iw - 0.1, h: 0.26, fontSize: 6.5, valign: "middle" }); });
  } else {
    T(s, "타행 대출 가져오기", { x: ix, y: py + 0.22, w: iw, h: 0.25, fontSize: 8.5, bold: true, align: "center" });
    [["국민은행 신용대출", "3,200만 · 6.2%"], ["현대카드 카드론", "300만 · 14.9%"]].forEach((l, k) => { rr(py + 0.58 + k * 0.52, 0.44); T(s, [{ text: l[0], options: { bold: true, breakLine: true } }, { text: l[1], options: { color: GRAY } }], { x: ix + 0.06, y: py + 0.58 + k * 0.52, w: iw - 0.1, h: 0.44, fontSize: 7, valign: "middle" }); });
    rect(s, { x: ix, y: py + 1.7, w: iw, h: 0.62, fill: { color: TINT.g15 } });
    T(s, [{ text: "또래보다 1.1%p 높아요", options: { bold: true, breakLine: true } }, { text: "갈아타면 연 4.9~5.4%", options: { color: GREEN, bold: true } }], { x: ix + 0.06, y: py + 1.7, w: iw - 0.1, h: 0.62, fontSize: 7.5, valign: "middle" });
    rr(py + 2.5, 0.34, HEX.green, HEX.green);
    T(s, "갈아타기 금리 확인", { x: ix, y: py + 2.5, w: iw, h: 0.34, fontSize: 8, bold: true, color: WHITE, align: "center", valign: "middle" });
  }
  T(s, p.d, { x, y: 5.48, w: cw, h: 0.6, fontSize: 12, align: "center" });
});
[[0.8, 6.2, 11.73, 0], [0.8, 6.08, 0, 0.12], [12.53, 6.08, 0, 0.12], [6.665, 6.2, 0, 0.12]].forEach((l) => s.addShape(pres.shapes.LINE, { x: l[0], y: l[1], w: l[2], h: l[3], line: { color: GREEN, width: 1.25 } }));
T(s, "화면 15개 이상 · 손님 유형 2가지 · 피드백 5회 반영 — 링크로 바로 눌러 볼 수 있습니다", { x: 0.6, y: 6.4, w: 12.13, h: 0.4, fontSize: 16, bold: true, color: RED, align: "center", valign: "middle" });
s.addNotes("앞에서 고른 경로를 그대로 프로토타입으로 구현했습니다. 거래 완료 화면의 카드, 새 놀이터 홈, 그리고 계좌이동, 적금 상품몰, 환전, 타행 대출 불러오기까지 15개 넘는 화면을 직접 눌러 볼 수 있습니다.");

// ========== 9 넷. 성공 지표 ==========
pres.addSection({ title: "넷. 성공 지표" });
s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "넷. 성공 지표" });
title(s, "넷.", "성공 여부를 판단하는 지표 체계", "메인지표 1개를 원인지표 5개로 움직이고, 가드레일 7개로 지키며, 가설 6개로 검증합니다");
rect(s, { x: 0.6, y: 1.68, w: 12.13, h: 0.95, fill: { color: GREEN } });
T(s, "메인지표 (North Star)", { x: 0.85, y: 1.72, w: 3, h: 0.3, fontSize: 11, color: WHITE });
T(s, "주간 거래보상 수령 손님 수", { x: 0.85, y: 2.0, w: 4.6, h: 0.5, fontSize: 22, bold: true, color: WHITE, valign: "middle" });
T(s, "7일 동안 거래로 쌓인 보상을 놀이터 돈통에서 받은 손님 수. 거래와 방문이 함께 일어난 순간만 셉니다. 목표 기준값 +20% (12주, 가정)", { x: 5.6, y: 1.68, w: 6.9, h: 0.95, fontSize: 13, color: WHITE, valign: "middle" });
const col = (x, hd, tag, tagColor, rows) => {
  box(s, { x, y: 2.85, w: 3.9, h: 3.05 });
  T(s, hd, { x: x + 0.2, y: 2.98, w: 2.6, h: 0.35, fontSize: 15, bold: true, color: GREEN, valign: "middle" });
  T(s, tag, { x: x + 2.45, y: 3.0, w: 1.28, h: 0.3, fontSize: 10, bold: true, color: tagColor, align: "right", valign: "middle" });
  rows.forEach((r, k) => {
    const y = 3.42 + k * 0.48;
    rect(s, { x: x + 0.18, y, w: 3.54, h: 0.4, fill: { color: k % 2 ? "FFFFFF" : TINT.gray8 } });
    T(s, [{ text: r[0] + "  ", options: { bold: true, color: RED } }, { text: r[1] }], { x: x + 0.28, y, w: 2.6, h: 0.4, fontSize: 11.5, valign: "middle" });
    T(s, r[2], { x: x + 2.75, y, w: 0.9, h: 0.4, fontSize: 11, bold: true, color: r[3] || GRAY, align: "right", valign: "middle" });
  });
};
col(0.6, "원인지표 5", "Input · 매주", GREEN, [["IN1", "연결고리 클릭률", "3%↑"], ["IN2", "보상 수령 완료율", "70%↑"], ["IN3", "주간 수령 일수", "+0.5일"], ["IN4", "맞춤 혜택 진입률", "+30%"], ["IN5", "경유 가입 전환율", "+20%"]]);
col(4.715, "가드레일 7", "Guardrail · 매일", RED, [["G1", "완료 화면 속도 +200ms", "즉시 중단", RED], ["G2", "보상 지급 오류 0.5%", "즉시 중단", RED], ["G3", "어뷰징 수령 1%", "즉시 중단", RED], ["G4·5", "리워드 비용 · 민원", "검토", GOLD], ["G6·7", "푸시 거부 · 신규 대출", "검토", GOLD]]);
col(8.83, "검증 가설 6", "홀드아웃 10%", GREEN, [["H1", "수령은 놀이터에서 → 재방문", "최우선", RED], ["H2", "완료 카드 클릭률 3%", "최우선", RED], ["H3", "맞춤 추천 진입 +30%", "중간", GOLD], ["H4", "도장판 쿠폰 → 적금", "중간", GOLD], ["H5·6", "재예치 · 계좌이동", "낮음"]]);
T(s, [{ text: "판정 규칙  ", options: { bold: true, color: GREEN } }, { text: "가드레일을 지키면서 메인지표가 홀드아웃 대비 오르면 성공. 가드레일 G1~G3을 넘으면 30분 안에 해당 기능을 끕니다. DAU는 보고용(PRD 목표 +10~15%)으로만 봅니다." }], { x: 0.6, y: 6.1, w: 12.13, h: 0.7, fontSize: 12.5, valign: "middle" });
s.addNotes("성공 여부는 이렇게 판단합니다. 메인지표는 주간 거래보상 수령 손님 수입니다. 이를 움직이는 원인지표 5개, 망가지면 안 되는 가드레일 7개, 먼저 확인할 가설 6개를 정했습니다. 가드레일을 지키면서 메인지표가 홀드아웃 대비 오르면 성공이고, 완료 화면 속도, 지급 오류, 어뷰징이 기준을 넘으면 즉시 기능을 끕니다.");

// ========== 10 다섯. AI 도구·과정·검증 ==========
pres.addSection({ title: "다섯. AI 활용과 실행" });
s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "다섯. AI 활용과 실행" });
title(s, "다섯.", "사용한 AI 도구, 도구별 사용 과정과 검증", "Claude Code를 중심으로 PM Skills 플러그인을 연결해, 기획부터 발표까지 하루 한 세션으로 진행했습니다");
const arows = [[head("AI 도구"), head("사용 과정"), head("산출물"), head("검증 과정")]];
[
  ["Claude Code (Opus)", "모든 작업의 실행 환경. 자연어로 요청하면 문서·코드·슬라이드를 만들고 고침", "전체 산출물", "단계마다 결과를 확인한 뒤 다음 요청"],
  ["PM Skills · /write-prd", "주제·목표·배경·개선안 입력 → 8섹션 PRD, JTBD 가치 제안, 가정·열린 질문 분리", "PRD", "사람이 1차 범위를 연결고리 4개로 축소"],
  ["이미지 분석 (멀티모달)", "하나원큐 놀이터 캡처를 입력 → 탭·카드·리스트 구조와 색감 추출", "디자인 기준", "실제 앱 화면과 대조"],
  ["Artifacts (공유 링크)", "프로토타입을 링크로 배포해 팀이 직접 클릭, 수정 요청을 받아 v1 → v5 재배포", "클릭형 프로토타입", "수정 때마다 코드 문법 검사 + 팀 클릭 테스트"],
  ["PM Skills · /north-star-metric · /metrics-dashboard", "메인지표 선정 → 원인지표·가드레일·critical path·검증 가설 설계", "지표 체계", "북극성 7가지 기준 점검, 은행 규제 관점 검토"],
  ["pptx 스킬 + 하나은행 템플릿", "템플릿 md와 로고를 읽어 브랜드 규칙대로 슬라이드 생성", "발표 자료", "PowerPoint로 전 장 렌더링 → 줄바꿈·정렬 수정"],
].forEach((r, i) => arows.push([cell(r[0], { bold: true, color: HEX.green }), cell(r[1]), cell(r[2], { bold: true }), cell(r[3], { color: HEX.red })].map((c) => { if (i % 2) c.options.fill = { color: TINT.gray8 }; return c; })));
s.addTable(arows, tableOpts({ x: 0.6, y: 1.68, w: 12.13, colW: [2.75, 4.88, 1.6, 2.9], rowH: 0.5 }));
const ver = [["자동 검증", "코드 문법 검사 · PowerPoint 렌더링", GREEN], ["기준 검증", "북극성 7가지 기준 · 수치는 가정 표시", C.accent5], ["사람 검증", "은행 규제 확인 · 복잡한 화면 단순화", RED]];
ver.forEach((v, i) => {
  const x = 0.6 + i * 4.13;
  rect(s, { x, y: 5.75, w: 3.87, h: 0.98, fill: { color: v[2] } });
  T(s, [{ text: v[0], options: { bold: true, fontSize: 14, breakLine: true } }, { text: v[1], options: { fontSize: 11 } }], { x: x + 0.2, y: 5.75, w: 3.5, h: 0.98, color: WHITE, valign: "middle" });
});
s.addNotes("사용한 AI 도구와 과정입니다. Claude Code를 실행 환경으로 두고, PM Skills 플러그인의 write-prd로 PRD를, 캡처 이미지 분석으로 현행 화면을, Artifacts 링크로 프로토타입을 공유하며 다섯 번 고쳤습니다. 지표는 north-star-metric과 metrics-dashboard 스킬로 설계했고, 발표 자료는 pptx 스킬과 하나은행 템플릿으로 만들었습니다. 검증은 세 겹입니다. 코드 검사와 렌더링 같은 자동 검증, 북극성 기준과 가정 표시 같은 기준 검증, 그리고 은행 규제를 사람이 보는 검증입니다.");

// ========== 8 다섯. 기대 효과 + 그룹사 연계 + 실행 계획 ==========
s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "다섯. AI 활용과 실행" });
title(s, "다섯.", "기대 효과, 그룹사 연계, 실행 계획", "놀이터를 하나금융그룹 혜택의 입구로 키우되, 측정으로 시작해 검증된 것만 확장합니다");
box(s, { x: 0.6, y: 1.68, w: 4.0, h: 3.05 });
T(s, "기대 효과 (목표, 가정)", { x: 0.8, y: 1.8, w: 3.6, h: 0.32, fontSize: 14, bold: true, color: GREEN });
s.addChart(pres.charts.BAR, [{ name: "목표 증가율", labels: ["놀이터 DAU", "메인지표", "혜택 진입", "경유 가입"], values: [12.5, 20, 30, 20] }], {
  x: 0.7, y: 2.15, w: 3.8, h: 2.05, barDir: "col", chartColors: [HEX.green, HEX.gold, HEX.navy, HEX.deep],
  showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: '+General"%"', dataLabelFontSize: 9.5, dataLabelFontFace: "+mn-lt", dataLabelColor: HEX.black,
  catAxisLabelFontSize: 9, catAxisLabelFontFace: "+mn-lt", catAxisLabelColor: HEX.black, valAxisHidden: true, valGridLine: { style: "none" }, catGridLine: { style: "none" },
  valAxisMinVal: 0, valAxisMaxVal: 36, showLegend: false, varyColors: true, barGapWidthPct: 60,
});
T(s, "+ 주거래 전환 · 수신 유지 · 연 약 8억 원 기회 (가정)", { x: 0.8, y: 4.25, w: 3.7, h: 0.35, fontSize: 10.5, color: GRAY });
T(s, [{ text: "그룹사 연계  ", options: { bold: true, color: GREEN, fontSize: 14 } }, { text: "2단계 · 손님 동의와 금융지주회사법상 정보 제공 요건 검토 전제", options: { color: GRAY, fontSize: 10.5 } }], { x: 4.85, y: 1.68, w: 7.9, h: 0.32, valign: "middle" });
[["하나카드", "해외결제 손님 환전 우대, 카드 결제도 도장 적립. 카드론 고금리는 갈아타기 안내 (리워드 없음)"], ["하나증권", "돈통에 모인 돈으로 '첫 투자' 미션 (소수점 투자·ETF), 계좌 개설 보상"], ["하나생명 · 하나손해보험", "건강자산관리 걸음수 리워드와 연계한 미니 보험·건강 혜택"], ["하나머니 (하나멤버스)", "돈통 꺼내기를 하나머니 전환으로 연결해 그룹 가맹점에서 사용"]].forEach((g, i) => {
  const x = 4.85 + (i % 2) * 3.97, y = 2.1 + Math.floor(i / 2) * 1.33;
  rect(s, { x, y, w: 3.85, h: 1.22, fill: { color: i % 3 === 0 ? TINT.g8 : TINT.gray8 } });
  s.addShape(pres.shapes.OVAL, { x: x + 0.15, y: y + 0.13, w: 0.36, h: 0.36, fill: { color: "FFFFFF" }, line: { color: GREEN, width: 1 } });
  s.addImage({ path: LOGO, x: x + 0.21, y: y + 0.2, w: 0.24, h: 0.24 * LR });
  T(s, g[0], { x: x + 0.62, y: y + 0.13, w: 3.1, h: 0.36, fontSize: 13, bold: true, color: GREEN, valign: "middle" });
  T(s, g[1], { x: x + 0.18, y: y + 0.55, w: 3.55, h: 0.62, fontSize: 10.5 });
});
T(s, "실행 계획", { x: 0.6, y: 4.9, w: 4, h: 0.32, fontSize: 14, bold: true, color: GREEN });
[["0단계 · 4주", "진단 지표·기준값 측정, 준법 검토 착수", RED], ["1단계 · 1분기", "돈통·연결고리 MVP 출시, 홀드아웃 10%", GREEN], ["판정 · 12주 후", "H1·H2로 구조 확정, 리워드 ROI 점검", C.accent5], ["2단계 · 이후", "연결고리 확장 · 그룹사 연계", C.accent4]].forEach((p, k) => {
  const x = 0.6 + k * 3.03;
  chevron(s, x, 5.28, 3.05, 0.5, p[2]);
  T(s, p[0], { x: x + 0.45, y: 5.28, w: 2.2, h: 0.5, fontSize: 12.5, bold: true, color: WHITE, valign: "middle" });
  T(s, p[1], { x: x + 0.15, y: 5.85, w: 2.75, h: 0.5, fontSize: 11 });
});
T(s, "손님이 이미 하는 거래가, 놀이터에 오는 이유가 됩니다.  감사합니다", { x: 0.6, y: 6.42, w: 12.13, h: 0.42, fontSize: 18, bold: true, color: RED, align: "center", valign: "middle" });
s.addNotes("기대 효과는 놀이터 DAU 10에서 15%, 메인지표 20%, 혜택 진입 30%, 경유 가입 20% 증가이며 모두 측정 후 확정할 가정입니다. 2단계에서는 하나카드, 하나증권, 생명·손해보험, 하나머니와 연결해 놀이터를 그룹 혜택의 입구로 키웁니다. 그룹사 정보 활용은 손님 동의와 법적 요건 검토가 전제입니다. 실행은 4주 측정, 1분기 MVP와 홀드아웃, 12주 후 판정, 검증된 것만 확장 순서입니다. 손님이 이미 하는 거래가 놀이터에 오는 이유가 됩니다. 감사합니다.");

(async () => {
  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  const JSZip = require(require.resolve("jszip", { paths: [require.resolve("pptxgenjs")] }));
  const zip = await JSZip.loadAsync(fs.readFileSync(OUT));
  for (const name of Object.keys(zip.files).filter((n) => /^ppt\/(slides|slideLayouts)\/[^/]+\.xml$/.test(n))) {
    let x = await zip.file(name).async("string");
    x = x.replace(/<a:pPr(?![^>]*eaLnBrk)/g, '<a:pPr eaLnBrk="0"').replace(/<a:p>(?!<a:pPr)/g, '<a:p><a:pPr eaLnBrk="0"/>');
    zip.file(name, x);
  }
  fs.writeFileSync(OUT, await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }));
  console.log("written", OUT);
})().catch((e) => { console.error(e); process.exit(1); });
