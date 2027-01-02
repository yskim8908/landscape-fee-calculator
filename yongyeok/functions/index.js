const { setGlobalOptions } = require("firebase-functions/v2");
const { onCall, HttpsError } = require("firebase-functions/v2/https");
const { defineSecret } = require("firebase-functions/params");
const admin = require("firebase-admin");
const JSZip = require("jszip");
const fs = require("fs");
const path = require("path");
const environmentCalc = require("./serviceBlueprint/environment/calc.js");
const trafficCalc = require("./serviceBlueprint/traffic/calc.js");
const pipeCleaningCalc = require("./serviceBlueprint/pipecleaning/calc.js");
const postEiaCalc = require("./serviceBlueprint/postEnvironmentalMonitoring/calc.js");
const dfsCalc = require("./serviceBlueprint/designSafetyReview/calc.js");
const waterworksCalc = require("./serviceBlueprint/waterworks/calc.js");
const roadCalc = require("./serviceBlueprint/road/calc.js");
const landscapeCalc = require("./serviceBlueprint/landscape/calc.js");
const railwayCalc = require("./serviceBlueprint/railway/calc.js");
const railwayTrackCalc = require("./serviceBlueprint/railwayTrack/calc.js");
const portCalc = require("./serviceBlueprint/port/calc.js");
const riverCalc = require("./serviceBlueprint/river/calc.js");
const damCalc = require("./serviceBlueprint/dam/calc.js");
const simpleSewageCalc = require("./serviceBlueprint/simpleSewage/calc.js");
const leakDetectionCalc = require("./serviceBlueprint/leakDetection/calc.js");
const valveInspectionCalc = require("./serviceBlueprint/valveInspection/calc.js");
const networkMappingCalc = require("./serviceBlueprint/networkMapping/calc.js");
const blockSystemPlanningCalc = require("./serviceBlueprint/blockSystemPlanning/calc.js");
const treatmentFacilityCalc = require("./serviceBlueprint/treatmentFacility/calc.js");
const sewerPipeCalc = require("./serviceBlueprint/sewerPipe/calc.js");
const ruralRestructuringCalc = require("./serviceBlueprint/ruralRestructuring/calc.js");
const ruralMaintenanceCalc = require("./serviceBlueprint/ruralMaintenance/calc.js");
const mountainHazardReviewCalc = require("./serviceBlueprint/mountainHazardReview/calc.js");
const smartGreenIndustrialComplexCalc = require("./serviceBlueprint/smartGreenIndustrialComplex/calc.js");
const electricalEngineeringCalc = require("./serviceBlueprint/electricalEngineering/calc.js");
const infoCommSupervisionCalc = require("./serviceBlueprint/infoCommSupervision/calc.js");
const railwayDiagnosisSignalCalc = require("./serviceBlueprint/railwayDiagnosisSignal/calc.js");
const railwayDiagnosisPowerCalc = require("./serviceBlueprint/railwayDiagnosisPower/calc.js");
const railwayDiagnosisCommCalc = require("./serviceBlueprint/railwayDiagnosisComm/calc.js");
// 서식 라이브러리는 exceljs를 직접 require하지 않아(빌더 함수들이 워크북이 아니라
// 이미 만들어진 워크시트만 건드린다) 배포 시 "소스코드 분석" 단계에 영향이 없다 — 최상단에서
// 바로 불러와도 안전하다(exceljs 자체의 지연 로딩은 build*Excel 함수 안에서 그대로 유지).
const excelLib = require("./lib/excelReportLibrary.js");
const scheduleTableLib = require("./lib/scheduleTableLibrary.js");

admin.initializeApp();

// 서울 리전으로 고정 — 국내 사용자 지연시간 최소화 (워크브릿지와 동일 설정)
setGlobalOptions({ region: "asia-northeast3" });

// 원포트AI(oneport.kr) 경유 — 하나의 키로 여러 회사 모델을 OpenAI 호환 형식으로 호출하는
// 중개 플랫폼(2026-12-06, 모두의창업 지원금으로 구매한 크레딧 사용). Secret은 Firebase 프로젝트
// 단위로 격리되어 있어서, 배포 전 `firebase functions:secrets:set ONEPORT_API_KEY --project
// engineering-fee-calculation`를 한 번 실행해줘야 한다.
const ONEPORT_API_KEY = defineSecret("ONEPORT_API_KEY");
const ONEPORT_BASE_URL = "https://oneport.kr/v1";

// 노임단가 산출근거(한국엔지니어링협회 공표문)를 PyMuPDF로 미리 렌더링해둔 이미지 —
// 세 바구니가 전부 같은 공표문을 쓰므로 공용 자산 하나로 충분하다(2026-12-06).
// 모듈 스코프에 캐시해서, 콜드스타트당 한 번만 디스크에서 읽는다(파일이 바뀌지 않으므로).
const WAGE_NOTICE_IMAGE_PATH = path.join(__dirname, "serviceBlueprint", "common", "assets", "wage_notice.png");
let _wageNoticeImageCache = null;
function readWageNoticeImage() {
  if (!_wageNoticeImageCache) _wageNoticeImageCache = fs.readFileSync(WAGE_NOTICE_IMAGE_PATH);
  return _wageNoticeImageCache;
}

// 품셈 기준표(투입인원수 산정기준 / 환산계수·보정계수) 근거 이미지 — 2026-12-08 §23에서
// 라이브러리 폴더에 페이지별로 추출해둔 것을 바구니별 assets/로 옮겨와 그대로 읽는다.
// variant가 있는 바구니(사후환경영향조사/설계안전성검토)는 assets/<variant>/<category>/,
// 없는 바구니(환경/도로)는 assets/<category>/ 아래 1.png,2.png,... 순서로 저장돼 있다.
const _criteriaImageCache = {};
function readCriteriaImages(basketFolder, category, variant) {
  const parts = variant ? [basketFolder, "assets", variant, category] : [basketFolder, "assets", category];
  const dir = path.join(__dirname, "serviceBlueprint", ...parts);
  if (_criteriaImageCache[dir]) return _criteriaImageCache[dir];
  const files = fs.readdirSync(dir)
    .filter((f) => f.endsWith(".png"))
    .sort((a, b) => Number(path.basename(a, ".png")) - Number(path.basename(b, ".png")));
  const buffers = files.map((f) => fs.readFileSync(path.join(dir, f)));
  _criteriaImageCache[dir] = buffers;
  return buffers;
}

// 이미 들어간 표 내용 바로 옆(인쇄 영역 밖)에서 이미지를 시작하기 위한 여유 열.
// "5.투입인원수 산정"·"6.보정계수·환산계수 산출"(복합용역의 "5-N.투입인원수(라벨)"·
// "6-N.환산계수(라벨)" 포함 — excelLib.isLaborOrFactorSheet 참고)은 표 끝(인쇄 영역 경계)과
// 근거 이미지가 멀찍이 떨어져 보인다는 지적이라 여유 없이 바로 붙인다. 다른 탭은 기존 간격
// (+3)을 유지한다(2027-01-02 사용자 보고).
function nextFreeCol(ws) {
  const lastCol = (ws.lastColumn && ws.lastColumn.number) || 1;
  const gap = excelLib.isLaborOrFactorSheet(ws.name) ? 0 : 3;
  return lastCol + gap;
}

// XML 텍스트 안에 값을 삽입할 때 특수문자가 태그로 오인되지 않도록 이스케이프
function escapeXml(str) {
  return String(str)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;");
}

// ── 과업지시서 초안 미리보기(2026-12-16) ───────────────────────────────────
// build*Directive가 실제로 만들어낼 hwpx(토큰 치환·추가조항 삽입까지 전부 끝난 최종 바이트)를
// 그대로 다시 열어서 글자만 뽑아 보여준다 — hwpx 내부 구조는 건드리지 않고 "읽기"만 하므로,
// 완료 시 실제로 다운로드될 파일과 미리보기가 항상 100% 똑같다(별도 템플릿/파서를 안 만든 이유).
// 표(<hp:tbl>, 예: 예정공정표) 안의 "막대" 칸은 글자가 없는 빈 문단이라, 일반 문단 추출로는
// 사이드바에 빈 줄만 남고 표 내용이 사실상 사라진다(2026-12-27, Ⅳ.예정공정표 도입 시 발견).
// "채움색" borderFillIDRef를 바구니마다 하드코딩(예: "5")으로 가정하지 않는다 — 2026-12-28
// 교통영향평가처럼 한글 재저장으로 borderFill id가 다른 번호(예: "6")로 바뀌는 바구니가 실제로
// 생겨서, 숫자를 고정하면 그 바구니만 미리보기가 조용히 빈 줄로 나온다(2026-12-29 발견). 대신
// 첫 행(헤더 행)은 scheduleTableLibrary가 전부 "빈칸" id로만 칠한다는 규칙을 이용해, 헤더 행의
// borderFillIDRef를 "빈칸 id"로 읽어두고 그 값과 다른 칸만 "막대 칸"으로 판정한다.
function summarizeScheduleTable(tblXml) {
  const lines = [];
  let emptyId = null;
  for (const tr of tblXml.matchAll(/<hp:tr>([\s\S]*?)<\/hp:tr>/g)) {
    const cells = [...tr[1].matchAll(/<hp:tc\b[^>]*borderFillIDRef="(\d+)"[^>]*>([\s\S]*?)<\/hp:tc>/g)];
    if (!cells.length) continue;
    if (emptyId === null) { emptyId = cells[0][1]; continue; } // 첫 행 = 헤더 행, 전부 빈칸 id
    const labelMatch = cells[0][2].match(/<hp:t>([^<]*)<\/hp:t>/);
    const label = labelMatch ? labelMatch[1] : "";
    const filledIdx = [];
    cells.forEach((c, i) => { if (i > 0 && c[1] !== emptyId) filledIdx.push(i); });
    if (!filledIdx.length) continue;
    lines.push(`${label} : ${Math.min(...filledIdx)}~${Math.max(...filledIdx)}개월`);
  }
  return lines;
}

async function extractReadableText(hwpxBuf) {
  const zip = await JSZip.loadAsync(hwpxBuf);
  const sectionNames = Object.keys(zip.files)
    .filter((n) => /^Contents\/section\d+\.xml$/i.test(n))
    .sort();
  const paragraphs = [];
  for (const name of sectionNames) {
    let xml = await zip.file(name).async("string");
    // 표 안에도 <hp:p>가 중첩돼 있어서, 아래 문단 추출 정규식(비탐욕적 매치)이 표 셀의 닫는
    // 태그에서 먼저 멈춰버려 문단이 깨진다 — 문단 추출 전에 표를 통째로 "요약 문단 하나"로
    // 바꿔치기해서 이 문제를 피한다. 표가 아예 없는(대부분의) 바구니는 이 치환이 아무 일도
    // 하지 않으니 기존 동작 그대로다.
    const tableSummaries = [];
    xml = xml.replace(/<hp:tbl\b[^>]*>[\s\S]*?<\/hp:tbl>/g, (m) => {
      tableSummaries.push(summarizeScheduleTable(m));
      return `<hp:t>@@TABLE_SUMMARY_${tableSummaries.length - 1}@@</hp:t>`;
    });
    // hwpx 문단(<hp:p>) 하나가 서식 차이(굵게, {{토큰}} 치환 등)로 여러 <hp:run>/<hp:t>로
    // 쪼개져 있는 경우가 흔하다 — 예: "가. 과업의 규모 : " 런 하나 + "{{면적}}" 치환 결과 런
    // 하나. 과거엔 <hp:t>마다 줄바꿈을 넣어서 같은 문단인데도 화면에서 줄이 갈라져 보였다
    // (2026-12-20). 문단 단위로 런을 모두 이어붙인 뒤 문단 사이에만 줄바꿈을 넣는다.
    for (const p of xml.matchAll(/<hp:p\b[^>]*>([\s\S]*?)<\/hp:p>/g)) {
      let text = "";
      for (const t of p[1].matchAll(/<hp:t>([^<]*)<\/hp:t>/g)) text += t[1];
      const tm = text.match(/^@@TABLE_SUMMARY_(\d+)@@$/);
      if (tm) paragraphs.push(...tableSummaries[Number(tm[1])]);
      else paragraphs.push(text);
    }
  }
  return paragraphs.join("\n");
}

// ── 과업지시서 미리보기 단계: 사용자 자유 텍스트 요청부터 "뭘 원하는 건지" 분류 ──────────
// 내역서 초안 단계의 interpretAdjustmentRequest와 같은 패턴(2026-12-19 신설). 이 단계에서
// 시스템이 실제로 할 수 있는 행동은 4가지뿐이다 — 조항 추가(add_clause) / 이 화면에서는 반영 못하는
// 계산값 변경 안내(calc_change) / 지금까지 반영된 내용 확인(status_check) / 단순 질문 답변
// (question). 분류 자체는 좁은 키워드 매칭이 아니라 AI가 문장을 이해해서 넷 중 하나로 판단하게
// 하고(사용자가 뭐라고 표현하든 결국 이 4가지 중 하나로 귀결될 수밖에 없다는 점에 착안), 정말
// 판단이 안 서는 경우에만 clarify로 되묻는다 — "내가 말한 거 반영했지?" 같은 조항도 질문도 아닌
// 말이 draftAdditionalDirectiveClauses로 그대로 강제투입돼 어색한 에러만 뜨던 문제를 해결.
exports.interpretDirectiveRequest = onCall(
  { secrets: [ONEPORT_API_KEY], memory: "256MiB", timeoutSeconds: 30 },
  async (request) => {
    const uid = request.auth && request.auth.uid;
    if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

    const data = request.data || {};
    const 사용자요청 = String(data.사용자요청 || "").trim();
    if (!사용자요청) throw new HttpsError("invalid-argument", "요청 내용을 입력해주세요.");
    if (사용자요청.length > 500) {
      throw new HttpsError("invalid-argument", "요청이 너무 길어요(500자 이내로 줄여주세요).");
    }
    const 서비스타입 = data.서비스타입 === "traffic" ? "traffic" : "environment";
    // 바구니가 20여 개로 늘면서 "traffic이냐 아니냐" 이분법으로는 AI 프롬프트에 들어갈 서비스명을
    // 정확히 못 박는다(2026-12-20) — 클라이언트가 SERVICES[key].label을 그대로 보내주면 그걸
    // 쓰고, 혹시 안 보내는 옛 호출이 남아있어도 기존 이분법으로 자연스럽게 대체된다.
    const 서비스명 = String(data.서비스명 || "").trim().slice(0, 60) ||
      (서비스타입 === "traffic" ? "교통영향평가" : "소규모 환경영향평가");
    const 기존항목 = Array.isArray(data.기존항목)
      ? data.기존항목.map((v) => String(v)).filter(Boolean).slice(0, 30)
      : [];

    const OpenAI = require("openai");
    const openai = new OpenAI({ apiKey: ONEPORT_API_KEY.value(), baseURL: ONEPORT_BASE_URL });

    const completion = await openai.chat.completions.create({
      model: "claude-haiku-5-5",
      response_format: { type: "json_object" },
      messages: [
        {
          role: "system",
          content:
            `너는 '용역청사진'이라는 ${서비스명} 용역 과업지시서 작성 서비스에서, 사용자가 완성된 과업지시서 ` +
            "초안을 오른쪽 화면으로 보며 자유롭게 하는 말을 해석하는 역할이다. 지금 단계에서 시스템이 할 수 " +
            "있는 행동은 아래 5가지뿐이다 — 사용자가 어떤 표현을 쓰든 결국 이 중 하나에 해당한다는 전제로, " +
            "조금이라도 해석의 여지가 있으면 적극적으로 그 중 하나를 골라라. 정말 아무 단서도 없을 때만 " +
            "마지막 선택지(clarify)를 써라.\n\n" +
            "1. add_clause — 과업지시서에 지금 없는 새로운 내용·조건·조항을 추가해달라는 요청(예: \"중간보고를 " +
            '한 번 더 넣어주세요\", \"자문위원회 운영 조항도 넣어주세요\"). {"action":"add_clause"}\n' +
            "2. edit_paragraph — 새로 추가하는 게 아니라 과업지시서 본문에 이미 있는 특정 문구·조건을 콕 " +
            "집어서 바꿔달라는 요청(예: \"착수 기한을 7일에서 10일로 늘려주세요\", \"보고 주기를 월 1회로 " +
            '바꿔주세요\"). {"action":"edit_paragraph"}\n' +
            "3. calc_change — 조항 추가·수정이 아니라 면적·등급·보정계수·공사성격처럼 \"산출내역서 계산 자체\"를 " +
            "바꿔달라는 요청(예: \"면적을 500제곱미터 늘려주세요\", \"도시지역으로 바꿔주세요\") — 이 화면에서는 " +
            '계산을 다시 할 수 없다. {"action":"calc_change"}\n' +
            "4. status_check — 지금까지 자신이 요청한 내용이 제대로 반영됐는지, 또는 지금 과업지시서에 " +
            '뭐가 들어있는지 확인하려는 말(예: \"내가 말한 거 반영했지?\", \"지금까지 뭐 추가됐어?\"). ' +
            '{"action":"status_check"}\n' +
            "5. question — 수정·확인 요청이 아니라 단순히 궁금해서 묻는 질문(예: \"이 조항이 왜 필요해?\"). " +
            '{"action":"question"}\n' +
            '6. clarify — 위 다섯 가지 중 정말 어디에도 해당 안 되는 경우에만. {"action":"clarify","message":"짧고 자연스럽게 되물을 한 문장"}',
        },
        {
          role: "user",
          content:
            `지금까지 사용자가 추가 요청해서 반영된 조항:\n${기존항목.length ? 기존항목.map((v) => `- ${v}`).join("\n") : "(아직 없음)"}` +
            `\n\n사용자의 말:\n${사용자요청}`,
        },
      ],
    });

    let parsed;
    try {
      parsed = JSON.parse(completion.choices[0].message.content || "{}");
    } catch {
      parsed = {};
    }
    const VALID_ACTIONS = ["add_clause", "edit_paragraph", "calc_change", "status_check", "question", "clarify"];
    if (!VALID_ACTIONS.includes(parsed.action)) {
      parsed = { action: "clarify", message: "어떤 걸 도와드리면 될지 다시 한 번 말씀해주실래요?" };
    }
    return { result: parsed };
  }
);

// ── 과업지시서: 사용자 자유 텍스트 요청 → 추가 조항 초안 생성 ──────────────────
// 품셈이 정해주는 표준 과업내용은 {{토큰}} 치환만으로 채우고(결정적 로직, AI 없음), "발주기관에서
// 이런 조건을 추가해달라고 했어" 같은 자유 서술형 요청만 AI가 해석해서 조항 문구로 바꿔준다 — 숫자
// 산정에는 AI를 절대 개입시키지 않는다는 원칙(§ 산정 로직)은 그대로 유지. 또한 여기서 만든 조항은
// 바로 문서에 꽂히지 않고 클라이언트가 사용자에게 먼저 보여주고 확인받은 뒤에만 generate 호출에 실려
// 들어간다 — 발주기관 공문서 성격상 AI 해석을 사용자 확인 없이 그대로 반영하면 안 되기 때문.
exports.draftAdditionalDirectiveClauses = onCall(
  { secrets: [ONEPORT_API_KEY], memory: "256MiB", timeoutSeconds: 30 },
  async (request) => {
    const uid = request.auth && request.auth.uid;
    if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

    const data = request.data || {};
    const 서비스타입 = data.서비스타입 === "traffic" ? "traffic" : "environment";
    const 서비스명 = String(data.서비스명 || "").trim().slice(0, 60) ||
      (서비스타입 === "traffic" ? "교통영향평가" : "소규모 환경영향평가");
    const 기존항목 = Array.isArray(data.기존항목) ? data.기존항목.map((v) => String(v)).filter(Boolean) : [];
    const 사용자요청 = String(data.사용자요청 || "").trim();
    if (!사용자요청) {
      throw new HttpsError("invalid-argument", "추가하고 싶은 요구사항을 입력해주세요.");
    }
    if (사용자요청.length > 2000) {
      throw new HttpsError("invalid-argument", "요구사항이 너무 길어요(2000자 이내로 줄여주세요).");
    }

    const OpenAI = require("openai");
    const openai = new OpenAI({ apiKey: ONEPORT_API_KEY.value(), baseURL: ONEPORT_BASE_URL });

    const 기존항목설명 = 기존항목.length
      ? `이미 품셈 기준으로 과업지시서에 포함된 항목:\n${기존항목.map((v) => `- ${v}`).join("\n")}`
      : "품셈 기준 항목은 별도로 이미 들어가 있음.";

    const completion = await openai.chat.completions.create({
      model: "claude-haiku-5-5",
      response_format: { type: "json_object" },
      messages: [
        {
          role: "system",
          content:
            `너는 ${서비스명} 용역 과업지시서를 작성하는 공무원 보조 도구다. ` +
            "사용자가 자유 서술형으로 말한 추가 요구사항을 과업지시서에 들어갈 공문서체 조항 문구로 바꿔라. " +
            "규칙: (1) 이미 품셈 기준으로 들어간 항목과 중복되는 내용은 만들지 말 것. " +
            "(2) 사용자가 말하지 않은 내용을 지어내지 말 것 — 애매하면 사용자가 말한 범위 안에서만 구체화할 것. " +
            "(3) 각 항목은 한 문장의 완결된 공문서체 문장으로 끝낼 것(번호나 불릿 기호는 붙이지 말 것 — 문서에 넣을 때 따로 붙인다). " +
            "(4) 최대 10개까지만 생성. " +
            '응답은 반드시 {"items": ["문장1", "문장2", ...]} 형태의 JSON으로만 답하라.',
        },
        { role: "user", content: `${기존항목설명}\n\n사용자 요청:\n${사용자요청}` },
      ],
    });

    let parsed;
    try {
      parsed = JSON.parse(completion.choices[0].message.content);
    } catch {
      throw new HttpsError("internal", "AI 응답을 해석하지 못했어요. 다시 시도해주세요.");
    }
    const items = Array.isArray(parsed.items)
      ? parsed.items.map((v) => String(v).trim()).filter(Boolean).slice(0, 10)
      : [];
    if (!items.length) {
      throw new HttpsError("internal", "AI가 조항을 만들어내지 못했어요. 요청을 조금 더 구체적으로 적어주시겠어요?");
    }
    return { items };
  }
);

// ── 과업지시서: 본문 문단 "콕 집어 수정" — draftAdditionalDirectiveClauses(새로 추가)와
// 다른 축이다. 템플릿에서 "편집 가능한 문단"(표 안쪽 제외) 목록을 번호 매겨 통째로 AI에게 주고,
// 사용자 요청과 가장 관련 있는 문단 하나를 고르게 한 뒤, "원문에서 요청한 부분만 바꾸고 나머지
// 문구는 그대로 유지한" 전체 문단 텍스트를 받는다(2026-12-19, 사용자 지시: 전체를 새로 쓰면
// AI가 의도치 않게 다른 표현까지 바꿀 수 있어 위험 — 최소 수정만 하도록 강제). 여기서 만든
// 결과도 조항 추가와 마찬가지로 클라이언트가 사용자에게 수정 전/후를 먼저 보여주고 확인받은
// 뒤에만 generate 호출에 실려 들어간다.
// 바구니(SERVICES 키) → 실제 serviceBlueprint 폴더명 + (있다면) 입력값에서 템플릿 variant를
// 뽑아내는 검증함수. 환경·교통은 템플릿이 directive.hwpx 하나뿐이라 변환 없이 바로 쓰지만,
// 나머지 바구니는 폴더명이 SERVICES 키와 다르거나(post_eia→postEnvironmentalMonitoring 등)
// 설계 단계별로 템플릿 파일이 여러 개라(basic/detail/...), 실제 generate/preview 함수가 쓰는
// 것과 같은 assert*Input을 그대로 재사용해 variant를 구해야 사용자가 실제로 받을 문서와
// 문단 번호가 어긋나지 않는다(2026-12-20, buildDirective 공용화 작업의 일부).
const DIRECTIVE_TEMPLATE_RESOLVERS = {
  environment: { folder: "environment" },
  traffic: { folder: "traffic" },
  pipecleaning: { folder: "pipecleaning" },
  post_eia: { folder: "postEnvironmentalMonitoring", assert: (d) => assertPostEiaInput(d) },
  design_safety_review: { folder: "designSafetyReview", assert: (d) => assertDfsInput(d) },
  waterworks: { folder: "waterworks", assert: (d) => assertWaterworksInput(d) },
  simpleSewage: { folder: "simpleSewage", assert: (d) => assertSimpleSewageInput(d) },
  treatmentFacility: { folder: "treatmentFacility", assert: (d) => assertTreatmentFacilityInput(d) },
  sewerPipe: { folder: "sewerPipe", assert: (d) => assertSewerPipeInput(d) },
  leakDetection: { folder: "leakDetection" },
  valveInspection: { folder: "valveInspection" },
  networkMapping: { folder: "networkMapping" },
  blockSystemPlanning: { folder: "blockSystemPlanning" },
  road: { folder: "road", assert: (d) => assertRoadInput(d) },
  railway: { folder: "railway", assert: (d) => assertRailwayInput(d) },
  railwayTrack: { folder: "railwayTrack", assert: (d) => assertRailwayTrackInput(d) },
  port: { folder: "port", assert: (d) => assertPortInput(d) },
  river: { folder: "river", assert: (d) => assertRiverInput(d) },
  dam: { folder: "dam", assert: (d) => assertDamInput(d) },
  landscape: { folder: "landscape", assert: (d) => assertLandscapeInput(d) },
  ruralRestructuringBasic: { folder: "ruralRestructuring", assert: (d) => assertRuralRestructuringInput(d, "basic") },
  ruralRestructuringImplementation: { folder: "ruralRestructuring", assert: (d) => assertRuralRestructuringInput(d, "implementation") },
  infoCommSupervisionGeneral: { folder: "infoCommSupervision", assert: (d) => assertInfoCommSupervisionInput(d, "general") },
  infoCommSupervisionApartment: { folder: "infoCommSupervision", assert: (d) => assertInfoCommSupervisionInput(d, "apartment") },
  ruralMaintenance: { folder: "ruralMaintenance", assert: (d) => assertRuralMaintenanceInput(d) },
  mountainHazardReview: { folder: "mountainHazardReview", assert: (d) => assertMountainHazardReviewInput(d) },
  smartGreenIndustrialComplex: { folder: "smartGreenIndustrialComplex" },
  electricalEngineeringDiagnosis: { folder: "electricalEngineering", assert: (d) => assertElectricalEngineeringInput(d, "diagnosis") },
  electricalEngineeringSystemAnalysis: { folder: "electricalEngineering", assert: (d) => assertElectricalEngineeringInput(d, "systemAnalysis") },
  railwayDiagnosisSignalDiagnosis: { folder: "railwayDiagnosisSignal", assert: (d) => assertRailwayDiagnosisSignalInput(d, "diagnosis") },
  railwayDiagnosisSignalPerformance: { folder: "railwayDiagnosisSignal", assert: (d) => assertRailwayDiagnosisSignalInput(d, "performance") },
  railwayDiagnosisPowerDiagnosis: { folder: "railwayDiagnosisPower", assert: (d) => assertRailwayDiagnosisPowerInput(d, "diagnosis") },
  railwayDiagnosisPowerPerformance: { folder: "railwayDiagnosisPower", assert: (d) => assertRailwayDiagnosisPowerInput(d, "performance") },
  railwayDiagnosisCommDiagnosis: { folder: "railwayDiagnosisComm", assert: (d) => assertRailwayDiagnosisCommInput(d, "diagnosis") },
  railwayDiagnosisCommPerformance: { folder: "railwayDiagnosisComm", assert: (d) => assertRailwayDiagnosisCommInput(d, "performance") },
};

exports.draftParagraphEdit = onCall(
  { secrets: [ONEPORT_API_KEY], memory: "256MiB", timeoutSeconds: 30 },
  async (request) => {
    const uid = request.auth && request.auth.uid;
    if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

    const data = request.data || {};
    const 사용자요청 = String(data.사용자요청 || "").trim();
    if (!사용자요청) throw new HttpsError("invalid-argument", "수정하고 싶은 내용을 입력해주세요.");
    if (사용자요청.length > 500) {
      throw new HttpsError("invalid-argument", "요청이 너무 길어요(500자 이내로 줄여주세요).");
    }
    const resolver = DIRECTIVE_TEMPLATE_RESOLVERS[data.서비스타입] || DIRECTIVE_TEMPLATE_RESOLVERS.environment;

    // 어떤 이유로든(필수 입력값 누락 등) variant를 못 구해도 문단 수정은 "있으면 좋은" 보조
    // 기능이라 — 과업지시서 자체는 이미 받은 그대로 안전하므로 — 에러 대신 조용히 찾지 못한
    // 것으로 처리한다(기존 "index:-1 → found:false" 설계와 같은 원칙).
    let variant = null;
    if (resolver.assert) {
      try {
        variant = resolver.assert(data).variant || null;
      } catch {
        return { found: false };
      }
    }
    const templateFileName = `${variant || "directive"}.hwpx`;
    const templatePath = path.join(__dirname, "serviceBlueprint", resolver.folder, "templates", templateFileName);
    let paragraphTexts;
    try {
      const zip = await JSZip.loadAsync(fs.readFileSync(templatePath));
      const sectionNames = Object.keys(zip.files).filter((n) => /^Contents\/section\d+\.xml$/i.test(n));
      // sectionNames가 1개뿐인 템플릿이 대부분이라 여러 섹션에 걸친 번호 꼬임 걱정은 없지만,
      // 혹시 템플릿이 여러 섹션으로 늘어나도 안전하도록 순서대로 이어붙인다.
      paragraphTexts = [];
      for (const name of sectionNames) {
        const xml = await zip.file(name).async("string");
        paragraphTexts = paragraphTexts.concat(extractEditableParagraphs(xml).map((p) => p.text));
      }
    } catch {
      return { found: false };
    }
    if (!paragraphTexts.length) return { found: false };

    const 문단목록 = paragraphTexts.map((t, i) => `[${i}] ${t}`).join("\n");

    const OpenAI = require("openai");
    const openai = new OpenAI({ apiKey: ONEPORT_API_KEY.value(), baseURL: ONEPORT_BASE_URL });

    const completion = await openai.chat.completions.create({
      model: "claude-haiku-5-5",
      response_format: { type: "json_object" },
      messages: [
        {
          role: "system",
          content:
            "너는 과업지시서 본문에서 사용자가 지목한 문단을 찾아 고치는 역할이다. 아래 번호가 매겨진 " +
            "문단 목록 중, 사용자 요청과 가장 관련 있는 문단을 하나 골라라. 반드시 지켜야 할 규칙: " +
            "원래 문단 문장에서 사용자가 요청한 부분만 정확히 반영하고, 나머지 문구·어순·조사는 토씨 " +
            "하나도 바꾸지 말고 원문 그대로 유지해라 — 전체를 새로 쓰지 말고 '최소 수정'만 해라. " +
            "어느 문단을 말하는 건지 확신이 안 서면 index를 -1로 답해라.\n\n" +
            '응답은 반드시 {"index": 숫자, "revisedText": "수정된 문단 전체 텍스트"} 형태의 JSON으로만 ' +
            '답하라(확신이 없으면 {"index": -1}만 보내도 된다).',
        },
        { role: "user", content: `문단 목록:\n${문단목록}\n\n사용자 요청:\n${사용자요청}` },
      ],
    });

    let parsed;
    try {
      parsed = JSON.parse(completion.choices[0].message.content || "{}");
    } catch {
      parsed = {};
    }
    const index = Number(parsed.index);
    const revisedText = String(parsed.revisedText || "").trim();
    if (!Number.isInteger(index) || index < 0 || index >= paragraphTexts.length || !revisedText) {
      return { found: false };
    }
    return { found: true, index, originalText: paragraphTexts[index], revisedText };
  }
);

// ── 질문 설명(Q&A) — 대화 중 버튼/선택지로 답해야 하는 질문이 뭘 묻는지 몰라서 사용자가
// "이게 뭔데?" 식으로 되물을 때, 지금 화면에 뜬 질문 맥락을 참고자료로 주고 AI가 쉬운 말로
// 설명해준다. 숫자·금액 산정에는 전혀 관여하지 않는 순수 설명 기능이라(§ 산정 로직은 AI 없이
// 결정적으로만 계산한다는 원칙과 무관), 사용자가 "AI 일반 지식으로 자유롭게 설명"해도 된다고
// 확인함(2026-12-04) — draftAdditionalDirectiveClauses와 같은 모델(claude-haiku-5-5)을 그대로 재사용.
exports.explainTerm = onCall(
  { secrets: [ONEPORT_API_KEY], memory: "256MiB", timeoutSeconds: 30 },
  async (request) => {
    const uid = request.auth && request.auth.uid;
    if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

    const data = request.data || {};
    const 현재맥락 = String(data.현재맥락 || "").trim().slice(0, 1000);
    const 사용자질문 = String(data.사용자질문 || "").trim();
    if (!사용자질문) {
      throw new HttpsError("invalid-argument", "궁금한 점을 입력해주세요.");
    }
    if (사용자질문.length > 500) {
      throw new HttpsError("invalid-argument", "질문이 너무 길어요(500자 이내로 줄여주세요).");
    }

    const OpenAI = require("openai");
    const openai = new OpenAI({ apiKey: ONEPORT_API_KEY.value(), baseURL: ONEPORT_BASE_URL });

    const completion = await openai.chat.completions.create({
      model: "claude-haiku-5-5",
      messages: [
        {
          role: "system",
          content:
            "너는 '용역청사진'이라는 엔지니어링 용역 산출내역서·과업지시서 작성 도우미 서비스의 상담원이다. " +
            "사용자는 지금 화면에 뜬 질문(과 그 옆의 근거 설명)을 보고 있는데, 그 내용이 더 궁금해서 " +
            "되물어보는 중이다.\n\n" +
            "답변 원칙(우선순위 순):\n" +
            "1. 아래 \"지금 화면에 뜬 내용\"에 이미 품셈·법령 근거가 적혀 있다면, 그 숫자·조건·배율을 " +
            "반드시 그대로 활용해서 구체적으로 답해라. 네 멋대로 다른 숫자나 조건으로 바꿔 말하지 마라.\n" +
            "2. \"지금 화면에 뜬 내용\"이 질문에 직접 답하지 못하는 부분만, 너의 일반적인 엔지니어링/행정 " +
            "지식으로 보충 설명해라 — 이때는 \"(참고로, 일반적으로는~)\" 식으로 품셈 근거와 구분해서 말해라.\n" +
            "3. 법령 조문 번호·정확한 금액처럼 네가 확신할 수 없는 세부사항만 \"정확한 건 관련 법령이나 " +
            "발주기관에 확인해보시는 게 좋아요\"라고 안내해라 — 이미 화면에 적힌 근거를 다시 설명하면서 " +
            "이 말로 얼버무리지는 마라.\n\n" +
            "분량 제한은 없다 — 두루뭉술하게 짧게 끝내지 말고, 필요한 만큼 구체적으로 설명하되 군더더기 " +
            "없이 써라. 쉬운 말로, 친절한 말투를 유지해라.",
        },
        { role: "user", content: `지금 화면에 뜬 내용:\n${현재맥락}\n\n사용자 질문:\n${사용자질문}` },
      ],
    });

    const answer = (completion.choices[0].message.content || "").trim();
    if (!answer) {
      throw new HttpsError("internal", "설명을 만들어내지 못했어요. 다시 시도해주세요.");
    }
    return { answer };
  }
);

// ── 이용권(사용 횟수) + 추천 적립 ──────────────────────────────────────────
// 가입 시 5회를 공짜로 주고, 추천 1건이 확정될 때마다 추천인에게 3회씩 더 준다(상한 없음 —
// 지금은 수익보다 사용자 확산이 우선이라는 방침, 2026-12-10). 생성(generate*Documents) 쪽
// 소진은 Firestore 트랜잭션으로 막아서, 브라우저 콘솔로 숫자를 조작해도 서버가 다시 깎는다.
const USERS_COLLECTION = "users";
const DEFAULT_GENERATIONS = 5;
const REFERRAL_BONUS = 3;

function randomReferralCode() {
  const chars = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789"; // 0/O, 1/I처럼 헷갈리는 글자는 제외
  let s = "";
  for (let i = 0; i < 6; i++) s += chars[Math.floor(Math.random() * chars.length)];
  return `WB-${s}`;
}

// generate*Documents 맨 앞에서 호출 — 남은 이용권이 없으면 여기서 막는다.
async function consumeGeneration(uid) {
  const db = admin.firestore();
  const ref = db.collection(USERS_COLLECTION).doc(uid);
  await db.runTransaction(async (tx) => {
    const snap = await tx.get(ref);
    const remaining = snap.exists ? Number(snap.data().generationsRemaining) || 0 : 0;
    if (!snap.exists || remaining <= 0) {
      throw new HttpsError(
        "resource-exhausted",
        "이용권을 모두 사용했어요. 친구를 추천하면 3회씩 더 받을 수 있어요(계정 설정 탭에서 추천 링크를 확인해보세요)."
      );
    }
    tx.update(ref, { generationsRemaining: remaining - 1 });
  });
}

// 로그인/가입 직후마다 호출(존재하면 아무것도 안 바꾸고 그대로 반환 — 멱등). 가입 시점에만
// refCode(추천 링크의 ?ref=값)를 pendingReferralCode로 잠깐 저장해두고, 실제 적립은
// confirmReferral에서 사용자가 버튼을 눌러야 일어난다.
exports.ensureUserProfile = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");
  const email = (request.auth.token && request.auth.token.email) || "";
  const refCode = String((request.data || {}).refCode || "").trim().toUpperCase() || null;

  const db = admin.firestore();
  const ref = db.collection(USERS_COLLECTION).doc(uid);

  const profile = await db.runTransaction(async (tx) => {
    const snap = await tx.get(ref);
    if (snap.exists) return snap.data();

    let code = randomReferralCode();
    const dupe = await db.collection(USERS_COLLECTION).where("referralCode", "==", code).limit(1).get();
    if (!dupe.empty) code = randomReferralCode() + Math.floor(Math.random() * 10);

    // 자기 자신을 추천한 경우 막는 건 여기서 할 수 없다(방금 만든 code와 비교해봐야
    // 의미가 없음 — 둘 다 무작위라 거의 항상 다름) — 실제 자기추천 차단은 confirmReferral이
    // "코드 주인의 uid === 확인하는 사람의 uid"로 검증한다(2026-12-11, 코드 리뷰에서
    // 여기 있던 무의미한 비교를 제거함).
    const pendingReferralCode = refCode || null;
    const data = {
      email,
      generationsRemaining: DEFAULT_GENERATIONS,
      generationsEarnedTotal: DEFAULT_GENERATIONS,
      referralCode: code,
      referredByUid: null,
      referralConfirmedAt: null,
      pendingReferralCode,
      referralDeclined: false,
      unseenReferralBonus: 0,
      createdAt: admin.firestore.FieldValue.serverTimestamp(),
    };
    tx.set(ref, data);
    return data;
  });

  return { profile };
});

exports.getMyProfile = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");
  const snap = await admin.firestore().collection(USERS_COLLECTION).doc(uid).get();
  if (!snap.exists) throw new HttpsError("not-found", "계정 정보를 찾을 수 없어요. 새로고침 후 다시 시도해주세요.");
  return { profile: snap.data() };
});

// 피추천인이 "확인" 버튼을 눌렀을 때만 호출됨 — 추천인에게 +3, 피추천인은 한 번만 확정 가능
// (referralConfirmedAt이 이미 있으면 다시 호출돼도 중복 적립 안 되게 조용히 멈춤).
exports.confirmReferral = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const db = admin.firestore();
  const myRef = db.collection(USERS_COLLECTION).doc(uid);

  return db.runTransaction(async (tx) => {
    const mySnap = await tx.get(myRef);
    if (!mySnap.exists) throw new HttpsError("not-found", "계정 정보를 찾을 수 없어요.");
    const me = mySnap.data();
    if (me.referralConfirmedAt) return { already: true };
    const code = me.pendingReferralCode;
    if (!code) throw new HttpsError("failed-precondition", "확인할 추천이 없어요.");

    // referralCode→uid 조회 자체는 코드가 바뀌지 않으니 트랜잭션 밖에서 해도 되지만, 그 문서의
    // generationsRemaining 등 "바뀌는 값"은 반드시 tx.get으로 읽어야 한다 — 그래야 두 명이
    // 동시에 같은 추천인을 확인해도(동시에 여러 친구가 가입 확인) Firestore가 충돌을 감지해서
    // 재시도하고, 나중 쓰기가 먼저 쓰기를 덮어써 적립이 누락되는 일이 없다(2026-12-11, 코드
    // 리뷰에서 발견 — 기존엔 found.docs[0].data()로 비-트랜잭션 스냅샷을 그대로 썼었음).
    const found = await db.collection(USERS_COLLECTION).where("referralCode", "==", code).limit(1).get();
    if (found.empty || found.docs[0].id === uid) {
      tx.update(myRef, { pendingReferralCode: null });
      throw new HttpsError("failed-precondition", "유효하지 않은 추천 코드예요.");
    }
    const referrerRef = found.docs[0].ref;
    const referrerSnap = await tx.get(referrerRef);
    const referrer = referrerSnap.data();

    tx.update(referrerRef, {
      generationsRemaining: (Number(referrer.generationsRemaining) || 0) + REFERRAL_BONUS,
      generationsEarnedTotal: (Number(referrer.generationsEarnedTotal) || 0) + REFERRAL_BONUS,
      unseenReferralBonus: (Number(referrer.unseenReferralBonus) || 0) + 1,
    });
    tx.update(myRef, {
      referredByUid: referrerRef.id,
      referralConfirmedAt: admin.firestore.FieldValue.serverTimestamp(),
      pendingReferralCode: null,
    });
    return { already: false, bonus: REFERRAL_BONUS };
  });
});

exports.declineReferral = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");
  await admin.firestore().collection(USERS_COLLECTION).doc(uid).update({
    pendingReferralCode: null,
    referralDeclined: true,
  });
  return { ok: true };
});

// 추천인이 "친구가 추천을 확인해서 이용권을 받았다"는 알림을 한 번 본 뒤 호출 — 다음 방문에
// 똑같은 알림이 또 뜨지 않게 한다.
exports.acknowledgeReferralBonus = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");
  await admin.firestore().collection(USERS_COLLECTION).doc(uid).update({ unseenReferralBonus: 0 });
  return { ok: true };
});

// ── 자연어로 "어떤 용역인지" 추천 ────────────────────────────────────────────
// 바구니가 계속 늘어나면 버튼을 쭉 나열하는 방식은 감당이 안 돼서, 사용자가 짧은 설명이든
// 발주기관 지침 문서 전체든 자유롭게 던지면 그 안에서 가장 가까운 품셈 후보를 골라준다.
// 후보 목록은 클라이언트(chat.html의 SERVICES)가 그대로 넘겨준다 — 품셈이 늘어나도 여기
// 함수는 안 건드려도 되게.
exports.classifyServiceRequest = onCall(
  { secrets: [ONEPORT_API_KEY], memory: "256MiB", timeoutSeconds: 30 },
  async (request) => {
    const uid = request.auth && request.auth.uid;
    if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

    const data = request.data || {};
    const 설명 = String(data.설명 || "").trim();
    if (!설명) throw new HttpsError("invalid-argument", "어떤 용역인지 설명해주세요.");
    if (설명.length > 8000) {
      throw new HttpsError("invalid-argument", "설명이 너무 길어요(8000자 이내로 줄여주세요).");
    }

    const 후보 = Array.isArray(data.후보) ? data.후보 : [];
    const 정제후보 = 후보
      .map((c) => ({
        key: String((c && c.key) || "").trim(),
        label: String((c && c.label) || "").trim(),
        설명: String((c && c.설명) || "").trim(),
      }))
      .filter((c) => c.key && c.label)
      .slice(0, 30);
    if (!정제후보.length) {
      throw new HttpsError("invalid-argument", "비교할 품셈 목록이 없어요.");
    }

    const OpenAI = require("openai");
    const openai = new OpenAI({ apiKey: ONEPORT_API_KEY.value(), baseURL: ONEPORT_BASE_URL });

    const 후보설명 = 정제후보
      .map((c) => `- key: "${c.key}" / 이름: ${c.label}${c.설명 ? ` / 설명: ${c.설명}` : ""}`)
      .join("\n");

    const completion = await openai.chat.completions.create({
      model: "claude-haiku-5-5",
      response_format: { type: "json_object" },
      messages: [
        {
          role: "system",
          content:
            "너는 '용역청사진'이라는 엔지니어링 용역 산출내역서 작성 서비스의 상담원이다. " +
            "사용자가 어떤 용역을 하려는지 자유롭게 설명하거나(짧은 한두 문장일 수도 있고, 발주기관 " +
            "공고문·지침 문서 전체일 수도 있다), 그 내용을 보고 아래 '후보 목록' 중 어느 품셈에 해당하는지 " +
            "골라야 한다.\n\n후보 목록:\n" +
            후보설명 +
            "\n\n규칙:\n" +
            "1. 반드시 후보 목록에 있는 key만 써라 — 목록에 없는 key를 지어내지 마라.\n" +
            "2. confidence는 0~1 사이 숫자로, 애매하면 낮게 줘라.\n" +
            "3. 해당할 만한 후보가 전혀 없으면 candidates를 빈 배열로 반환해라 — 억지로 끼워 맞추지 마라.\n" +
            "4. 최대 3개까지만, confidence 높은 순으로 반환해라.\n" +
            '5. 응답은 반드시 {"candidates":[{"key":"...","confidence":0.0,"reason":"한 줄 이유"}]} 형태의 JSON으로만 답하라.',
        },
        { role: "user", content: 설명 },
      ],
    });

    let parsed;
    try {
      parsed = JSON.parse(completion.choices[0].message.content);
    } catch {
      throw new HttpsError("internal", "AI 응답을 해석하지 못했어요. 다시 시도해주세요.");
    }

    const 허용키 = new Set(정제후보.map((c) => c.key));
    const candidates = Array.isArray(parsed.candidates)
      ? parsed.candidates
          .map((c) => ({
            key: String((c && c.key) || ""),
            confidence: Math.max(0, Math.min(1, Number(c && c.confidence) || 0)),
            reason: String((c && c.reason) || "").trim().slice(0, 200),
          }))
          .filter((c) => 허용키.has(c.key))
          .slice(0, 3)
      : [];

    return { candidates };
  }
);

// 과업지시서(hwpx) 본문에 "추가 요구사항" 조항을 끼워넣을 때 쓰는 문단 XML 조각.
// 기존 문단을 그대로 복제하는 방식이다 — 원본 .hwpx가 문단마다 paraPrIDRef(문단서식)·charPrIDRef
// (글자서식)를 id="0"으로 공유하고 있어서(한글 프로그램이 내보낸 그대로), 같은 서식 참조값을 쓰는
// 새 문단을 끼워넣어도 문서가 깨지지 않는다 — 확인된 사실(2026-11-17, 템플릿 XML 직접 열어 검증).
function hwpxBodyParagraph({ paraPrIDRef, styleIDRef, charPrIDRef, text }) {
  return `<hp:p id="0" paraPrIDRef="${paraPrIDRef}" styleIDRef="${styleIDRef}" pageBreak="0" columnBreak="0" merged="0">` +
    `<hp:run charPrIDRef="${charPrIDRef}"><hp:t>${escapeXml(text)}</hp:t></hp:run></hp:p>`;
}

// 클라이언트가 보내는 추가 조항 목록 — 사용자가 draftAdditionalDirectiveClauses 결과를 확인하고
// "이대로 반영해주세요"를 누른 뒤 넘어오는 값이라, 여기서는 형태만 다시 검증한다(방어적 검증).
function sanitizeExtraClauses(raw) {
  if (!Array.isArray(raw)) return [];
  return raw.map((v) => String(v).trim()).filter(Boolean).slice(0, 10).map((v) => v.slice(0, 300));
}

// ── 과업지시서 본문 "문단 단위 수정" 공용 헬퍼(2026-12-19) ──────────────────────
// "추가 조항"(끝에 덧붙이기)과 별개로, 사용자가 본문에 이미 있는 문구를 구체적으로 바꿔달라고
// 하면 그 문단 자체를 교체한다. hp:p 하나를 "편집 가능한 문단" 한 단위로 본다 — 사람이 읽는
// 한 문장이 여러 hp:run(서식 조각)으로 쪼개져 있어서 문자열 단위 치환은 위험하지만, 문단
// 전체(hp:p 블록) 단위 교체는 안전하게 할 수 있다. 표(hp:tbl) 안에 들어있는 문단은 제외한다 —
// 표 셀 구조까지 건드리는 건 위험도가 높고, 성과품 수량표 등은 "본문 문구"로 보기도 애매하다.
function findTagRanges(xml, openTagPattern, closeTag) {
  const ranges = [];
  const re = new RegExp(`${openTagPattern}[\\s\\S]*?${closeTag}`, "g");
  let m;
  while ((m = re.exec(xml))) ranges.push([m.index, m.index + m[0].length]);
  return ranges;
}

// minLength: 기본 6은 "문단 콕 집어 수정" 기능용 필터(제목·짧은 라벨 제외) — 과업지시서
// 세부 섹션을 통째로 읽어내는 용도(복합 용역 세부과업 추출 등)는 0으로 낮춰서 짧은 소제목도 포함한다.
function extractEditableParagraphs(xml, { minLength = 6 } = {}) {
  const tableRanges = findTagRanges(xml, "<hp:tbl\\b[^>]*>", "<\\/hp:tbl>");
  const overlapsTable = (start, end) => tableRanges.some(([ts, te]) => start < te && end > ts);

  const paragraphs = [];
  const re = /<hp:p\b[^>]*>[\s\S]*?<\/hp:p>/g;
  let m;
  while ((m = re.exec(xml))) {
    const start = m.index;
    const end = start + m[0].length;
    if (overlapsTable(start, end)) continue;
    const text = [...m[0].matchAll(/<hp:t>([^<]*)<\/hp:t>/g)].map((x) => x[1]).join("").trim();
    if (text.length < minLength) continue;
    paragraphs.push({ index: paragraphs.length, text, xml: m[0], start, end });
  }
  return paragraphs;
}

// 문단 하나를 통째로 새 텍스트로 교체 — 여는 태그(<hp:p ...>, 문단 서식)와 첫 run의
// charPrIDRef(글자 서식)는 그대로 유지하고, 안쪽 내용만 하나의 run으로 바꿔치기한다.
function replaceParagraphText(xml, paragraph, newText) {
  const openTag = (paragraph.xml.match(/^<hp:p\b[^>]*>/) || ["<hp:p>"])[0];
  const charPrIDRef = (paragraph.xml.match(/<hp:run charPrIDRef="(\d+)"/) || [, "0"])[1];
  const lines = String(newText).split("\n");
  const inner = lines
    .map((line, i) => (i > 0 ? "<hp:run><hp:lineBreak/></hp:run>" : "") +
      `<hp:run charPrIDRef="${charPrIDRef}"><hp:t>${escapeXml(line)}</hp:t></hp:run>`)
    .join("");
  const newParagraphXml = `${openTag}${inner}</hp:p>`;
  return xml.slice(0, paragraph.start) + newParagraphXml + xml.slice(paragraph.end);
}

// edits: [{index, revisedText}] — index는 draftParagraphEdit가 돌려준 "문단 목록" 순번과
// 1:1 대응해야 하므로, 반드시 extractEditableParagraphs와 같은 정렬 기준(문서 내 등장 순서)을
// 써야 한다. 뒤쪽 문단부터 교체해야 앞쪽 교체가 문자열 위치(start/end)를 틀어놓지 않는다.
function applyParagraphEdits(xml, edits) {
  if (!edits || !edits.length) return xml;
  const paragraphs = extractEditableParagraphs(xml);
  const applicable = edits
    .filter((e) => Number.isInteger(e.index) && e.index >= 0 && e.index < paragraphs.length)
    .sort((a, b) => b.index - a.index);
  let out = xml;
  for (const e of applicable) out = replaceParagraphText(out, paragraphs[e.index], e.revisedText);
  return out;
}

function sanitizeParagraphEdits(raw) {
  if (!Array.isArray(raw)) return [];
  return raw
    .map((e) => ({ index: Number(e && e.index), revisedText: String((e && e.revisedText) || "").trim() }))
    .filter((e) => Number.isInteger(e.index) && e.index >= 0 && e.revisedText)
    .map((e) => ({ index: e.index, revisedText: e.revisedText.slice(0, 1000) }))
    .slice(0, 10);
}

// anchor 문자열이 본문에서 유일하게 등장하는 위치를 찾아 그 바로 뒤에 조항 문단들을 끼워넣는다.
// anchor가 템플릿에 없으면(향후 템플릿 교체 등으로 문구가 바뀐 경우) 조용히 건너뛴다 — 추가 조항이
// 안 들어가는 것이, 잘못된 위치에 꽂혀 문서가 깨지는 것보다 안전하다.
function insertClausesAfterAnchor(xml, anchor, extraXml) {
  if (!extraXml) return xml;
  const idx = xml.indexOf(anchor);
  if (idx === -1) return xml;
  const insertPos = idx + anchor.length;
  return xml.slice(0, insertPos) + extraXml + xml.slice(insertPos);
}

// ── "발주기관 추가 요구사항" 삽입 공용 버전(2026-12-20) ──────────────────────────
// 환경영향평가·교통영향평가는 템플릿 XML을 직접 열어 손으로 앵커 문자열(ENV_ANCHOR 등)과
// 서식번호(charPrIDRef 등)를 박아뒀지만, 나머지 바구니(20여 개 품셈·수십 개 템플릿)마다 그
// 작업을 반복하는 건 비현실적이다. 대신 "과업기간/용역기간"을 언급하는 문단을 본문에서 자동으로
// 찾아 그 바로 뒤에 끼워넣는다 — 모든 과업지시서 템플릿이 공통으로 가진 문단이라 바구니별 앵커를
// 몰라도 되고, 새 문단의 서식(paraPrIDRef/styleIDRef/charPrIDRef)도 찾아낸 문단 것을 그대로
// 재사용하므로 템플릿마다 다른 서식 번호를 알아낼 필요가 없다. 앵커를 못 찾으면(템플릿에 해당
// 문구가 없는 경우) 조용히 건너뛴다 — 추가 조항이 안 들어가는 게, 엉뚱한 위치에 꽂혀 문서가
// 깨지는 것보다 안전하다는 기존 원칙(insertClausesAfterAnchor)과 동일.
// 과업지시서 통일 작업(2026-12-27)으로 "Ⅰ.설계설명서" 요약에도 "과업기간" 언급이 생겨
// 같은 문서 안에 해당 단어가 여러 번 나올 수 있게 됐다 — 요약 부분이 아니라 "Ⅱ.일반
// 과업지시서"의 상세 기간 선언 문단(항상 더 뒤에 나옴)에 꽂히도록 마지막 일치를 쓴다.
// 기존처럼 한 번만 나오는 바구니는 첫/마지막이 같은 문단이라 동작이 그대로다.
function findGenericAnchorParagraph(xml) {
  const paragraphs = extractEditableParagraphs(xml);
  const matches = paragraphs.filter((p) => /과업기간|용역기간|사업기간|수행기간/.test(p.text));
  return matches.length ? matches[matches.length - 1] : null;
}

function buildGenericExtraClausesXml(anchorParagraph, items) {
  if (!anchorParagraph || !items || !items.length) return "";
  const paraPrIDRef = (anchorParagraph.xml.match(/paraPrIDRef="(\d+)"/) || [, "0"])[1];
  const styleIDRef = (anchorParagraph.xml.match(/styleIDRef="(\d+)"/) || [, "0"])[1];
  const charPrIDRef = (anchorParagraph.xml.match(/charPrIDRef="(\d+)"/) || [, "0"])[1];
  const heading = hwpxBodyParagraph({ paraPrIDRef, styleIDRef, charPrIDRef, text: "발주기관 추가 요구사항" });
  const body = items
    .map((t) => hwpxBodyParagraph({ paraPrIDRef, styleIDRef, charPrIDRef, text: `   - ${t}` }))
    .join("");
  return heading + body;
}

function applyGenericExtraClauses(xml, items) {
  if (!items || !items.length) return xml;
  const anchor = findGenericAnchorParagraph(xml);
  if (!anchor) return xml;
  const extraXml = buildGenericExtraClausesXml(anchor, items);
  return xml.slice(0, anchor.end) + extraXml + xml.slice(anchor.end);
}

// 문단을 "정확한 텍스트 내용"으로 찾는다 — TRAFFIC_ANCHOR류처럼 charPrIDRef·id까지 박아둔
// 리터럴 XML 앵커는, 사용자가 한글(HWP)로 템플릿을 열어 글자크기·줄간격 등을 조금만 고쳐도
// (저장 시 스타일id가 재번호되고 <hp:linesegarray> 캐시가 새로 붙어서) 조용히 매칭 실패한다
// (2026-12-28, 교통영향평가 수동편집 후 실제로 3곳 전부 깨짐 발견). findGenericAnchorParagraph와
// 같은 "텍스트로 찾기" 방식이면 스타일id가 바뀌어도 안전하다 — Ⅳ.예정공정표처럼 목차에도 같은
// 문구가 나오는 경우는 last:true로 마지막(본문) occurrence를 쓴다.
function findParagraphByText(xml, exactText, { last = false } = {}) {
  const paragraphs = extractEditableParagraphs(xml);
  const matches = paragraphs.filter((p) => p.text === exactText);
  if (!matches.length) return null;
  return last ? matches[matches.length - 1] : matches[0];
}

function insertAfterParagraphText(xml, exactText, extraXml, opts) {
  if (!extraXml) return xml;
  const p = findParagraphByText(xml, exactText, opts);
  if (!p) return xml;
  return xml.slice(0, p.end) + extraXml + xml.slice(p.end);
}

// ── 복합 용역(품목 묶음, 2026-12-30)에서 쓰는 범용 매칭 — exactText 완전일치 대신 정규식/부분
// 문자열로 찾는다. 바구니마다 "Ⅲ. OOO 세부 과업지시서"처럼 제목 문구 자체는 다 다르지만
// "Ⅲ."으로 시작한다는 패턴은 전 바구니(2~70번 pipecleaning 셸 통일 이후) 공통이라 이걸로 찾는다.
function findLastParagraphMatching(paragraphs, pattern) {
  const matches = paragraphs.filter((p) => pattern.test(p.text));
  return matches.length ? matches[matches.length - 1] : null;
}

function findParagraphContaining(xml, substring, { last = false } = {}) {
  const paragraphs = extractEditableParagraphs(xml, { minLength: 0 });
  const matches = paragraphs.filter((p) => p.text.includes(substring));
  if (!matches.length) return null;
  return last ? matches[matches.length - 1] : matches[0];
}

function insertAfterParagraphContaining(xml, substring, extraXml, opts) {
  if (!extraXml) return xml;
  const p = findParagraphContaining(xml, substring, opts);
  if (!p) return xml;
  return xml.slice(0, p.end) + extraXml + xml.slice(p.end);
}

// 환경영향평가 과업지시서: "2. 과업범위" 문단(Ⅱ장) 바로 뒤, "3. 과업시 일반사항" 앞에 끼워넣는다.
// 2026-12-28 과업지시서 표준 재작성(pipecleaning 셸)으로 Ⅱ 내부 번호가 한 칸씩 밀려(과거
// "1.과업범위"→"2.과업범위") 문단 서식도 paraPr=36/charPr=1 단일 run 체계로 바뀌어서 앵커를 갱신했다.
function buildEnvironmentExtraClausesXml(items) {
  if (!items || !items.length) return "";
  const heading = hwpxBodyParagraph({ paraPrIDRef: "36", styleIDRef: "0", charPrIDRef: "36", text: "2-1. 발주기관 추가 요구사항" });
  const body = items
    .map((t) => hwpxBodyParagraph({ paraPrIDRef: "36", styleIDRef: "0", charPrIDRef: "1", text: `   - ${t}` }))
    .join("");
  return heading + body;
}

// 환경영향평가 과업지시서: "3. 과업시 일반사항" 섹션 안의 "사. 설계변경 조건"(⑤ 개발면적 정산
// 조항) 바로 뒤, "4. 일반지침" 앞에 끼워넣는다 — ENV_ANCHOR(추가요구사항)와는 다른 지점이라
// 순서 신경 안 써도 된다. 대화 중 물어보는 보정계수 4개(생태·자연도/자연경관심의/건강영향평가/
// 수질오염총량관리) 중 실제로 "대상"으로 답한 것만 과업지시서 본문에 특약사항으로 명시한다 —
// 지금까지는 계산에만 반영되고 문서에는 전혀 안 나타났던 정보(2026-12-06).
// 2026-12-28 과업지시서 표준 재작성으로 문단 서식이 paraPr=36/charPr=1 단일 run 체계로
// 바뀌어서 앵커를 갱신했다(텍스트 내용 자체는 원문 그대로라 변경 없음).
const ENV_CORRECTION_CLAUSES = {
  가: (v) =>
    v === "1등급권역및별도관리지역"
      ? "대상지가 생태·자연도 1등급 권역 또는 별도관리지역에 해당하여, 동·식물상 조사를 강화하여 수행한다."
      : null,
  나: (v) => (v ? "본 과업은 자연경관심의 대상 사업에 해당하여, 자연경관 관련 조사·검토를 포함하여 수행한다." : null),
  다: (v) => (v ? "본 과업은 건강영향평가 대상 사업에 해당하여, 관련 조사·검토를 포함하여 수행한다." : null),
  라: (v) => (v ? "본 과업은 수질오염총량관리계획 대상 지역에 해당하여, 관련 수질 조사를 포함하여 수행한다." : null),
};

function buildEnvironmentSpecialTermsXml(corrections) {
  if (!corrections) return "";
  const items = Object.entries(ENV_CORRECTION_CLAUSES)
    .map(([key, toText]) => toText(corrections[key]))
    .filter(Boolean);
  if (!items.length) return "";
  const heading = hwpxBodyParagraph({ paraPrIDRef: "36", styleIDRef: "0", charPrIDRef: "36", text: "3-1. 세부 과업 특약사항" });
  const body = items
    .map((t) => hwpxBodyParagraph({ paraPrIDRef: "36", styleIDRef: "0", charPrIDRef: "1", text: `   - ${t}` }))
    .join("");
  return heading + body;
}

// 교통영향평가 과업지시서: "발주기관 추가 요구사항"은 2026-12-28부터 이 바구니 전용 앵커 대신
// 공용 로직(findGenericAnchorParagraph/applyGenericExtraClauses, "과업기간" 문단을 텍스트로 찾아
// 그 자리 서식을 그대로 재사용)을 쓴다 — 전용 앵커는 한글(HWP)로 템플릿을 조금만 고쳐도 깨졌다.

// 교통영향평가 과업지시서: "3. 과업의 진행절차" 마지막 항목("마. 사전검토/보완서...") 바로 뒤,
// "Ⅲ. 교통영향평가 세부지침" 표 앞에 끼워넣는다 — 발주기관 추가요구사항 삽입과는 다른 지점이라
// 순서 신경 안 써도 된다. "선택"(필요시 적용) 항목 중 사용자가 실제로 포함시킨 것만 과업지시서
// 본문에 특약사항으로 명시한다 — 지금까지는 계산에서만 빠지고 문서에는 전체 항목이 늘 고정으로
// 나열돼 있어, 계산(비용)과 문서(범위)가 어긋날 수 있었던 지점(2026-12-06).
// 2026-12-28부터 이 문단도 리터럴 XML 앵커 대신 `findParagraphByText`(텍스트로 찾기)로 위치를
// 잡는다 — 이유는 위 "발주기관 추가 요구사항" 주석과 동일.
const TRAFFIC_SPECIAL_TERMS_TEXT = "마. 사전검토/보완서 작성/심의개최/최종완결도서 작성";

function buildTrafficSpecialTermsXml(criteriaRows, criteriaResult) {
  if (!Array.isArray(criteriaRows) || !Array.isArray(criteriaResult)) return "";
  const items = criteriaRows
    .map((row, i) => (row.선택 && criteriaResult[i] && criteriaResult[i].포함 ? `${row.업무구분} 중 "${row.세부항목}"` : null))
    .filter(Boolean);
  if (!items.length) return "";
  const heading = hwpxBodyParagraph({ paraPrIDRef: "36", styleIDRef: "0", charPrIDRef: "36", text: "4. 세부 과업 특약사항" });
  const intro = hwpxBodyParagraph({
    paraPrIDRef: "36",
    styleIDRef: "0",
    charPrIDRef: "1",
    text: "본 과업은 아래 선택 항목(필요시 적용)을 과업 범위에 포함하여 수행한다.",
  });
  const body = items
    .map((t) => hwpxBodyParagraph({ paraPrIDRef: "36", styleIDRef: "0", charPrIDRef: "1", text: `○ ${t}` }))
    .join("");
  return heading + intro + body;
}

// ── 내역서 초안 수정(품목 조정) 공용 헬퍼 ────────────────────────────────────
// 2026-12-15, "내역서 초안 보기"에서 사용자가 자연어로 "이 항목 빼줘"/"30%만 반영해줘"/
// "OOO원으로 고정해줘"라고 요청하면, 그 품목의 grades(등급별 인원)를 비율만큼 그대로
// 줄여서 criteriaResult에 되먹인다 — 금액을 직접 덮어쓰지 않고 "인원수"를 조정하는
// 이유는, 그래야 이후 노임단가 조회·엑셀 수식(VLOOKUP 등)이 전부 그대로 정상 동작하고
// (수식이 깨지지 않음), 미리보기(calculate*Fee)와 최종 파일(generate*Documents)이
// 같은 run*Calculation 경로를 타므로 둘 다 자동으로 같은 숫자를 보여주게 된다.
function sanitizeAdjustments(raw) {
  if (!Array.isArray(raw)) return [];
  return raw
    .map((a) => ({
      업무구분: String((a && a.업무구분) || "").trim(),
      mode: a && a.mode,
      value: Number(a && a.value),
      사유: a && a.사유 ? String(a.사유).trim().slice(0, 200) : "",
    }))
    .filter((a) => a.업무구분 && ["exclude", "fix", "multiply"].includes(a.mode))
    .slice(0, 20);
}

function scaleGrades(grades, ratio) {
  const out = {};
  Object.keys(grades || {}).forEach((g) => {
    out[g] = Math.round((grades[g] || 0) * ratio * 1e6) / 1e6;
  });
  return out;
}

// laborRows는 조정 전(원본) criteriaResult를 computeLaborCost에 한 번 통과시킨 결과 —
// 그 "계"(원래 금액)를 기준으로 비율을 역산해야 fix/multiply가 의도대로 맞는다.
// ratiosByItem(업무구분→배율)도 같이 돌려준다 — "4.일위대가"탭은 criteriaResult.grades를
// 그대로 쓰니까 자동으로 반영되지만, "5.투입인원수 산정"탭은 엑셀 수식이 원본 criteriaRows의
// 기준치×적용배율(둘 다 안 건드린 원본)을 그대로 읽어서, grades만 조정해선 그 탭에 반영이
// 안 된다 — generate*Documents가 laborItems의 적용배율 수식에 이 배율을 한 번 더 곱해줘야
// 두 탭이 서로 일치한다(2026-12-16, 셀 색칠 요청 중 발견).
function applyItemAdjustments(criteriaResult, laborRows, adjustments) {
  if (!adjustments || !adjustments.length) return { criteriaResult, notes: [], ratiosByItem: {} };
  const notes = [];
  const ratiosByItem = {};
  const adjustedResult = criteriaResult.map((row, i) => {
    const adj = adjustments.find((a) => a.업무구분 === row.업무구분);
    if (!adj) return row;
    const current = (laborRows[i] && laborRows[i].계) || 0;
    let ratio;
    if (adj.mode === "exclude") ratio = 0;
    else if (adj.mode === "multiply") ratio = adj.value;
    else if (adj.mode === "fix") {
      if (!(current > 0)) {
        notes.push({ 업무구분: row.업무구분, 적용실패: true, 사유: "원래 금액이 0이라 특정 금액으로 고정할 수 없어요." });
        return row;
      }
      ratio = adj.value / current;
    }
    if (!Number.isFinite(ratio) || ratio < 0) {
      notes.push({ 업무구분: row.업무구분, 적용실패: true, 사유: "조정값을 이해하지 못했어요." });
      return row;
    }
    notes.push({ 업무구분: row.업무구분, 원래금액: current, 조정배율: ratio, 사유: adj.사유 || "사용자 요청으로 조정됨" });
    ratiosByItem[row.업무구분] = ratio;
    return { ...row, grades: scaleGrades(row.grades, ratio), 조정됨: true, 조정사유: adj.사유 || "사용자 요청으로 조정됨" };
  });
  return { criteriaResult: adjustedResult, notes, ratiosByItem };
}

// "5.투입인원수 산정" 탭은 criteriaRows(원본 기준치)×적용배율(엑셀 수식)을 그대로 쓰기 때문에,
// grades만 조정해선 이 탭엔 반영이 안 된다 — 적용배율 수식 자체에 조정 배율을 한 번 더
// 곱해 넣어야 "4.일위대가"(criteriaResult.grades 기반이라 자동 반영됨)와 숫자가 일치한다.
// 수식에 그대로 곱해서 넣으므로 노임단가·환산계수가 바뀌어도 비율은 그대로 유지된다.
function adjustedFactorCell(baseFormula, baseValue, ratio) {
  if (ratio == null) return excelLib.formulaCell(baseFormula, baseValue);
  return excelLib.formulaCell(`(${baseFormula})*${ratio}`, baseValue * ratio);
}

// "4.일위대가"의 등급별 인원 칸이 "5.투입인원수 산정"과 같은 숫자를 또 한 번 독립적으로
// 박아넣고 있어서(둘 다 criteriaRows/criteriaResult를 각자 읽음), 둘 중 하나를 고쳐도
// 다른 쪽이 안 따라가는 문제가 있었다 — 아예 "4.일위대가"가 "5.투입인원수 산정"의 셀을
// 수식으로 그대로 가리키게 만들어서, 두 탭이 항상 같은 값을 보여주게 한다(2026-12-16).
// 처음엔 "(기준치)" 칸만 가리켰는데, 엑셀이 그 셀을 재계산하는 순간 보정 전 숫자로
// 바뀌어버리는 버그가 있었다(2026-12-26 발견) — "등급칸×환산계수칸×보정계수칸"을 직접
// 곱하는 수식으로 바꿔서 고쳤다(전 바구니 적용 완료, 2026-12-27). 두 탭 다 criteriaResult/
// criteriaRows를 같은 순서(i)로 순회해서 만들기 때문에, "5.투입인원수 산정"의 i번째 품목은
// 항상 3+i행(헤더 2줄+1-base)에, grade는 GRADES 배열 순서대로 C열부터 시작한다 —
// buildLaborRows/buildListSheet의 고정 레이아웃과 반드시 같이 맞춰야 한다.
function laborSheetCellRefSplit(GRADES, grade, itemIndex) {
  const gradeCol = excelLib.gradeColLetter(GRADES.indexOf(grade));
  const factorCol = excelLib.gradeColLetter(GRADES.length); // 환산계수
  const factor2Col = excelLib.gradeColLetter(GRADES.length + 1); // 보정계수
  const row = 3 + itemIndex;
  const ref = (col) => `'5.투입인원수 산정'!${col}${row}`;
  return `ROUND(${ref(gradeCol)}*${ref(factorCol)}*${ref(factor2Col)},2)`;
}

// 화면(초안)에 뜬 자연어 요청 하나를 "문진표 답변 변경 / 전체 요율 변경 / 특정 품목 조정 /
// 단순 질문 / 확신 없음(되묻기)" 중 하나로 해석한다 — 확신 없으면 절대 추측하지 말고
// clarify로 떨어뜨리도록 프롬프트에 명시(돈이 걸린 문서라 잘못 반영되면 위험함).
exports.interpretAdjustmentRequest = onCall(
  { secrets: [ONEPORT_API_KEY], memory: "256MiB", timeoutSeconds: 30 },
  async (request) => {
    const uid = request.auth && request.auth.uid;
    if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

    const data = request.data || {};
    const 사용자요청 = String(data.사용자요청 || "").trim();
    if (!사용자요청) throw new HttpsError("invalid-argument", "요청 내용을 입력해주세요.");
    if (사용자요청.length > 500) {
      throw new HttpsError("invalid-argument", "요청이 너무 길어요(500자 이내로 줄여주세요).");
    }

    const 질문목록 = Array.isArray(data.질문목록) ? data.질문목록.slice(0, 60) : [];
    const 세부항목 = Array.isArray(data.세부항목) ? data.세부항목.slice(0, 60) : [];
    const 현재요율 = data.현재요율 && typeof data.현재요율 === "object" ? data.현재요율 : {};

    const 질문설명 = 질문목록
      .map((q) => {
        const opts = Array.isArray(q.choices) ? q.choices : Array.isArray(q.options) ? q.options : null;
        return `- id:"${q.id}" (타입:${q.type}) 질문:"${q.ask || ""}"${opts ? ` 선택가능값:${JSON.stringify(opts)}` : ""}`;
      })
      .join("\n");
    const 항목설명 = 세부항목
      .map((r) => `- "${r.업무구분}": ${Math.round(Number(r.금액) || 0).toLocaleString("ko-KR")}원`)
      .join("\n");

    const OpenAI = require("openai");
    const openai = new OpenAI({ apiKey: ONEPORT_API_KEY.value(), baseURL: ONEPORT_BASE_URL });

    const completion = await openai.chat.completions.create({
      model: "claude-haiku-5-5",
      response_format: { type: "json_object" },
      messages: [
        {
          role: "system",
          content:
            "너는 '용역청사진'이라는 엔지니어링 용역 산출내역서 작성 서비스에서, 사용자가 계산된 내역서 " +
            "초안을 보다가 자연어로 하는 요청을 해석하는 역할이다. 반드시 아래 5가지 중 정확히 하나로 " +
            "분류해서 JSON으로만 답하라. 목록에 실제로 없는 id나 업무구분을 지어내지 마라 — 돈이 걸린 " +
            "문서라 잘못 반영되면 위험하다. 조금이라도 확신이 안 서면 반드시 clarify를 선택해라.\n\n" +
            "1. update_answer — 문진표의 특정 질문 답변을 바꿔달라는 요청. " +
            '{"action":"update_answer","questionId":"...","value":...} — value는 그 질문의 타입에 맞게(숫자/글자/참거짓), ' +
            "선택지가 있으면 반드시 선택가능값 중 하나를 그대로 써라.\n" +
            "2. update_rate — 제경비율/기술료율/공제율/부가세율처럼 사업 전체에 걸리는 비율을 바꿔달라는 요청. " +
            '{"action":"update_rate","rateKey":"제경비율|기술료율|공제율|부가세율","value":숫자(%)}\n' +
            "3. item_override — 특정 세부 항목(아래 목록에 있는 업무구분) 하나의 금액을 조정해달라는 요청. " +
            '{"action":"item_override","업무구분":"...","mode":"exclude|fix|multiply","value":숫자,"사유":"짧은 설명"} ' +
            "— exclude는 통째로 빼기(value 무시), fix는 그 금액(원)으로 고정, multiply는 원래 금액에 곱할 배율" +
            "(예: \"30%만 반영\"=0.3, \"없애줘\"=exclude). 업무구분은 목록에 있는 걸 최대한 그대로 써라 — " +
            "사용자는 보통 앞의 번호(\"3.\" 등)는 빼고 말하니, 번호가 없어도 뜻이 같으면 그 항목으로 봐라.\n" +
            '4. question — 수정 요청이 아니라 단순히 궁금해서 물어보는 질문. {"action":"question"}\n' +
            '5. clarify — 위 네 가지 중 어디에 해당하는지 확신이 안 서는 경우. {"action":"clarify","message":"되물을 질문"}',
        },
        {
          role: "user",
          content:
            `문진표 질문 목록:\n${질문설명 || "(없음)"}\n\n현재 계산된 세부 항목:\n${항목설명 || "(없음)"}\n\n` +
            `현재 적용 요율: ${JSON.stringify(현재요율)}\n\n사용자 요청:\n${사용자요청}`,
        },
      ],
    });

    let parsed;
    try {
      parsed = JSON.parse(completion.choices[0].message.content || "{}");
    } catch {
      parsed = {};
    }

    // 모델 응답을 그대로 믿지 않고, 실제로 존재하는 id/업무구분·선택지인지 전부 재검증한다 —
    // 하나라도 안 맞으면 clarify로 강등시켜서, 잘못된 값이 조용히 반영되는 일이 없게 한다.
    const questionById = new Map(질문목록.map((q) => [q.id, q]));
    // 실제 업무구분은 "3. 현지조사및답사"처럼 앞에 번호가 붙고 공백 표기도 제각각인데, 사람은
    // 보통 "현지조사 및 답사"처럼 번호 없이 말한다 — 완전일치만 받아주면 거의 항상 실패해서
    // (2026-12-16, 실사용 중 발견) 번호·공백을 지운 뒤에도 비교해서 매칭해준다.
    const normalizeItemName = (s) => String(s || "").replace(/^\s*\d+(\.\d+)*\.?\s*/, "").replace(/\s+/g, "");
    const itemByNormalized = new Map(세부항목.map((r) => [normalizeItemName(r.업무구분), r.업무구분]));
    const RATE_KEYS = ["제경비율", "기술료율", "공제율", "부가세율"];

    if (parsed.action === "update_answer") {
      const q = questionById.get(parsed.questionId);
      if (!q) parsed = { action: "clarify", message: "어느 질문의 답을 바꾸고 싶으신지 다시 말씀해주실래요?" };
      else {
        const opts = Array.isArray(q.choices) ? q.choices : Array.isArray(q.options) ? q.options : null;
        if (opts) {
          const valid = opts.some((o) => JSON.stringify(o && o.value !== undefined ? o.value : o) === JSON.stringify(parsed.value));
          if (!valid) parsed = { action: "clarify", message: "정확히 어떤 값으로 바꾸고 싶으신지 다시 말씀해주실래요?" };
        }
      }
    } else if (parsed.action === "update_rate") {
      if (!RATE_KEYS.includes(parsed.rateKey) || !Number.isFinite(Number(parsed.value))) {
        parsed = { action: "clarify", message: "어느 요율을 몇 %로 바꾸고 싶으신지 다시 말씀해주실래요?" };
      }
    } else if (parsed.action === "item_override") {
      const matchedName = itemByNormalized.get(normalizeItemName(parsed.업무구분));
      if (!matchedName || !["exclude", "fix", "multiply"].includes(parsed.mode)) {
        parsed = { action: "clarify", message: "어느 세부 항목을 어떻게 조정하고 싶으신지 다시 말씀해주실래요?" };
      } else if (parsed.mode !== "exclude" && !Number.isFinite(Number(parsed.value))) {
        parsed = { action: "clarify", message: "구체적으로 얼마로(또는 몇 %로) 조정하고 싶으신지 다시 말씀해주실래요?" };
      } else {
        parsed.업무구분 = matchedName; // 실제 저장된 정확한 이름(번호 포함)으로 교정
      }
    } else if (parsed.action !== "question" && parsed.action !== "clarify") {
      parsed = { action: "clarify", message: "요청하신 내용을 정확히 이해하지 못했어요. 다시 한번 말씀해주실래요?" };
    }

    return { result: parsed };
  }
);

// ── 용역청사진: 소규모 환경영향평가 대행비 산정 ──────────────────────────────
// 기존 "문서를 쌓아두고 AI가 찾아 채우는" 방식이 아니라, 발주처가 직접 입력한 몇 개 값만으로
// 결정적(비AI) 계산을 수행한다 — 원본문서 저장·벡터임베딩이 전혀 없어 멘토가 지적한 "문서 축적"
// 리스크 자체가 생기지 않는 구조. 과업지시서(HWPX)·내역서(수식 포함 XLSX)는 templates/의
// 템플릿에 값만 꽂아넣어 생성한다.

function assertEnvInput(data) {
  const area = Number(data && data.area);
  if (!Number.isFinite(area) || area <= 0) {
    throw new HttpsError("invalid-argument", "대상 면적(㎡)을 올바르게 입력해주세요.");
  }
  const corrections = (data && data.corrections) || {};
  return {
    area,
    corrections: {
      가: corrections.가 === "1등급권역및별도관리지역" ? "1등급권역및별도관리지역" : "2·3등급권역",
      나: !!corrections.나,
      다: !!corrections.다,
      라: !!corrections.라,
    },
    rates: data && data.rates ? data.rates : {},
    조정항목: sanitizeAdjustments(data && data.조정항목),
  };
}

async function runEnvironmentCalculation(input) {
  const db = admin.firestore();
  const [criteriaRows, wageByGrade] = await Promise.all([
    environmentCalc.fetchCriteriaRows(db),
    environmentCalc.fetchWageByGrade(db),
  ]);
  let criteriaResult = environmentCalc.computeCriteriaResult(criteriaRows, input.area, input.corrections);
  let adjustmentNotes = [];
  let ratiosByItem = {};
  if (input.조정항목 && input.조정항목.length) {
    const baseLabor = environmentCalc.computeLaborCost(criteriaResult, wageByGrade);
    const applied = applyItemAdjustments(criteriaResult, baseLabor.rows, input.조정항목);
    criteriaResult = applied.criteriaResult;
    adjustmentNotes = applied.notes;
    ratiosByItem = applied.ratiosByItem;
  }
  const labor = environmentCalc.computeLaborCost(criteriaResult, wageByGrade);
  const statement = environmentCalc.computeStatement(labor.직접인건비, input.rates);
  return { criteriaRows, wageByGrade, criteriaResult, labor, statement, adjustmentNotes, ratiosByItem };
}

// 미리보기 — 금액 계산만 돌려준다(파일 생성 없음, AI 호출 없음이라 포인트 과금도 없음).
exports.calculateEnvironmentalFee = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const input = assertEnvInput(request.data);
  const { criteriaRows, labor, statement, adjustmentNotes } = await runEnvironmentCalculation(input);

  const technicalRows = labor.rows
    .map((r, i) => ({
      업무구분: r.업무구분, 단위: r.단위, grades: r.grades, 기간: r.기간, 계: r.계,
      정의: criteriaRows[i] && criteriaRows[i].정의,
      조정됨: !!r.조정됨, 조정사유: r.조정사유,
    }))
    .filter((r) => r.계 > 0 || r.조정됨);

  return { technicalRows, 직접인건비: labor.직접인건비, statement, adjustmentNotes };
});

// ── 용역청사진: 교통영향평가(실비산정방식) 대행비 산정 ──────────────────────────
// MVP 범위: "건축물(단일용도)" 사업만 지원 — 개발사업/도로/철도 등은 대상기준 단위가
// 면적(㎡)이 아니라 거리(㎞)·처리량(톤/명)이라 별도 작업으로 확장 예정(2026-11-16).
function assertTrafficInput(data) {
  const 사업면적 = Number(data && data.사업면적);
  if (!Number.isFinite(사업면적) || 사업면적 <= 0) {
    throw new HttpsError("invalid-argument", "사업 연면적(㎡)을 올바르게 입력해주세요.");
  }
  const 건축물용도 = data && data.건축물용도;
  if (!건축물용도 || typeof 건축물용도 !== "string") {
    throw new HttpsError("invalid-argument", "건축물 용도를 선택해주세요.");
  }
  const region = data && data.region === "교통권역" ? "교통권역" : "도시교통정비지역";
  const optionalFlags = (data && data.optionalFlags) || {};
  return {
    사업면적,
    건축물용도,
    region,
    약식: !!(data && data.약식),
    optionalFlags: {
      "시뮬레이션 분석(필요시 적용)": !!optionalFlags["시뮬레이션 분석(필요시 적용)"],
      "공사중 교통처리대책(필요시적용)": !!optionalFlags["공사중 교통처리대책(필요시적용)"],
    },
    rates: data && data.rates ? data.rates : {},
    조정항목: sanitizeAdjustments(data && data.조정항목),
  };
}

async function runTrafficCalculation(input) {
  const db = admin.firestore();
  const [criteriaRows, thresholds, wageByGrade] = await Promise.all([
    trafficCalc.fetchCriteriaRows(db),
    trafficCalc.fetchThresholds(db),
    trafficCalc.fetchWageByGrade(db),
  ]);

  const threshold = thresholds[input.건축물용도];
  if (!threshold) {
    throw new HttpsError("invalid-argument", `등록되지 않은 건축물 용도입니다: ${input.건축물용도}`);
  }
  const Y = Number(threshold[input.region]) || 0;

  const alpha = trafficCalc.computeAlpha(input.사업면적, Y);
  const beta = trafficCalc.computeBeta({ region: input.region, 약식: input.약식 });
  const alphaBeta = Math.round(alpha * beta * 1000) / 1000;

  let criteriaResult = trafficCalc.computeCriteriaResult(criteriaRows, alphaBeta, input.optionalFlags);
  let adjustmentNotes = [];
  let ratiosByItem = {};
  if (input.조정항목 && input.조정항목.length) {
    const baseLabor = trafficCalc.computeLaborCost(criteriaResult, wageByGrade);
    const applied = applyItemAdjustments(criteriaResult, baseLabor.rows, input.조정항목);
    criteriaResult = applied.criteriaResult;
    adjustmentNotes = applied.notes;
    ratiosByItem = applied.ratiosByItem;
  }
  const labor = trafficCalc.computeLaborCost(criteriaResult, wageByGrade);
  const statement = environmentCalc.computeStatement(labor.직접인건비, input.rates);
  return { criteriaRows, wageByGrade, criteriaResult, labor, statement, alpha, beta, alphaBeta, Y, adjustmentNotes, ratiosByItem };
}

// 미리보기 — 금액 계산만 돌려준다(파일 생성 없음, AI 호출 없음이라 포인트 과금도 없음).
exports.calculateTrafficImpactFee = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const input = assertTrafficInput(request.data);
  const { criteriaRows, labor, statement, alpha, beta, Y, adjustmentNotes } = await runTrafficCalculation(input);

  // 교통영향평가는 업무정의 원본 자료가 없어 criteriaRows[i].정의가 늘 비어있다(보류 사항,
  // "용역청사진 통합 메모.md" §28 참고) — 다른 바구니와 같은 모양으로 그대로 전달한다.
  const technicalRows = labor.rows
    .map((r, i) => ({
      업무구분: r.업무구분, 세부항목: r.세부항목, grades: r.grades, 기간: r.기간, 계: r.계,
      정의: criteriaRows[i] && criteriaRows[i].정의,
      조정됨: !!r.조정됨, 조정사유: r.조정사유,
    }))
    .filter((r) => r.계 > 0 || r.조정됨);

  return { technicalRows, 직접인건비: labor.직접인건비, statement, alpha, beta, Y, adjustmentNotes };
});

// "7.경비"(직접경비 단가산출서) 탭은 사람이 관리하는 세부 항목이 없어서, rates.직접경비를
// 그대로 쪼개 보여주는 예시 구성(제출도서 인쇄비 60% + 홍보비 24% + 현장조사 경비 16%)으로
// 채운다 — 비율은 임의지만, 세 줄의 합은 반드시 직접경비와 1원도 다르지 않게 마지막 줄에서
// 나머지를 채워 넣는다("3.총괄"의 직접경비가 이 탭 합계를 그대로 참조하기 때문).
function buildDirectExpenseRows(직접경비, labels) {
  const a = Math.round(직접경비 * 0.6);
  const b = Math.round(직접경비 * 0.24);
  const c = 직접경비 - a - b;
  return [
    { 항목: labels[0], 산출내역: labels[0] + " 20부 등", 수량: 1, 단위: "식", 단가: a, 금액: a },
    { 항목: labels[1], 산출내역: labels[1], 수량: 1, 단위: "식", 단가: b, 금액: b },
    { 항목: labels[2], 산출내역: labels[2], 수량: 1, 단위: "식", 단가: c, 금액: c },
  ];
}

// 라이브러리(excelLib) 기반 9탭 구성 — 2026-12 "내역서 서식 라이브러리" 검증 작업
// (내역서_서식_라이브러리_견본/build_environment_real.js)을 운영 데이터로 그대로 포팅한 것.
// 탭 순서: 1.설계표지 2.갑지 3.총괄 4.일위대가 5.투입인원수 산정 6.보정계수·환산계수 산출
//          7.경비 8.노임단가 9.엔지니어링공제비
async function buildEnvironmentExcel({
  용역명,
  발주기관명,
  과업대상지,
  면적표시,
  과업기간표시,
  input,
  criteriaRows,
  wageByGrade,
  criteriaResult,
  labor,
  statement,
  ratiosByItem = {},
}) {
  // exceljs는 require 자체가 무거워서(3초+) 최상단에 두면 배포 시 "소스코드 분석" 단계이
  // Firebase CLI의 10초 제한을 넘겨 배포가 실패한다 — 이 함수를 실제로 호출할 때만(콜드스타트 시
  // 1회) 불러오도록 지연 로딩한다.
  const ExcelJS = require("exceljs");
  const ENV_SECTOR_COL = 6; // 노임단가표 "환경" 열(VLOOKUP 열번호)
  const FACTOR_SHEET = "6.보정계수·환산계수 산출";
  const INSURANCE_SHEET = "9.엔지니어링공제비";

  // computeCriteriaResult 내부에서만 쓰이는 보정계수(가/나/다/라)는 calc.js가 export하지
  // 않아서, "왜 이 숫자가 나왔는지" 보여주는 탭을 그리려고 여기서 그대로 다시 적는다 —
  // calc.js의 factor가/나/다/라 상수와 반드시 같은 값으로 맞춰야 한다(값을 바꿀 일이 있으면
  // 두 곳을 같이 고쳐야 함).
  const factor가 = input.corrections.가 === "1등급권역및별도관리지역" ? 1.2 : 1.0;
  const factor나 = input.corrections.나 ? 2.0 : 1.0;
  const factor다 = input.corrections.다 ? 1.15 : 1.0;
  const factor라 = input.corrections.라 ? 1.4 : 1.0;
  const RULE_LABEL = { 0: "미적용(고정 1.0)", 1: "규칙1(고정 1.0)", 2: "규칙2(면적 함수)", 3: "규칙3(면적 함수)" };

  const factorRows = criteriaRows.map((row, i) => {
    const notes = [`환산계수 ${RULE_LABEL[row.환산계수] ?? row.환산계수}`];
    if (row.보정가) notes.push(`가 보정×${factor가}`);
    if (row.보정나) notes.push(`나 보정×${factor나}`);
    if (row.보정다) notes.push(`다 보정×${factor다}`);
    if (row.보정라) notes.push(`라 보정×${factor라}`);
    // 환산계수/보정계수를 "적용배율" 하나로 뭉뚱그리지 않고 칸을 분리해서 보여준다
    // (2026-12-27, "5.투입인원수 산정" 탭에 칸 분리 적용과 세트 — criteriaResult가 이미
    // 두 값을 따로 들고 있어서 여기선 그대로 꺼내 쓰기만 하면 된다).
    const entry = {
      업무구분: row.업무구분,
      환산계수: criteriaResult[i].환산계수,
      보정계수: criteriaResult[i].보정계수,
      비고: notes.join(" + "),
    };
    environmentCalc.GRADES.forEach((g) => {
      entry[`기준_${g}`] = row.grades[g] || "";
      entry[`최종_${g}`] = criteriaResult[i].grades[g] || "";
    });
    return entry;
  });

  const 사업조건 = [
    { 항목: "사업면적", 값: 면적표시 },
    { 항목: "등급권역(가)", 값: input.corrections.가 },
    { 항목: "나 대상여부", 값: input.corrections.나 ? "대상" : "미대상" },
    { 항목: "다 대상여부", 값: input.corrections.다 ? "대상" : "미대상" },
    { 항목: "라 대상여부", 값: input.corrections.라 ? "대상" : "미대상" },
  ];
  const 적용계수 = [
    { 항목: `환산계수 규칙2 α1 (면적 ${면적표시} 기준)`, 값: criteriaResult.find((r, i) => criteriaRows[i].환산계수 === 2)?.α1 ?? "", 설명: "면적 함수(알파1 규칙2)" },
    { 항목: `환산계수 규칙3 α1 (면적 ${면적표시} 기준)`, 값: criteriaResult.find((r, i) => criteriaRows[i].환산계수 === 3)?.α1 ?? "", 설명: "면적 함수(알파1 규칙3)" },
    { 항목: "보정가 배율", 값: factor가, 설명: `등급권역: ${input.corrections.가}` },
    { 항목: "보정나 배율", 값: factor나, 설명: input.corrections.나 ? "대상" : "미대상 → 1.0" },
    { 항목: "보정다 배율", 값: factor다, 설명: input.corrections.다 ? "대상" : "미대상 → 1.0" },
    { 항목: "보정라 배율", 값: factor라, 설명: input.corrections.라 ? "대상" : "미대상 → 1.0" },
  ];
  const 과업별시작행 = excelLib.factorSheetTaskStartRow(사업조건.length, 적용계수.length);

  // 사용자 조정(채팅으로 수량 조정)은 "보정계수" 칸에 한 번 더 곱해 넣는다 — 환산계수는
  // 면적·규칙으로 정해지는 객관적 값이라 건드리지 않고, 보정계수가 "추가 조정분"을 담는
  // 자리로 적합하다(2026-12-27).
  const laborItems = criteriaRows.map((row, i) => ({
    업무구분: row.업무구분,
    단위: row.단위,
    기간: labor.rows[i].기간 || 1,
    counts: row.grades,
    환산계수: excelLib.formulaCell(`'${FACTOR_SHEET}'!B${과업별시작행 + i}`, factorRows[i].환산계수),
    보정계수: adjustedFactorCell(`'${FACTOR_SHEET}'!C${과업별시작행 + i}`, factorRows[i].보정계수, ratiosByItem[row.업무구분]),
    조정됨: ratiosByItem[row.업무구분] != null,
  }));
  const { rows: envLaborRows, 직접인건비 } = excelLib.buildLaborRows(laborItems, environmentCalc.GRADES, wageByGrade, ENV_SECTOR_COL, 3, {}, { splitFactors: true });
  const envMoneyCol = excelLib.gradeColLetter(environmentCalc.GRADES.length + 4);
  const laborRange = `${envMoneyCol}3:${envMoneyCol}${2 + laborItems.length}`;

  // 엔지니어링공제비 — 공식(0.432%) 추정값을 "출발점 기본값"으로 넣어둔다. 그래야 사용자가
  // 아직 실제 견적을 안 받았어도 지금까지와 같은 총용역비가 그대로 보인다 — 공제조합에서
  // 실제 견적을 받은 뒤 "9.엔지니어링공제비" 탭의 입력칸을 직접 덮어쓰면 그때부터 엑셀이
  // 실제 견적 기준으로 재계산된다(사용자 승인, 2026-12-03).
  const { rates } = statement;
  const byType = Object.fromEntries(statement.rows.map((r) => [r.공종, r.금액]));
  const 직접경비 = rates.직접경비;
  const 제경비 = byType["제경비"];
  const 기술료 = byType["기술료"];
  const 소계 = 직접인건비 + 직접경비 + 제경비 + 기술료;
  const 손해공제비기본값 = byType["손해공제비"];
  const 합계 = 소계 + 손해공제비기본값;
  const 부가세 = byType["부가가치세"];
  const 총용역비 = statement.도급예정액;

  const today = new Date();
  const 연도 = `${today.getFullYear()}년`;
  const 작성연월 = `${today.getFullYear()}년 ${today.getMonth() + 1}월`;

  const wb = new ExcelJS.Workbook();

  excelLib.buildCoverPageSheet(wb.addWorksheet("1.설계표지"), { 연도, 용역명, 발주기관명 });

  excelLib.buildSummarySheet(wb.addWorksheet("2.갑지"), {
    용역명,
    작성연월,
    사업위치: 과업대상지,
    사업개요: [`사업면적 : ${면적표시}`, `등급권역 : ${input.corrections.가}`],
    사업기간: 과업기간표시,
    총용역비: excelLib.formulaCell("'3.총괄'!K22", 총용역비),
    순용역비: excelLib.formulaCell("'3.총괄'!K18", 합계),
    부가가치세: excelLib.formulaCell("'3.총괄'!K20", 부가세),
    발주기관명,
  });

  excelLib.buildOverallSheet(wb.addWorksheet("3.총괄"), {
    용역명,
    rows: [
      { label: "1. 직접인건비", 노무비: excelLib.formulaCell(`SUM('5.투입인원수 산정'!${laborRange})`, 직접인건비), 합계금액: excelLib.formulaCell("F4", 직접인건비) },
      { label: "2. 직접경비", 경비금액: excelLib.formulaCell("'7.경비'!F6", 직접경비), 합계금액: excelLib.formulaCell("J6", 직접경비) },
      { label: "3. 제경비", 합계금액: excelLib.formulaCell("K4*110/100", 제경비), 비고: `직접인건비×${rates.제경비율}%` },
      { label: "4. 기술료", 합계금액: excelLib.formulaCell("(K4+K8)*20/100", 기술료), 비고: `(직접인건비+제경비)×${rates.기술료율}%` },
      { label: "소   계", 합계금액: excelLib.formulaCell("SUM(K4:K10)", 소계), bold: true },
      { label: "5. 손해배상공제료", 합계금액: excelLib.formulaCell(`'${INSURANCE_SHEET}'!B5`, 손해공제비기본값), 비고: "엔지니어링공제조합 견적 반영" },
      { label: "6. 절   사", 합계금액: 0, 비고: "미적용(정책 미정)" },
      { label: "합   계", 합계금액: excelLib.formulaCell("SUM(K12:K16)", 합계), bold: true },
      { label: "7. 부가가치세", 합계금액: excelLib.formulaCell("K18*10/100", 부가세), 비고: `합계×${rates.부가세율}%` },
      { label: "총 용 역 비", 합계금액: excelLib.formulaCell("K18+K20", 총용역비), bold: true },
    ],
  });

  const unitPriceItemDefs = criteriaResult.map((row, i) => ({
    품목명: row.업무구분,
    기간: labor.rows[i].기간 || 1,
    등급별: environmentCalc.GRADES.filter((g) => row.grades[g] > 0).map((g) => ({
      등급: g,
      인원: excelLib.formulaCell(laborSheetCellRefSplit(environmentCalc.GRADES, g, i), row.grades[g]),
    })),
    조정됨: row.조정됨,
  }));
  excelLib.buildUnitPriceListSheet(wb.addWorksheet("4.일위대가"), {
    items: excelLib.buildUnitPriceItems(unitPriceItemDefs, wageByGrade, ENV_SECTOR_COL),
  });

  const laborSheet = wb.addWorksheet("5.투입인원수 산정");
  excelLib.buildLaborEstimateSheet(laborSheet, { GRADES: environmentCalc.GRADES, rows: envLaborRows, splitFactors: true });
  excelLib.embedReferenceImages(wb, laborSheet, {
    buffers: readCriteriaImages("environment", "투입인원수_산정기준"),
    startCol: nextFreeCol(laborSheet), row: 0, width: 420, height: 594,
  });

  const factorSheet = wb.addWorksheet(FACTOR_SHEET);
  const factorSheetResult = excelLib.buildFactorSheet(factorSheet, {
    사업조건,
    적용계수,
    과업별적용: {
      columns: [
        { key: "업무구분", type: "name", header: "업 무 구 분" },
        { key: "환산계수", type: "qty", header: "환산계수" },
        { key: "보정계수", type: "qty", header: "보정계수" },
        { key: "비고", type: "note", header: "비 고" },
        ...environmentCalc.GRADES.map((g) => ({ key: `기준_${g}`, type: "qty", header: `${g}\n(기준)` })),
        ...environmentCalc.GRADES.map((g) => ({ key: `최종_${g}`, type: "qty", header: `${g}\n(최종)` })),
      ],
      rows: factorRows,
    },
  });
  if (factorSheetResult.과업별시작행 !== 과업별시작행) {
    throw new Error(`"5.투입인원수 산정"이 참조한 행(${과업별시작행})과 실제 "${FACTOR_SHEET}" 레이아웃이 어긋났다.`);
  }
  excelLib.embedReferenceImages(wb, factorSheet, {
    buffers: readCriteriaImages("environment", "환산계수_보정계수"),
    startCol: nextFreeCol(factorSheet), row: 0, width: 420, height: 594,
  });

  excelLib.buildListSheet(wb.addWorksheet("7.경비"), {
    title: "단   가   산   출   서",
    columns: [
      { key: "항목", type: "name", header: "항 목" },
      { key: "산출내역", type: "spec", header: "산 출 내 역", width: 32 },
      { key: "수량", type: "qty", header: "수 량" },
      { key: "단위", type: "unit", header: "단 위" },
      { key: "단가", type: "amount", header: "단 가" },
      { key: "금액", type: "amount", header: "금 액" },
    ],
    rows: buildDirectExpenseRows(직접경비, ["제출도서 인쇄비", "홍보비", "현장조사 경비"]),
    totalColumns: ["금액"],
  });

  const wageTable = await environmentCalc.fetchWageTableRows(admin.firestore());
  const wageSheet = wb.addWorksheet("8.노임단가");
  excelLib.buildListSheet(wageSheet, {
    title: "노   임   단   가",
    columns: [
      { key: "직종명", type: "name", header: "직 종 명", width: 14 },
      ...["기계설비", "전기", "정보통신", "건설", "환경", "원자력", "기타"].map((f) => ({ key: f, type: "amount", header: f, width: 12 })),
    ],
    rows: wageTable,
    totalColumns: [],
  });
  // 인쇄 영역(파란 테두리) 바로 옆 열에 노임단가의 근거가 된 협회 공표문을 이미지로 붙여넣는다
  // — 인쇄 영역 밖이라 출력에는 안 나오고 화면에서만 참고용으로 보인다(2026-12-06). 표(직종명
  // +7개 분야, H열까지) 바로 옆 I열에 붙여서 인쇄 영역 경계와 바로 닿게 한다(2027-01-02).
  excelLib.embedReferenceImage(wb, wageSheet, { buffer: readWageNoticeImage(), col: 8, row: 0, width: 480, height: 679 });

  excelLib.buildEngineeringInsuranceSheet(wb.addWorksheet(INSURANCE_SHEET), { 견적액: 손해공제비기본값 });

  // 내용이 들어간 부분만 깔끔하게 보이도록, 전 탭에 "인쇄 영역 + 페이지 나누기 미리보기"를
  // 일괄 적용한다(개별 빌더는 안 건드림 — lastRow/lastColumn으로 자동 계산, 2026-12-06).
  wb.eachSheet((ws) => excelLib.applyCleanPrintFrame(ws));

  return Buffer.from(await wb.xlsx.writeBuffer());
}

// 템플릿은 "라벨:" 빈칸 방식이 아니라 {{변수}} 플레이스홀더 방식이다 — 원본 워드 견본을
// 한글(Hwp.exe) 프로그램으로 직접 열어 hwpx로 변환해서 만들었기 때문(2026-11 과업지시서 서식
// 품질 개선 기록). 그래서 단순 문자열 치환을 쓴다 — 원본 서식(굵게·글자크기·들여쓰기)은 한글
// 프로그램이 그대로 보존해줬으므로 이쪽에서 서식을 신경 쓸 필요가 없다.
// Ⅳ.예정공정표: 중구분은 이 템플릿에 원래 있던 고정식 공정표(사업개요파악→현장조사→평가서작성→
// 제출협의 4단계)를 그대로 쓴다 — criteria 데이터의 업무구분(보고서 목차용 대분류 10개, "1.사업의
// 개요"~"10.부록")은 "무엇을 쓰는지"를 나열한 것이라 "공정표"(언제 무엇을 하는지)에는 안 맞아서,
// 이미 검증된 작업단계 4개를 그대로 재사용하는 쪽을 선택했다(바구니 표준과 다르게 적용한 지점 —
// 확인 필요 목록에 기록).
const ENVIRONMENT_SCHEDULE_CATEGORIES = [
  "1. 사업 개요 파악", "2. 현장조사 및 기초자료 수집", "3. 소규모환경영향평가서 작성", "4. 평가서 제출 및 환경청 협의",
];
const ENVIRONMENT_SCHEDULE_WEIGHTS = [10, 25, 45, 20];
// 템플릿(directive.hwpx) secPr 기준 usable width = pagePr.width(59530) - margin.left/right(5400×2) = 48730.
const ENVIRONMENT_USABLE_WIDTH = 48730;
// 2026-12-28(두번째 세션) environment 템플릿을 pipecleaning 셸로 완전 재조립(header.xml 바이트
// 동일화, dam/waterworks/port/river와 같은 방식)하면서 앵커도 새 스타일 id 체계(paraPr=36,
// charPr=36, id=2)로 갱신.
async function buildEnvironmentDirective({ 용역명, 발주기관명, 과업대상지, 면적표시, 과업기간표시, 과업기간일수, 추가요구사항, 문단수정, corrections }) {
  const templatePath = path.join(__dirname, "serviceBlueprint", "environment", "templates", "directive.hwpx");
  const zip = await JSZip.loadAsync(fs.readFileSync(templatePath));
  const sectionNames = Object.keys(zip.files).filter((n) => /^Contents\/section\d+\.xml$/i.test(n));

  const today = new Date().toISOString().slice(0, 10);
  const valueByToken = {
    "용역명": 용역명,
    "날짜": today,
    "발주기관명": 발주기관명,
    "과업대상지": 과업대상지,
    "면적": 면적표시,
    "과업기간": 과업기간표시,
  };
  const extraClausesXml = buildEnvironmentExtraClausesXml(추가요구사항);
  const specialTermsXml = buildEnvironmentSpecialTermsXml(corrections);
  const { xml: scheduleTableXml } = scheduleTableLib.buildScheduleTableXml({
    categories: ENVIRONMENT_SCHEDULE_CATEGORIES,
    totalDays: 과업기간일수,
    weights: ENVIRONMENT_SCHEDULE_WEIGHTS,
    usableWidth: ENVIRONMENT_USABLE_WIDTH,
    // header.xml이 pipecleaning 걸로 완전 교체돼 borderFill도 pipecleaning 기본 체계(4=빈칸/
    // 5=채움색)를 그대로 쓴다(과거 3/61은 옛 header.xml 전용이었음, 더 이상 유효하지 않음).
    emptyBorderFillIDRef: "4",
    filledBorderFillIDRef: "5",
    tblBorderFillIDRef: "4",
  });

  for (const name of sectionNames) {
    let xml = await zip.file(name).async("string");
    // 문단 교체는 draftParagraphEdit가 매긴 인덱스가 "원본 템플릿" 기준이라, 다른 처리보다
    // 먼저 해야 한다 — 조항 삽입(아래)이 새 hp:p를 끼워넣으면 그 뒤로는 번호가 밀려버린다.
    xml = applyParagraphEdits(xml, 문단수정);
    // {{과업기간}} 토큰이 치환되기 전에 끼워넣어야 한다 — ENV_ANCHOR 문자열이 토큰 치환 전 원본 그대로를
    // 기준으로 잡혀 있기 때문(토큰이 실제 값으로 바뀌면 더는 일치하지 않는다).
    xml = insertAfterParagraphText(xml, "2. 과업범위", extraClausesXml);
    xml = insertAfterParagraphText(xml, "⑤ 본 과업의 설계내역은 개발추정면적을 기반으로 산정되었는바, 개발면적이 축소될 경우 용역비를 준공시 정산한다.", specialTermsXml);
    xml = insertAfterParagraphText(xml, "Ⅳ. 예정공정표", scheduleTableXml, { last: true });
    xml = xml.replace(/\{\{([^}]+)\}\}/g, (m, token) => {
      const value = valueByToken[token.trim()];
      return value != null ? escapeXml(value) : m;
    });
    zip.file(name, xml);
  }

  return zip.generateAsync({ type: "nodebuffer" });
}

// 확정 생성 — 엑셀(수식 포함 산출내역서) + HWPX(과업지시서) 둘 다 base64로 한 번에 돌려준다.
// (office/프로젝트 개념 자체가 없는 독립 기능이라, Storage에 쌓지 않고 바로 클라이언트에 반환 —
//  "결과물만 받아가고 서버에는 안 남는다"가 이 기능의 보안 설계 원칙.)
exports.generateEnvironmentalDocuments = onCall({ memory: "512MiB", timeoutSeconds: 60 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const data = request.data || {};
  const 용역명 = String(data.용역명 || "").trim();
  const 발주기관명 = String(data.발주기관명 || "").trim();
  const 과업대상지 = String(data.과업대상지 || "").trim();
  const 과업기간일수 = Number(data.과업기간일수);
  if (!용역명 || !발주기관명 || !과업대상지) {
    throw new HttpsError("invalid-argument", "용역명·발주기관명·과업대상지를 모두 입력해주세요.");
  }
  if (!Number.isFinite(과업기간일수) || 과업기간일수 <= 0) {
    throw new HttpsError("invalid-argument", "과업기간(일수)을 올바르게 입력해주세요.");
  }

  const input = assertEnvInput(data);
  const { criteriaRows, wageByGrade, criteriaResult, labor, statement, ratiosByItem } = await runEnvironmentCalculation(input);
  // 입력 검증·계산이 전부 끝난 뒤에만 이용권을 소진한다 — 검증 실패로 어차피 문서가 안 나올
  // 요청 때문에 이용권만 날아가는 일이 없게(2026-12-11, 코드 리뷰에서 발견).
  await consumeGeneration(uid);

  const 면적표시 = environmentCalc.formatArea(input.area);
  const 과업기간표시 = environmentCalc.formatPeriod(과업기간일수);
  const 추가요구사항 = sanitizeExtraClauses(data.추가요구사항);
  const 문단수정 = sanitizeParagraphEdits(data.문단수정);

  const [xlsxBuf, hwpxBuf] = await Promise.all([
    buildEnvironmentExcel({ 용역명, 발주기관명, 과업대상지, 면적표시, 과업기간표시, input, criteriaRows, wageByGrade, criteriaResult, labor, statement, ratiosByItem }),
    buildEnvironmentDirective({ 용역명, 발주기관명, 과업대상지, 면적표시, 과업기간표시, 과업기간일수, 추가요구사항, 문단수정, corrections: input.corrections }),
  ]);

  return {
    fileBaseName: 용역명,
    도급예정액: statement.도급예정액,
    statement,
    xlsxBase64: xlsxBuf.toString("base64"),
    hwpxBase64: hwpxBuf.toString("base64"),
  };
});

// 미리보기 — 이용권 소진 없음, 엑셀은 안 만들고 hwpx만 만들어서 글자만 뽑아 돌려준다.
exports.previewEnvironmentDirective = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const data = request.data || {};
  const 용역명 = String(data.용역명 || "").trim();
  const 발주기관명 = String(data.발주기관명 || "").trim();
  const 과업대상지 = String(data.과업대상지 || "").trim();
  const 과업기간일수 = Number(data.과업기간일수);
  if (!용역명 || !발주기관명 || !과업대상지) {
    throw new HttpsError("invalid-argument", "용역명·발주기관명·과업대상지를 모두 입력해주세요.");
  }
  if (!Number.isFinite(과업기간일수) || 과업기간일수 <= 0) {
    throw new HttpsError("invalid-argument", "과업기간(일수)을 올바르게 입력해주세요.");
  }

  const input = assertEnvInput(data);
  const 면적표시 = environmentCalc.formatArea(input.area);
  const 과업기간표시 = environmentCalc.formatPeriod(과업기간일수);
  const 추가요구사항 = sanitizeExtraClauses(data.추가요구사항);
  const 문단수정 = sanitizeParagraphEdits(data.문단수정);

  const hwpxBuf = await buildEnvironmentDirective({
    용역명, 발주기관명, 과업대상지, 면적표시, 과업기간표시, 과업기간일수, 추가요구사항, 문단수정, corrections: input.corrections,
  });
  return { previewText: await extractReadableText(hwpxBuf) };
});

// ── 교통영향평가 산출내역서(엑셀)/과업지시서(HWPX) 생성 ────────────────────────
// 등급이 6개(보조 포함)다 — "보조"는 공식 노임단가 고시에 없어 "고급숙련기술자" 단가를
// 대신 쓴다(trafficCalc.BOJO_WAGE_PROXY_GRADE, 2026-11-16 결정).
async function buildTrafficExcel({
  용역명,
  발주기관명,
  과업대상지,
  면적표시,
  과업기간표시,
  input,
  criteriaRows,
  wageByGrade,
  criteriaResult,
  labor,
  statement,
  alpha,
  beta,
  alphaBeta,
  Y,
  ratiosByItem = {},
}) {
  const ExcelJS = require("exceljs");
  const TRAFFIC_SECTOR_COL = 5; // 노임단가표 "건설" 열(VLOOKUP 열번호) — 옛 코드가 "환경"(6) 열을 잘못 참조하던 버그를 여기서 바로잡는다.
  const WAGE_KEY_BY_GRADE = { 보조: trafficCalc.BOJO_WAGE_PROXY_GRADE };
  const FACTOR_SHEET = "6.보정계수·환산계수 산출";
  const INSURANCE_SHEET = "9.엔지니어링공제비";

  // 교통은 모든 과업에 똑같은 α×β가 걸린다(환경·관로세척처럼 과업별로 다른 게 아니다) —
  // "선택" 항목인데 이번 사업에 포함 안 시킨 과업(criteriaResult[i].포함===false)은
  // 보정계수를 0으로 보여준다(실제로 그 과업 전체가 빠졌다는 뜻) — α는 사업 전체에 걸리는
  // 객관적 값이라 그대로 두고, "포함 여부"는 보정 쪽 책임으로 본다(2026-12-27, 환산계수/
  // 보정계수 칸 분리 적용 — α=환산계수, β=보정계수로 대응).
  const factorRows = criteriaRows.map((row, i) => {
    const included = criteriaResult[i].포함;
    const notes = included ? [`공통배율 α×β = ${alphaBeta}`] : ["선택 항목 — 이번 사업에 미포함"];
    const entry = {
      업무구분: `${row.업무구분} - ${row.세부항목}`,
      환산계수: alpha,
      보정계수: included ? beta : 0,
      비고: notes.join(""),
    };
    trafficCalc.GRADES.forEach((g) => {
      entry[`기준_${g}`] = row.grades[g] || "";
      entry[`최종_${g}`] = criteriaResult[i].grades[g] || "";
    });
    return entry;
  });

  const 사업조건 = [
    { 항목: "용도", 값: input.건축물용도 },
    { 항목: "사업규모(연면적)", 값: 면적표시 },
    { 항목: "지역구분", 값: input.region },
    { 항목: "약식 교통영향평가 여부", 값: input.약식 ? "약식" : "정식" },
  ];
  const 적용계수 = [
    { 항목: "법정 대상규모 임계값 Y", 값: Y, 설명: `${input.건축물용도} × ${input.region}` },
    { 항목: "α = (사업규모/Y)^(2/5)", 값: alpha, 설명: `(${input.사업면적}/${Y})^0.4` },
    { 항목: "β (사업유형×지역×약식 가중치)", 값: beta, 설명: `지역(${input.region === "교통권역" ? 0.7 : 1.0}) × 약식(${input.약식 ? 0.7 : 1.0})` },
    { 항목: "공통배율 α×β", 값: alphaBeta, 설명: "모든 과업에 동일하게 적용" },
  ];
  const 과업별시작행 = excelLib.factorSheetTaskStartRow(사업조건.length, 적용계수.length);

  const laborItems = criteriaRows.map((row, i) => ({
    업무구분: `${row.업무구분} - ${row.세부항목}`,
    단위: "",
    기간: labor.rows[i].기간 || 1,
    counts: row.grades,
    환산계수: excelLib.formulaCell(`'${FACTOR_SHEET}'!B${과업별시작행 + i}`, factorRows[i].환산계수),
    보정계수: adjustedFactorCell(`'${FACTOR_SHEET}'!C${과업별시작행 + i}`, factorRows[i].보정계수, ratiosByItem[row.업무구분]),
    조정됨: ratiosByItem[row.업무구분] != null,
  }));
  const { rows: trafficLaborRows, 직접인건비 } = excelLib.buildLaborRows(
    laborItems,
    trafficCalc.GRADES,
    wageByGrade,
    TRAFFIC_SECTOR_COL,
    3,
    WAGE_KEY_BY_GRADE,
    { splitFactors: true }
  );
  const trafficMoneyCol = excelLib.gradeColLetter(trafficCalc.GRADES.length + 4);
  const laborRange = `${trafficMoneyCol}3:${trafficMoneyCol}${2 + laborItems.length}`;

  const { rates } = statement;
  const byType = Object.fromEntries(statement.rows.map((r) => [r.공종, r.금액]));
  const 직접경비 = rates.직접경비;
  const 제경비 = byType["제경비"];
  const 기술료 = byType["기술료"];
  const 소계 = 직접인건비 + 직접경비 + 제경비 + 기술료;
  const 손해공제비기본값 = byType["손해공제비"];
  const 합계 = 소계 + 손해공제비기본값;
  const 부가세 = byType["부가가치세"];
  const 총용역비 = statement.도급예정액;

  const today = new Date();
  const 연도 = `${today.getFullYear()}년`;
  const 작성연월 = `${today.getFullYear()}년 ${today.getMonth() + 1}월`;

  const wb = new ExcelJS.Workbook();

  excelLib.buildCoverPageSheet(wb.addWorksheet("1.설계표지"), { 연도, 용역명, 발주기관명 });

  excelLib.buildSummarySheet(wb.addWorksheet("2.갑지"), {
    용역명,
    작성연월,
    사업위치: 과업대상지,
    사업개요: [`용도 : ${input.건축물용도}`, `연면적 : ${면적표시}`, `구역 : ${input.region}`],
    사업기간: 과업기간표시,
    총용역비: excelLib.formulaCell("'3.총괄'!K22", 총용역비),
    순용역비: excelLib.formulaCell("'3.총괄'!K18", 합계),
    부가가치세: excelLib.formulaCell("'3.총괄'!K20", 부가세),
    발주기관명,
  });

  excelLib.buildOverallSheet(wb.addWorksheet("3.총괄"), {
    용역명,
    rows: [
      { label: "1. 직접인건비", 노무비: excelLib.formulaCell(`SUM('5.투입인원수 산정'!${laborRange})`, 직접인건비), 합계금액: excelLib.formulaCell("F4", 직접인건비) },
      { label: "2. 직접경비", 경비금액: excelLib.formulaCell("'7.경비'!F6", 직접경비), 합계금액: excelLib.formulaCell("J6", 직접경비) },
      { label: "3. 제경비", 합계금액: excelLib.formulaCell("K4*110/100", 제경비), 비고: `직접인건비×${rates.제경비율}%` },
      { label: "4. 기술료", 합계금액: excelLib.formulaCell("(K4+K8)*20/100", 기술료), 비고: `(직접인건비+제경비)×${rates.기술료율}%` },
      { label: "소   계", 합계금액: excelLib.formulaCell("SUM(K4:K10)", 소계), bold: true },
      { label: "5. 손해배상공제료", 합계금액: excelLib.formulaCell(`'${INSURANCE_SHEET}'!B5`, 손해공제비기본값), 비고: "엔지니어링공제조합 견적 반영" },
      { label: "6. 절   사", 합계금액: 0, 비고: "미적용(정책 미정)" },
      { label: "합   계", 합계금액: excelLib.formulaCell("SUM(K12:K16)", 합계), bold: true },
      { label: "7. 부가가치세", 합계금액: excelLib.formulaCell("K18*10/100", 부가세), 비고: `합계×${rates.부가세율}%` },
      { label: "총 용 역 비", 합계금액: excelLib.formulaCell("K18+K20", 총용역비), bold: true },
    ],
  });

  const unitPriceItemDefs = criteriaResult.map((row, i) => ({
    품목명: `${row.업무구분} - ${row.세부항목}`,
    기간: labor.rows[i].기간 || 1,
    등급별: trafficCalc.GRADES.filter((g) => row.grades[g] > 0).map((g) => ({
      등급: g,
      인원: excelLib.formulaCell(laborSheetCellRefSplit(trafficCalc.GRADES, g, i), row.grades[g]),
    })),
    조정됨: row.조정됨,
  }));
  excelLib.buildUnitPriceListSheet(wb.addWorksheet("4.일위대가"), {
    items: excelLib.buildUnitPriceItems(unitPriceItemDefs, wageByGrade, TRAFFIC_SECTOR_COL, 3, WAGE_KEY_BY_GRADE),
  });

  const trafficLaborSheet = wb.addWorksheet("5.투입인원수 산정");
  excelLib.buildLaborEstimateSheet(trafficLaborSheet, { GRADES: trafficCalc.GRADES, rows: trafficLaborRows, splitFactors: true });
  excelLib.embedReferenceImages(wb, trafficLaborSheet, {
    buffers: readCriteriaImages("traffic", "투입인원수_산정기준"),
    startCol: nextFreeCol(trafficLaborSheet), row: 0, width: 420, height: 594,
  });

  const trafficFactorSheet = wb.addWorksheet(FACTOR_SHEET);
  const factorSheetResult = excelLib.buildFactorSheet(trafficFactorSheet, {
    사업조건,
    적용계수,
    과업별적용: {
      columns: [
        { key: "업무구분", type: "name", header: "업 무 구 분" },
        { key: "환산계수", type: "qty", header: "환산계수" },
        { key: "보정계수", type: "qty", header: "보정계수" },
        { key: "비고", type: "note", header: "비 고" },
        ...trafficCalc.GRADES.map((g) => ({ key: `기준_${g}`, type: "qty", header: `${g}\n(기준)` })),
        ...trafficCalc.GRADES.map((g) => ({ key: `최종_${g}`, type: "qty", header: `${g}\n(최종)` })),
      ],
      rows: factorRows,
    },
  });
  if (factorSheetResult.과업별시작행 !== 과업별시작행) {
    throw new Error(`"5.투입인원수 산정"이 참조한 행(${과업별시작행})과 실제 "${FACTOR_SHEET}" 레이아웃이 어긋났다.`);
  }
  excelLib.embedReferenceImages(wb, trafficFactorSheet, {
    buffers: readCriteriaImages("traffic", "환산계수_보정계수"),
    startCol: nextFreeCol(trafficFactorSheet), row: 0, width: 420, height: 594,
  });

  excelLib.buildListSheet(wb.addWorksheet("7.경비"), {
    title: "단   가   산   출   서",
    columns: [
      { key: "항목", type: "name", header: "항 목" },
      { key: "산출내역", type: "spec", header: "산 출 내 역", width: 32 },
      { key: "수량", type: "qty", header: "수 량" },
      { key: "단위", type: "unit", header: "단 위" },
      { key: "단가", type: "amount", header: "단 가" },
      { key: "금액", type: "amount", header: "금 액" },
    ],
    rows: buildDirectExpenseRows(직접경비, ["제출도서 인쇄비", "홍보비", "현장조사 경비"]),
    totalColumns: ["금액"],
  });

  const wageTable = await environmentCalc.fetchWageTableRows(admin.firestore());
  const wageSheet = wb.addWorksheet("8.노임단가");
  excelLib.buildListSheet(wageSheet, {
    title: "노   임   단   가",
    columns: [
      { key: "직종명", type: "name", header: "직 종 명", width: 14 },
      ...["기계설비", "전기", "정보통신", "건설", "환경", "원자력", "기타"].map((f) => ({ key: f, type: "amount", header: f, width: 12 })),
    ],
    rows: wageTable,
    totalColumns: [],
  });
  // 인쇄 영역(파란 테두리) 바로 옆 열에 노임단가의 근거가 된 협회 공표문을 이미지로 붙여넣는다
  // — 인쇄 영역 밖이라 출력에는 안 나오고 화면에서만 참고용으로 보인다(2026-12-06). 표(직종명
  // +7개 분야, H열까지) 바로 옆 I열에 붙여서 인쇄 영역 경계와 바로 닿게 한다(2027-01-02).
  excelLib.embedReferenceImage(wb, wageSheet, { buffer: readWageNoticeImage(), col: 8, row: 0, width: 480, height: 679 });

  excelLib.buildEngineeringInsuranceSheet(wb.addWorksheet(INSURANCE_SHEET), { 견적액: 손해공제비기본값 });

  // 내용이 들어간 부분만 깔끔하게 보이도록, 전 탭에 "인쇄 영역 + 페이지 나누기 미리보기"를
  // 일괄 적용한다(개별 빌더는 안 건드림 — lastRow/lastColumn으로 자동 계산, 2026-12-06).
  wb.eachSheet((ws) => excelLib.applyCleanPrintFrame(ws));

  return Buffer.from(await wb.xlsx.writeBuffer());
}

// Ⅳ.예정공정표: 업무구분(중구분) 6개는 traffic의 criteria 데이터(업무구분 필드)에서 그대로
// 가져온 것 — "1.서론"~"6.성과품작성". 가중치는 실제 조사·수요예측·개선방안 수립에 걸리는
// 비중을 크게, 서론·시행계획·성과품작성은 작게 둔 상식적 추정치("간략하게라도").
const TRAFFIC_SCHEDULE_CATEGORIES = [
  "1. 서론", "2. 교통환경조사 및 분석", "3. 사업지구 및 주변지역의 장래교통수요",
  "4. 사업시행으로 인한 문제점 및 개선방안", "5. 개선안 시행계획", "6. 성과품 작성",
];
const TRAFFIC_SCHEDULE_WEIGHTS = [10, 20, 20, 20, 15, 15];
// 템플릿(directive.hwpx) secPr 기준 usable width = pagePr.width(61200) - margin.left/right(9000×2) = 43200.
const TRAFFIC_USABLE_WIDTH = 43200;
// "Ⅳ. 예정공정표" 문단도 2026-12-28부터 `findParagraphByText`(last:true, 목차의 동일 문구보다
// 본문 쪽을 골라야 하므로)로 찾는다 — 리터럴 XML 앵커가 한글 재저장에 깨지는 문제 회피(위 참고).

async function buildTrafficDirective({ 용역명, 발주기관명, 과업대상지, 면적표시, 과업기간표시, 과업기간일수, 주용도, 추가요구사항, 문단수정, criteriaRows, criteriaResult }) {
  const templatePath = path.join(__dirname, "serviceBlueprint", "traffic", "templates", "directive.hwpx");
  const zip = await JSZip.loadAsync(fs.readFileSync(templatePath));
  const sectionNames = Object.keys(zip.files).filter((n) => /^Contents\/section\d+\.xml$/i.test(n));

  const today = new Date().toISOString().slice(0, 10);
  const valueByToken = {
    "용역명": 용역명,
    "날짜": today,
    "발주기관명": 발주기관명,
    "과업대상지": 과업대상지,
    "연면적": 면적표시,
    "과업기간": 과업기간표시,
    "주용도": 주용도,
  };
  const specialTermsXml = buildTrafficSpecialTermsXml(criteriaRows, criteriaResult);
  // 2026-12-28: 사용자가 한글(HWP)로 이 템플릿을 열어 저장하면서, 본문 어디에도 아직 안 쓰이던
  // (표는 런타임에만 생성되므로) borderFill id=4/5가 "미사용 서식"으로 간주돼 한글이 자동으로
  // 지워버렸다(id=4는 다른 용도로 재생성됨, id=5는 완전히 사라짐) — 그 결과 예정공정표가 테두리·
  // 음영 없이 글자만 나열된 모양으로 깨졌다. pipecleaning의 원래 정의를 새 id=5(빈칸)/6(채움)로
  // header.xml에 복원해 넣고 여기서도 그 번호를 쓰도록 맞췄다.
  const { xml: scheduleTableXml } = scheduleTableLib.buildScheduleTableXml({
    categories: TRAFFIC_SCHEDULE_CATEGORIES,
    totalDays: 과업기간일수,
    weights: TRAFFIC_SCHEDULE_WEIGHTS,
    usableWidth: TRAFFIC_USABLE_WIDTH,
    emptyBorderFillIDRef: "5",
    filledBorderFillIDRef: "6",
    tblBorderFillIDRef: "5",
  });

  for (const name of sectionNames) {
    let xml = await zip.file(name).async("string");
    // 문단 교체는 draftParagraphEdit가 매긴 인덱스가 "원본 템플릿" 기준이라, 다른 처리보다
    // 먼저 해야 한다 — 조항 삽입(아래)이 새 hp:p를 끼워넣으면 그 뒤로는 번호가 밀려버린다.
    xml = applyParagraphEdits(xml, 문단수정);
    xml = applyGenericExtraClauses(xml, 추가요구사항);
    xml = insertAfterParagraphText(xml, TRAFFIC_SPECIAL_TERMS_TEXT, specialTermsXml);
    xml = insertAfterParagraphText(xml, "Ⅳ. 예정공정표", scheduleTableXml, { last: true });
    xml = xml.replace(/\{\{([^}]+)\}\}/g, (m, token) => {
      const value = valueByToken[token.trim()];
      return value != null ? escapeXml(value) : m;
    });
    zip.file(name, xml);
  }

  return zip.generateAsync({ type: "nodebuffer" });
}

exports.generateTrafficImpactDocuments = onCall({ memory: "512MiB", timeoutSeconds: 60 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const data = request.data || {};
  const 용역명 = String(data.용역명 || "").trim();
  const 발주기관명 = String(data.발주기관명 || "").trim();
  const 과업대상지 = String(data.과업대상지 || "").trim();
  const 과업기간일수 = Number(data.과업기간일수);
  if (!용역명 || !발주기관명 || !과업대상지) {
    throw new HttpsError("invalid-argument", "용역명·발주기관명·과업대상지를 모두 입력해주세요.");
  }
  if (!Number.isFinite(과업기간일수) || 과업기간일수 <= 0) {
    throw new HttpsError("invalid-argument", "과업기간(일수)을 올바르게 입력해주세요.");
  }

  const input = assertTrafficInput(data);
  const { criteriaRows, wageByGrade, criteriaResult, labor, statement, alpha, beta, alphaBeta, Y, ratiosByItem } = await runTrafficCalculation(input);
  await consumeGeneration(uid);

  const 면적표시 = environmentCalc.formatArea(input.사업면적);
  const 과업기간표시 = environmentCalc.formatPeriod(과업기간일수);
  const 추가요구사항 = sanitizeExtraClauses(data.추가요구사항);
  const 문단수정 = sanitizeParagraphEdits(data.문단수정);

  const [xlsxBuf, hwpxBuf] = await Promise.all([
    buildTrafficExcel({ 용역명, 발주기관명, 과업대상지, 면적표시, 과업기간표시, input, criteriaRows, wageByGrade, criteriaResult, labor, statement, alpha, beta, alphaBeta, Y, ratiosByItem }),
    buildTrafficDirective({ 용역명, 발주기관명, 과업대상지, 면적표시, 과업기간표시, 과업기간일수, 주용도: input.건축물용도, 추가요구사항, 문단수정, criteriaRows, criteriaResult }),
  ]);

  return {
    fileBaseName: 용역명,
    도급예정액: statement.도급예정액,
    statement,
    xlsxBase64: xlsxBuf.toString("base64"),
    hwpxBase64: hwpxBuf.toString("base64"),
  };
});

// 미리보기 — 특약사항(선택 항목)을 보여주려면 criteriaRows/criteriaResult가 필요해서 다른
// 바구니와 달리 Firestore 계산을 한 번 거친다(이용권은 그대로 안 깎임).
exports.previewTrafficDirective = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const data = request.data || {};
  const 용역명 = String(data.용역명 || "").trim();
  const 발주기관명 = String(data.발주기관명 || "").trim();
  const 과업대상지 = String(data.과업대상지 || "").trim();
  const 과업기간일수 = Number(data.과업기간일수);
  if (!용역명 || !발주기관명 || !과업대상지) {
    throw new HttpsError("invalid-argument", "용역명·발주기관명·과업대상지를 모두 입력해주세요.");
  }
  if (!Number.isFinite(과업기간일수) || 과업기간일수 <= 0) {
    throw new HttpsError("invalid-argument", "과업기간(일수)을 올바르게 입력해주세요.");
  }

  const input = assertTrafficInput(data);
  const { criteriaRows, criteriaResult } = await runTrafficCalculation(input);
  const 면적표시 = environmentCalc.formatArea(input.사업면적);
  const 과업기간표시 = environmentCalc.formatPeriod(과업기간일수);
  const 추가요구사항 = sanitizeExtraClauses(data.추가요구사항);
  const 문단수정 = sanitizeParagraphEdits(data.문단수정);

  const hwpxBuf = await buildTrafficDirective({
    용역명, 발주기관명, 과업대상지, 면적표시, 과업기간표시, 과업기간일수, 주용도: input.건축물용도, 추가요구사항, 문단수정, criteriaRows, criteriaResult,
  });
  return { previewText: await extractReadableText(hwpxBuf) };
});

// ── 상수도관망 세척 대행비 산정 ──────────────────────────────────────────────
// "상수도관망 관리" 품셈집 제2장 1:1 대응. 환경·교통과 달리 ① 환산계수가 300m/식 단위별로
// 2종류로 갈리고, ② 관경·적용공법(플러싱/피그·맥동류세척/기타공법)이라는 별도의 보정계수 축이
// 하나 더 있다 — 원본 품셈표 "투입인원수 산정기준" 셀을 사용자가 직접 확인해준 값을 그대로
// 포팅함(2026-11-23). 추가 요구사항(AI 자유조항) 삽입 기능은 이번 범위에서는 아직 안 만듦.
function assertPipeCleaningInput(data) {
  const 세척연장 = Number(data && data.세척연장);
  if (!Number.isFinite(세척연장) || 세척연장 <= 0) {
    throw new HttpsError("invalid-argument", "세척연장(m)을 올바르게 입력해주세요.");
  }
  const 관경 = Number(data && data.관경);
  if (!Number.isFinite(관경) || 관경 <= 0) {
    throw new HttpsError("invalid-argument", "관경(mm)을 올바르게 입력해주세요.");
  }
  const 적용공법 = data && data.적용공법;
  if (!pipeCleaningCalc.METHODS.includes(적용공법)) {
    throw new HttpsError("invalid-argument", `적용공법을 올바르게 선택해주세요. (${pipeCleaningCalc.METHODS.join("/")})`);
  }
  return {
    세척연장, 관경, 적용공법,
    rates: data && data.rates ? data.rates : {},
    조정항목: sanitizeAdjustments(data && data.조정항목),
  };
}

async function runPipeCleaningCalculation(input) {
  const db = admin.firestore();
  const [criteriaRows, wageByGrade] = await Promise.all([
    pipeCleaningCalc.fetchCriteriaRows(db),
    pipeCleaningCalc.fetchWageByGrade(db),
  ]);
  let criteriaResult = pipeCleaningCalc.computeCriteriaResult(criteriaRows, input.세척연장, input.관경, input.적용공법);
  let adjustmentNotes = [];
  let ratiosByItem = {};
  if (input.조정항목 && input.조정항목.length) {
    const baseLabor = pipeCleaningCalc.computeLaborCost(criteriaResult, wageByGrade);
    const applied = applyItemAdjustments(criteriaResult, baseLabor.rows, input.조정항목);
    criteriaResult = applied.criteriaResult;
    adjustmentNotes = applied.notes;
    ratiosByItem = applied.ratiosByItem;
  }
  const labor = pipeCleaningCalc.computeLaborCost(criteriaResult, wageByGrade);
  const statement = environmentCalc.computeStatement(labor.직접인건비, input.rates);
  return { criteriaRows, wageByGrade, criteriaResult, labor, statement, adjustmentNotes, ratiosByItem };
}

// 미리보기 — 금액 계산만 돌려준다(파일 생성 없음, AI 호출 없음이라 포인트 과금도 없음).
exports.calculatePipeCleaningFee = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const input = assertPipeCleaningInput(request.data);
  const { criteriaRows, labor, statement, adjustmentNotes } = await runPipeCleaningCalculation(input);

  const technicalRows = labor.rows
    .map((r, i) => ({
      업무구분: r.업무구분, 세부항목: r.세부항목, 단위: r.단위, grades: r.grades, 기간: r.기간, 계: r.계,
      정의: criteriaRows[i] && criteriaRows[i].정의,
      조정됨: !!r.조정됨, 조정사유: r.조정사유,
    }))
    .filter((r) => r.계 > 0 || r.조정됨);

  return { technicalRows, 직접인건비: labor.직접인건비, statement, adjustmentNotes };
});

// 등급이 5개(고급/중급/초급기술자 + 중급/초급숙련기술자)다. VLOOKUP 열번호는 "건설"(5번째
// 열) — 옛 코드가 환경 코드를 복붙한 흔적으로 "환경"(6번째 열)에 고정돼 있던 버그가 있었다
// (2026-12 내역서 서식 라이브러리 검증 중 발견, §운영코드 교체에서 바로잡음).
async function buildPipeCleaningExcel({
  용역명,
  발주기관명,
  과업대상지,
  세척연장표시,
  과업기간표시,
  input,
  criteriaRows,
  wageByGrade,
  criteriaResult,
  labor,
  statement,
  ratiosByItem = {},
}) {
  const ExcelJS = require("exceljs");
  const PIPE_SECTOR_COL = 5; // 노임단가표 "건설" 열(VLOOKUP 열번호) — pipeCleaningCalc.WAGE_FIELD와 일치
  const FACTOR_SHEET = "6.보정계수·환산계수 산출";
  const INSURANCE_SHEET = "9.엔지니어링공제비";

  const RULE_LABEL = { 1: "규칙1 (L/300)", 2: "규칙2 ((L/300)^0.7)" };
  const D = pipeCleaningCalc.diameterFactor(input.관경);
  const methodFactor = pipeCleaningCalc.METHOD_FACTOR[input.적용공법];
  const factorRows = criteriaRows.map((row, i) => {
    const notes = [`환산계수 ${RULE_LABEL[row.환산계수] || row.환산계수}`];
    if (row.보정관경) notes.push(`관경보정×${D}`);
    const methodApplies =
      (input.적용공법 === "플러싱" && row.보정플러싱) ||
      (input.적용공법 === "피그및맥동류세척" && row.보정피그맥동류) ||
      (input.적용공법 === "기타공법" && row.보정기타공법);
    if (methodApplies) notes.push(`공법보정×${methodFactor}`);
    const entry = {
      업무구분: `${row.업무구분} - ${row.세부항목}`,
      환산계수: criteriaResult[i].환산계수,
      보정계수: criteriaResult[i].보정계수,
      비고: notes.join(" + "),
    };
    pipeCleaningCalc.GRADES.forEach((g) => {
      entry[`기준_${g}`] = row.grades[g] || "";
      entry[`최종_${g}`] = criteriaResult[i].grades[g] || "";
    });
    return entry;
  });

  const 사업조건 = [
    { 항목: "세척연장", 값: 세척연장표시 },
    { 항목: "관경", 값: `${input.관경}mm` },
    { 항목: "적용공법", 값: input.적용공법 },
  ];
  const 적용계수 = [
    { 항목: "환산계수 규칙1 α (300m 단위)", 값: pipeCleaningCalc.computeAlpha(1, input.세척연장), 설명: "L/300" },
    { 항목: "환산계수 규칙2 α (식 단위)", 값: pipeCleaningCalc.computeAlpha(2, input.세척연장), 설명: "(L/300)^0.7" },
    { 항목: "관경보정계수 D", 값: D, 설명: "300<관경≤600 → 1.2" },
    { 항목: `공법보정계수(${input.적용공법})`, 값: methodFactor, 설명: "해당 보정이 걸린 과업에만 곱함" },
  ];
  const 과업별시작행 = excelLib.factorSheetTaskStartRow(사업조건.length, 적용계수.length);

  const laborItems = criteriaRows.map((row, i) => ({
    업무구분: `${row.업무구분.replace(/^\d+\.\s*/, "")} - ${row.세부항목}`,
    단위: row.단위,
    기간: labor.rows[i].기간 || 1,
    counts: row.grades,
    환산계수: excelLib.formulaCell(`'${FACTOR_SHEET}'!B${과업별시작행 + i}`, factorRows[i].환산계수),
    보정계수: adjustedFactorCell(`'${FACTOR_SHEET}'!C${과업별시작행 + i}`, factorRows[i].보정계수, ratiosByItem[row.업무구분]),
    조정됨: ratiosByItem[row.업무구분] != null,
  }));
  const { rows: pipeLaborRows, 직접인건비 } = excelLib.buildLaborRows(laborItems, pipeCleaningCalc.GRADES, wageByGrade, PIPE_SECTOR_COL, 3, {}, { splitFactors: true });
  const pipeMoneyCol = excelLib.gradeColLetter(pipeCleaningCalc.GRADES.length + 4);
  const laborRange = `${pipeMoneyCol}3:${pipeMoneyCol}${2 + laborItems.length}`;

  const { rates } = statement;
  const byType = Object.fromEntries(statement.rows.map((r) => [r.공종, r.금액]));
  const 직접경비 = rates.직접경비;
  const 제경비 = byType["제경비"];
  const 기술료 = byType["기술료"];
  const 소계 = 직접인건비 + 직접경비 + 제경비 + 기술료;
  const 손해공제비기본값 = byType["손해공제비"];
  const 합계 = 소계 + 손해공제비기본값;
  const 부가세 = byType["부가가치세"];
  const 총용역비 = statement.도급예정액;

  const today = new Date();
  const 연도 = `${today.getFullYear()}년`;
  const 작성연월 = `${today.getFullYear()}년 ${today.getMonth() + 1}월`;

  const wb = new ExcelJS.Workbook();

  excelLib.buildCoverPageSheet(wb.addWorksheet("1.설계표지"), { 연도, 용역명, 발주기관명 });

  excelLib.buildSummarySheet(wb.addWorksheet("2.갑지"), {
    용역명,
    작성연월,
    사업위치: 과업대상지,
    사업개요: [`세척연장 : ${세척연장표시}`, `관경 : ${input.관경}mm`, `적용공법 : ${input.적용공법}`],
    사업기간: 과업기간표시,
    총용역비: excelLib.formulaCell("'3.총괄'!K22", 총용역비),
    순용역비: excelLib.formulaCell("'3.총괄'!K18", 합계),
    부가가치세: excelLib.formulaCell("'3.총괄'!K20", 부가세),
    발주기관명,
  });

  excelLib.buildOverallSheet(wb.addWorksheet("3.총괄"), {
    용역명,
    rows: [
      { label: "1. 직접인건비", 노무비: excelLib.formulaCell(`SUM('5.투입인원수 산정'!${laborRange})`, 직접인건비), 합계금액: excelLib.formulaCell("F4", 직접인건비) },
      { label: "2. 직접경비", 경비금액: excelLib.formulaCell("'7.경비'!F6", 직접경비), 합계금액: excelLib.formulaCell("J6", 직접경비) },
      { label: "3. 제경비", 합계금액: excelLib.formulaCell("K4*110/100", 제경비), 비고: `직접인건비×${rates.제경비율}%` },
      { label: "4. 기술료", 합계금액: excelLib.formulaCell("(K4+K8)*20/100", 기술료), 비고: `(직접인건비+제경비)×${rates.기술료율}%` },
      { label: "소   계", 합계금액: excelLib.formulaCell("SUM(K4:K10)", 소계), bold: true },
      { label: "5. 손해배상공제료", 합계금액: excelLib.formulaCell(`'${INSURANCE_SHEET}'!B5`, 손해공제비기본값), 비고: "엔지니어링공제조합 견적 반영" },
      { label: "6. 절   사", 합계금액: 0, 비고: "미적용(정책 미정)" },
      { label: "합   계", 합계금액: excelLib.formulaCell("SUM(K12:K16)", 합계), bold: true },
      { label: "7. 부가가치세", 합계금액: excelLib.formulaCell("K18*10/100", 부가세), 비고: `합계×${rates.부가세율}%` },
      { label: "총 용 역 비", 합계금액: excelLib.formulaCell("K18+K20", 총용역비), bold: true },
    ],
  });

  const unitPriceItemDefs = criteriaResult.map((row, i) => ({
    품목명: `${row.업무구분} ${row.세부항목}`,
    기간: labor.rows[i].기간 || 1,
    등급별: pipeCleaningCalc.GRADES.filter((g) => row.grades[g] > 0).map((g) => ({
      등급: g,
      인원: excelLib.formulaCell(laborSheetCellRefSplit(pipeCleaningCalc.GRADES, g, i), row.grades[g]),
    })),
    조정됨: row.조정됨,
  }));
  excelLib.buildUnitPriceListSheet(wb.addWorksheet("4.일위대가"), {
    items: excelLib.buildUnitPriceItems(unitPriceItemDefs, wageByGrade, PIPE_SECTOR_COL),
  });

  const pipeLaborSheet = wb.addWorksheet("5.투입인원수 산정");
  excelLib.buildLaborEstimateSheet(pipeLaborSheet, { GRADES: pipeCleaningCalc.GRADES, rows: pipeLaborRows, splitFactors: true });
  excelLib.embedReferenceImages(wb, pipeLaborSheet, {
    buffers: readCriteriaImages("pipecleaning", "투입인원수_산정기준"),
    startCol: nextFreeCol(pipeLaborSheet), row: 0, width: 420, height: 594,
  });

  const pipeFactorSheet = wb.addWorksheet(FACTOR_SHEET);
  const factorSheetResult = excelLib.buildFactorSheet(pipeFactorSheet, {
    사업조건,
    적용계수,
    과업별적용: {
      columns: [
        { key: "업무구분", type: "name", header: "업 무 구 분" },
        { key: "환산계수", type: "qty", header: "환산계수" },
        { key: "보정계수", type: "qty", header: "보정계수" },
        { key: "비고", type: "note", header: "비 고" },
        ...pipeCleaningCalc.GRADES.map((g) => ({ key: `기준_${g}`, type: "qty", header: `${g}\n(기준)` })),
        ...pipeCleaningCalc.GRADES.map((g) => ({ key: `최종_${g}`, type: "qty", header: `${g}\n(최종)` })),
      ],
      rows: factorRows,
    },
  });
  if (factorSheetResult.과업별시작행 !== 과업별시작행) {
    throw new Error(`"5.투입인원수 산정"이 참조한 행(${과업별시작행})과 실제 "${FACTOR_SHEET}" 레이아웃이 어긋났다.`);
  }
  excelLib.embedReferenceImages(wb, pipeFactorSheet, {
    buffers: readCriteriaImages("pipecleaning", "환산계수_보정계수"),
    startCol: nextFreeCol(pipeFactorSheet), row: 0, width: 420, height: 594,
  });

  excelLib.buildListSheet(wb.addWorksheet("7.경비"), {
    title: "단   가   산   출   서",
    columns: [
      { key: "항목", type: "name", header: "항 목" },
      { key: "산출내역", type: "spec", header: "산 출 내 역", width: 32 },
      { key: "수량", type: "qty", header: "수 량" },
      { key: "단위", type: "unit", header: "단 위" },
      { key: "단가", type: "amount", header: "단 가" },
      { key: "금액", type: "amount", header: "금 액" },
    ],
    rows: buildDirectExpenseRows(직접경비, ["제출도서 인쇄비", "홍보비", "현장조사 경비"]),
    totalColumns: ["금액"],
  });

  const wageTable = await environmentCalc.fetchWageTableRows(admin.firestore());
  const wageSheet = wb.addWorksheet("8.노임단가");
  excelLib.buildListSheet(wageSheet, {
    title: "노   임   단   가",
    columns: [
      { key: "직종명", type: "name", header: "직 종 명", width: 14 },
      ...["기계설비", "전기", "정보통신", "건설", "환경", "원자력", "기타"].map((f) => ({ key: f, type: "amount", header: f, width: 12 })),
    ],
    rows: wageTable,
    totalColumns: [],
  });
  // 인쇄 영역(파란 테두리) 바로 옆 열에 노임단가의 근거가 된 협회 공표문을 이미지로 붙여넣는다
  // — 인쇄 영역 밖이라 출력에는 안 나오고 화면에서만 참고용으로 보인다(2026-12-06). 표(직종명
  // +7개 분야, H열까지) 바로 옆 I열에 붙여서 인쇄 영역 경계와 바로 닿게 한다(2027-01-02).
  excelLib.embedReferenceImage(wb, wageSheet, { buffer: readWageNoticeImage(), col: 8, row: 0, width: 480, height: 679 });

  excelLib.buildEngineeringInsuranceSheet(wb.addWorksheet(INSURANCE_SHEET), { 견적액: 손해공제비기본값 });

  // 내용이 들어간 부분만 깔끔하게 보이도록, 전 탭에 "인쇄 영역 + 페이지 나누기 미리보기"를
  // 일괄 적용한다(개별 빌더는 안 건드림 — lastRow/lastColumn으로 자동 계산, 2026-12-06).
  wb.eachSheet((ws) => excelLib.applyCleanPrintFrame(ws));

  return Buffer.from(await wb.xlsx.writeBuffer());
}

// 관로세척 과업지시서: "Ⅲ. 과업의 범위 및 내용" 마지막 항목("○ 성과보고서 작성") 바로 뒤,
// "Ⅳ. 과업수행 시 유의사항" 앞에 끼워넣는다. 관경·적용공법은 계산에는 쓰이지만 지금까지 문서
// 본문 어디에도 적히지 않았던 값이라(토큰 목록에 없음), 이번 과업에 실제로 적용되는 조건을
// 특약사항으로 명시한다(2026-12-06).
// 2026-12-27 과업지시서 형태 통일 작업으로 "Ⅲ.상수도관망 세척용역 세부 과업지시서"의 개조식
// 불릿("○ 성과보고서 작성")을 서술형 문장으로 다시 썼기 때문에, 특약사항 앵커도 바뀐 문구에
// 맞춰 갱신해야 한다 — 안 그러면 indexOf가 못 찾아 특약사항이 조용히 안 들어간다.
function buildPipeCleaningSpecialTermsXml({ 관경, 적용공법 }) {
  const item = `본 과업은 관경 ${Number(관경).toLocaleString("ko-KR")}mm 구간을 대상으로 "${적용공법}" 공법을 적용하여 수행한다.`;
  const heading = hwpxBodyParagraph({ paraPrIDRef: "37", styleIDRef: "0", charPrIDRef: "37", text: "○ 세부 과업 특약사항" });
  const body = hwpxBodyParagraph({ paraPrIDRef: "37", styleIDRef: "0", charPrIDRef: "1", text: `   - ${item}` });
  return heading + body;
}

// Ⅳ.예정공정표: "업무구분(중구분)" 행은 pipecleaning의 criteria 데이터(업무구분 필드)에서
// 실제로 쓰는 6개 그룹을 번호 순서 그대로 가져온다 — serviceBlueprint/pipecleaning/data/criteria/
// *.json 전부가 "1. 조사"~"6. 보고서 작성" 중 하나로 라벨링돼 있다. 가중치는 세부 품셈 공수
// 배분까지는 반영하지 않은 대략치("간략하게라도")로, 관세척 작업(5번) 비중을 가장 크게 둔다.
const PIPECLEANING_SCHEDULE_CATEGORIES = [
  "1. 조사", "2. 관세척 계획 수립", "3. 관내 촬영", "4. 수질 및 수압 측정", "5. 관세척 작업", "6. 보고서 작성",
];
const PIPECLEANING_SCHEDULE_WEIGHTS = [10, 15, 10, 10, 45, 10];
// 템플릿(directive.hwpx) secPr 기준 usable width = pagePr.width(61200) - margin.left/right(9000×2) = 43200.
const PIPECLEANING_USABLE_WIDTH = 43200;
async function buildPipeCleaningDirective({ 용역명, 발주기관명, 과업대상지, 세척연장표시, 과업기간표시, 과업기간일수, 관경, 적용공법, 추가요구사항, 문단수정 }) {
  const templatePath = path.join(__dirname, "serviceBlueprint", "pipecleaning", "templates", "directive.hwpx");
  const zip = await JSZip.loadAsync(fs.readFileSync(templatePath));
  const sectionNames = Object.keys(zip.files).filter((n) => /^Contents\/section\d+\.xml$/i.test(n));

  const today = new Date().toISOString().slice(0, 10);
  const valueByToken = {
    "용역명": 용역명,
    "날짜": today,
    "발주기관명": 발주기관명,
    "과업대상지": 과업대상지,
    "세척연장": 세척연장표시,
    "과업기간": 과업기간표시,
  };
  const specialTermsXml = buildPipeCleaningSpecialTermsXml({ 관경, 적용공법 });
  // 2026-12-29: 사용자가 한글로 이 템플릿을 수정·저장하며 borderFill id=4/5가 본문에서
  // "미사용"으로 간주돼 한글이 지우거나 다른 용도로 재활용함(교통영향평가와 동일 패턴) — gold
  // 정의를 새 id=5(빈칸)/6(채움)으로 header.xml에 복원하고 여기서도 그 번호로 맞췄다.
  const { xml: scheduleTableXml } = scheduleTableLib.buildScheduleTableXml({
    categories: PIPECLEANING_SCHEDULE_CATEGORIES,
    totalDays: 과업기간일수,
    weights: PIPECLEANING_SCHEDULE_WEIGHTS,
    usableWidth: PIPECLEANING_USABLE_WIDTH,
    emptyBorderFillIDRef: "5",
    filledBorderFillIDRef: "6",
    tblBorderFillIDRef: "5",
  });

  for (const name of sectionNames) {
    let xml = await zip.file(name).async("string");
    xml = applyParagraphEdits(xml, 문단수정);
    xml = applyGenericExtraClauses(xml, 추가요구사항);
    xml = insertAfterParagraphText(xml, "나. 성과보고서를 작성한다.", specialTermsXml);
    xml = insertAfterParagraphText(xml, "Ⅳ. 예정공정표", scheduleTableXml, { last: true });
    xml = xml.replace(/\{\{([^}]+)\}\}/g, (m, token) => {
      const value = valueByToken[token.trim()];
      return value != null ? escapeXml(value) : m;
    });
    zip.file(name, xml);
  }

  return zip.generateAsync({ type: "nodebuffer" });
}

exports.generatePipeCleaningDocuments = onCall({ memory: "512MiB", timeoutSeconds: 60 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const data = request.data || {};
  const 용역명 = String(data.용역명 || "").trim();
  const 발주기관명 = String(data.발주기관명 || "").trim();
  const 과업대상지 = String(data.과업대상지 || "").trim();
  const 과업기간일수 = Number(data.과업기간일수);
  if (!용역명 || !발주기관명 || !과업대상지) {
    throw new HttpsError("invalid-argument", "용역명·발주기관명·과업대상지를 모두 입력해주세요.");
  }
  if (!Number.isFinite(과업기간일수) || 과업기간일수 <= 0) {
    throw new HttpsError("invalid-argument", "과업기간(일수)을 올바르게 입력해주세요.");
  }

  const input = assertPipeCleaningInput(data);
  const { criteriaRows, wageByGrade, criteriaResult, labor, statement, ratiosByItem } = await runPipeCleaningCalculation(input);
  await consumeGeneration(uid);

  const 세척연장표시 = pipeCleaningCalc.formatLength(input.세척연장);
  const 과업기간표시 = environmentCalc.formatPeriod(과업기간일수);

  const 추가요구사항 = sanitizeExtraClauses(data.추가요구사항);
  const 문단수정 = sanitizeParagraphEdits(data.문단수정);
  const [xlsxBuf, hwpxBuf] = await Promise.all([
    buildPipeCleaningExcel({ 용역명, 발주기관명, 과업대상지, 세척연장표시, 과업기간표시, input, criteriaRows, wageByGrade, criteriaResult, labor, statement, ratiosByItem }),
    buildPipeCleaningDirective({ 추가요구사항, 문단수정, 용역명, 발주기관명, 과업대상지, 세척연장표시, 과업기간표시, 과업기간일수, 관경: input.관경, 적용공법: input.적용공법 }),
  ]);

  return {
    fileBaseName: 용역명,
    도급예정액: statement.도급예정액,
    statement,
    xlsxBase64: xlsxBuf.toString("base64"),
    hwpxBase64: hwpxBuf.toString("base64"),
  };
});

// 미리보기 — 과업지시서에 필요한 값이 전부 입력값에서 바로 나와서 Firestore 계산 없이도 된다.
exports.previewPipeCleaningDirective = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const data = request.data || {};
  const 용역명 = String(data.용역명 || "").trim();
  const 발주기관명 = String(data.발주기관명 || "").trim();
  const 과업대상지 = String(data.과업대상지 || "").trim();
  const 과업기간일수 = Number(data.과업기간일수);
  if (!용역명 || !발주기관명 || !과업대상지) {
    throw new HttpsError("invalid-argument", "용역명·발주기관명·과업대상지를 모두 입력해주세요.");
  }
  if (!Number.isFinite(과업기간일수) || 과업기간일수 <= 0) {
    throw new HttpsError("invalid-argument", "과업기간(일수)을 올바르게 입력해주세요.");
  }

  const input = assertPipeCleaningInput(data);
  const 세척연장표시 = pipeCleaningCalc.formatLength(input.세척연장);
  const 과업기간표시 = environmentCalc.formatPeriod(과업기간일수);

  const 추가요구사항 = sanitizeExtraClauses(data.추가요구사항);
  const 문단수정 = sanitizeParagraphEdits(data.문단수정);
  const hwpxBuf = await buildPipeCleaningDirective({ 추가요구사항, 문단수정,
    용역명, 발주기관명, 과업대상지, 세척연장표시, 과업기간표시, 과업기간일수, 관경: input.관경, 적용공법: input.적용공법,
  });
  return { previewText: await extractReadableText(hwpxBuf) };
});

// 도로(실시설계) 전용 바구니였던 road_detail 모듈은 2026-12-13에 road(아래 §도로 섹션)의
// variant "detail"로 병합됐다 — 계산 로직·입력검증·엑셀/과업지시서 조립이 전부 아래 road 섹션의
// assertRoadInput/runRoadCalculation/buildRoadExcel/buildRoadDirective로 통합됐으므로, 여기엔
// 그 섹션에서도 재사용하는 공용 상수만 남겨둔다.
const ROAD_SECTOR_COL = 5; // 노임단가표 "건설" 열(VLOOKUP 열번호) — roadCalc.WAGE_FIELD와 일치
const ROAD_FACTOR_SHEET = "6.보정계수·환산계수 산출";
const ROAD_INSURANCE_SHEET = "9.엔지니어링공제비";


// ── 용역청사진: 사후환경영향조사 대행비 산정(§21, 2026-12-08) ──────────────────
// 면사업/선사업 × 공사중/운영중 4변형(variant)을 전부 postEiaCalc.js 하나가 처리한다(§22 설계
// 메모 참고 — 업무정의가 4종 동일해 바구니 UI도 하나로 합쳤다). 부록Ⅱ(업종코드별 기준면적·
// 기준길이) 조회가 추가로 필요하다는 점이 다른 바구니와 다르다.
function postEiaVariant(사업유형, 진행단계) {
  const area = 사업유형 === "면사업";
  return 진행단계 === "공사중" ? (area ? "construction_area" : "construction_linear") : (area ? "operation_area" : "operation_linear");
}

function assertPostEiaInput(data) {
  const d = data || {};
  if (!["면사업", "선사업"].includes(d.사업유형)) {
    throw new HttpsError("invalid-argument", "사업유형을 '면사업' 또는 '선사업' 중에서 선택해주세요.");
  }
  if (!["공사중", "운영중"].includes(d.진행단계)) {
    throw new HttpsError("invalid-argument", "진행단계를 '공사중' 또는 '운영중' 중에서 선택해주세요.");
  }
  const 업종코드 = String(d.업종코드 || "").trim();
  if (!업종코드) {
    throw new HttpsError("invalid-argument", "환경영향평가 대상사업 기준규모(부록Ⅱ) 업종코드를 선택해주세요.");
  }
  let scale;
  if (d.사업유형 === "면사업") {
    scale = Number(d.대상면적);
    if (!Number.isFinite(scale) || scale <= 0) {
      throw new HttpsError("invalid-argument", "대상면적(㎡)을 올바르게 입력해주세요.");
    }
  } else {
    const 신설길이 = Math.max(0, Number(d.신설길이) || 0);
    const 확장길이 = Math.max(0, Number(d.확장길이) || 0);
    if (신설길이 <= 0 && 확장길이 <= 0) {
      throw new HttpsError("invalid-argument", "신설길이 또는 확장길이(㎞) 중 하나는 0보다 커야 합니다.");
    }
    scale = 신설길이 + 0.4 * 확장길이;
  }
  const 조사기간 = Number(d.조사기간);
  if (!Number.isFinite(조사기간) || 조사기간 <= 0) {
    throw new HttpsError("invalid-argument", "사후환경영향조사 조사기간(년)을 올바르게 입력해주세요.");
  }
  const 조사횟수 = Number(d.조사횟수);
  if (!Number.isFinite(조사횟수) || 조사횟수 <= 0) {
    throw new HttpsError("invalid-argument", "동ㆍ식물상 연간 조사횟수(회)를 올바르게 입력해주세요.");
  }
  if (!["1등급", "2·3등급"].includes(d.등급)) {
    throw new HttpsError("invalid-argument", "생태ㆍ자연도 등급을 선택해주세요.");
  }
  return {
    variant: postEiaVariant(d.사업유형, d.진행단계),
    사업유형: d.사업유형,
    진행단계: d.진행단계,
    업종코드,
    scale,
    조사기간,
    조사횟수,
    등급: d.등급,
    rates: d.rates ? d.rates : {},
    조정항목: sanitizeAdjustments(d.조정항목),
  };
}

async function runPostEiaCalculation(input) {
  const db = admin.firestore();
  const [criteriaRows, wageByGrade, threshold] = await Promise.all([
    postEiaCalc.fetchCriteriaRows(db, input.variant),
    postEiaCalc.fetchWageByGrade(db),
    postEiaCalc.fetchScaleThreshold(db, input.업종코드),
  ]);
  const isHarbor = postEiaCalc.HARBOR_OUTER_FACILITY_CODES.includes(input.업종코드);
  let criteriaResult = postEiaCalc.computeCriteriaResult(
    criteriaRows, input.variant, input.scale, threshold.value, isHarbor,
    { 조사기간: input.조사기간, 조사횟수: input.조사횟수, 등급: input.등급 }
  );
  let adjustmentNotes = [];
  let ratiosByItem = {};
  if (input.조정항목 && input.조정항목.length) {
    const baseLabor = postEiaCalc.computeLaborCost(criteriaResult, wageByGrade);
    const applied = applyItemAdjustments(criteriaResult, baseLabor.rows, input.조정항목);
    criteriaResult = applied.criteriaResult;
    adjustmentNotes = applied.notes;
    ratiosByItem = applied.ratiosByItem;
  }
  const labor = postEiaCalc.computeLaborCost(criteriaResult, wageByGrade);
  const statement = environmentCalc.computeStatement(labor.직접인건비, input.rates);
  return { criteriaRows, wageByGrade, criteriaResult, labor, statement, threshold, isHarbor, adjustmentNotes, ratiosByItem };
}

exports.calculatePostEnvironmentalMonitoringFee = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const input = assertPostEiaInput(request.data);
  const { criteriaRows, labor, statement, adjustmentNotes } = await runPostEiaCalculation(input);

  const technicalRows = labor.rows
    .map((r, i) => ({
      업무구분: r.업무구분, 단위: r.단위, grades: r.grades, 기간: r.기간, 계: r.계,
      정의: criteriaRows[i] && criteriaRows[i].정의,
      조정됨: !!r.조정됨, 조정사유: r.조정사유,
    }))
    .filter((r) => r.계 > 0 || r.조정됨);

  return { technicalRows, 직접인건비: labor.직접인건비, statement, adjustmentNotes };
});

const POST_EIA_SECTOR_COL = 5; // 노임단가표 "건설" 열 — postEiaCalc.WAGE_FIELD와 일치
const POST_EIA_FACTOR_SHEET = "6.보정계수·환산계수 산출";
const POST_EIA_INSURANCE_SHEET = "9.엔지니어링공제비";

async function buildPostEiaExcel({
  용역명, 발주기관명, 과업대상지, 규모표시, 과업기간표시,
  input, criteriaRows, wageByGrade, criteriaResult, labor, statement, threshold,
  ratiosByItem = {},
}) {
  const ExcelJS = require("exceljs");

  const factorRows = criteriaRows.map((row, i) => {
    const entry = {
      업무구분: row.업무구분,
      환산계수: criteriaResult[i].환산계수,
      보정계수: criteriaResult[i].보정계수,
      비고: criteriaResult[i].비고,
    };
    postEiaCalc.GRADES.forEach((g) => {
      entry[`기준_${g}`] = row.grades[g] || "";
      entry[`최종_${g}`] = criteriaResult[i].grades[g] || "";
    });
    return entry;
  });

  const 사업조건 = [
    { 항목: "사업유형", 값: input.사업유형 },
    { 항목: "진행단계", 값: input.진행단계 },
    { 항목: "업종코드(부록Ⅱ)", 값: `${input.업종코드} (${threshold.example})` },
    { 항목: input.사업유형 === "면사업" ? "대상면적" : "노선연장(신설+0.4×확장)", 값: 규모표시 },
  ];
  const 적용계수 = [
    { 항목: "조사기간(Dy, 년)", 값: input.조사기간 },
    { 항목: "조사횟수(Nap, 회/년)", 값: input.조사횟수 },
    { 항목: "생태ㆍ자연도 등급 배수", 값: input.등급 === "1등급" ? 1.2 : 1.0, 설명: input.등급 },
  ];
  const 과업별시작행 = excelLib.factorSheetTaskStartRow(사업조건.length, 적용계수.length);

  const laborItems = criteriaRows.map((row, i) => ({
    업무구분: row.업무구분,
    단위: row.단위,
    기간: labor.rows[i].기간 || 1,
    counts: row.grades,
    환산계수: excelLib.formulaCell(`'${POST_EIA_FACTOR_SHEET}'!B${과업별시작행 + i}`, factorRows[i].환산계수),
    보정계수: adjustedFactorCell(`'${POST_EIA_FACTOR_SHEET}'!C${과업별시작행 + i}`, factorRows[i].보정계수, ratiosByItem[row.업무구분]),
    조정됨: ratiosByItem[row.업무구분] != null,
  }));
  const { rows: postEiaLaborRows, 직접인건비 } = excelLib.buildLaborRows(laborItems, postEiaCalc.GRADES, wageByGrade, POST_EIA_SECTOR_COL, 3, {}, { splitFactors: true });
  const postEiaMoneyCol = excelLib.gradeColLetter(postEiaCalc.GRADES.length + 4);
  const laborRange = `${postEiaMoneyCol}3:${postEiaMoneyCol}${2 + laborItems.length}`;

  const { rates } = statement;
  const byType = Object.fromEntries(statement.rows.map((r) => [r.공종, r.금액]));
  const 직접경비 = rates.직접경비;
  const 제경비 = byType["제경비"];
  const 기술료 = byType["기술료"];
  const 소계 = 직접인건비 + 직접경비 + 제경비 + 기술료;
  const 손해공제비기본값 = byType["손해공제비"];
  const 합계 = 소계 + 손해공제비기본값;
  const 부가세 = byType["부가가치세"];
  const 총용역비 = statement.도급예정액;

  const today = new Date();
  const 연도 = `${today.getFullYear()}년`;
  const 작성연월 = `${today.getFullYear()}년 ${today.getMonth() + 1}월`;

  const wb = new ExcelJS.Workbook();

  excelLib.buildCoverPageSheet(wb.addWorksheet("1.설계표지"), { 연도, 용역명, 발주기관명 });

  excelLib.buildSummarySheet(wb.addWorksheet("2.갑지"), {
    용역명,
    작성연월,
    사업위치: 과업대상지,
    사업개요: [`사업유형 : ${input.사업유형}(${input.진행단계})`, `규모 : ${규모표시}`],
    사업기간: 과업기간표시,
    총용역비: excelLib.formulaCell("'3.총괄'!K22", 총용역비),
    순용역비: excelLib.formulaCell("'3.총괄'!K18", 합계),
    부가가치세: excelLib.formulaCell("'3.총괄'!K20", 부가세),
    발주기관명,
  });

  excelLib.buildOverallSheet(wb.addWorksheet("3.총괄"), {
    용역명,
    rows: [
      { label: "1. 직접인건비", 노무비: excelLib.formulaCell(`SUM('5.투입인원수 산정'!${laborRange})`, 직접인건비), 합계금액: excelLib.formulaCell("F4", 직접인건비) },
      { label: "2. 직접경비", 경비금액: excelLib.formulaCell("'7.경비'!F6", 직접경비), 합계금액: excelLib.formulaCell("J6", 직접경비) },
      { label: "3. 제경비", 합계금액: excelLib.formulaCell("K4*110/100", 제경비), 비고: `직접인건비×${rates.제경비율}%` },
      { label: "4. 기술료", 합계금액: excelLib.formulaCell("(K4+K8)*20/100", 기술료), 비고: `(직접인건비+제경비)×${rates.기술료율}%` },
      { label: "소   계", 합계금액: excelLib.formulaCell("SUM(K4:K10)", 소계), bold: true },
      { label: "5. 손해배상공제료", 합계금액: excelLib.formulaCell(`'${POST_EIA_INSURANCE_SHEET}'!B5`, 손해공제비기본값), 비고: "엔지니어링공제조합 견적 반영" },
      { label: "6. 절   사", 합계금액: 0, 비고: "미적용(정책 미정)" },
      { label: "합   계", 합계금액: excelLib.formulaCell("SUM(K12:K16)", 합계), bold: true },
      { label: "7. 부가가치세", 합계금액: excelLib.formulaCell("K18*10/100", 부가세), 비고: `합계×${rates.부가세율}%` },
      { label: "총 용 역 비", 합계금액: excelLib.formulaCell("K18+K20", 총용역비), bold: true },
    ],
  });

  const unitPriceItemDefs = criteriaResult.map((row, i) => ({
    품목명: row.업무구분,
    기간: labor.rows[i].기간 || 1,
    등급별: postEiaCalc.GRADES.filter((g) => row.grades[g] > 0).map((g) => ({
      등급: g,
      인원: excelLib.formulaCell(laborSheetCellRefSplit(postEiaCalc.GRADES, g, i), row.grades[g]),
    })),
    조정됨: row.조정됨,
  }));
  excelLib.buildUnitPriceListSheet(wb.addWorksheet("4.일위대가"), {
    items: excelLib.buildUnitPriceItems(unitPriceItemDefs, wageByGrade, POST_EIA_SECTOR_COL),
  });

  const laborSheet = wb.addWorksheet("5.투입인원수 산정");
  excelLib.buildLaborEstimateSheet(laborSheet, { GRADES: postEiaCalc.GRADES, rows: postEiaLaborRows, splitFactors: true });
  excelLib.embedReferenceImages(wb, laborSheet, {
    buffers: readCriteriaImages("postEnvironmentalMonitoring", "투입인원수_산정기준", input.variant),
    startCol: nextFreeCol(laborSheet), row: 0, width: 420, height: 594,
  });

  const factorSheet = wb.addWorksheet(POST_EIA_FACTOR_SHEET);
  const factorSheetResult = excelLib.buildFactorSheet(factorSheet, {
    사업조건,
    적용계수,
    과업별적용: {
      columns: [
        { key: "업무구분", type: "name", header: "업 무 구 분" },
        { key: "환산계수", type: "qty", header: "환산계수" },
        { key: "보정계수", type: "qty", header: "보정계수" },
        { key: "비고", type: "note", header: "비 고", width: 28 },
        ...postEiaCalc.GRADES.map((g) => ({ key: `기준_${g}`, type: "qty", header: `${g}\n(기준)` })),
        ...postEiaCalc.GRADES.map((g) => ({ key: `최종_${g}`, type: "qty", header: `${g}\n(최종)` })),
      ],
      rows: factorRows,
    },
  });
  if (factorSheetResult.과업별시작행 !== 과업별시작행) {
    throw new Error(`"5.투입인원수 산정"이 참조한 행(${과업별시작행})과 실제 "${POST_EIA_FACTOR_SHEET}" 레이아웃이 어긋났다.`);
  }
  excelLib.embedReferenceImages(wb, factorSheet, {
    buffers: readCriteriaImages("postEnvironmentalMonitoring", "환산계수_보정계수", input.variant),
    startCol: nextFreeCol(factorSheet), row: 0, width: 420, height: 594,
  });

  excelLib.buildListSheet(wb.addWorksheet("7.경비"), {
    title: "단   가   산   출   서",
    columns: [
      { key: "항목", type: "name", header: "항 목" },
      { key: "산출내역", type: "spec", header: "산 출 내 역", width: 32 },
      { key: "수량", type: "qty", header: "수 량" },
      { key: "단위", type: "unit", header: "단 위" },
      { key: "단가", type: "amount", header: "단 가" },
      { key: "금액", type: "amount", header: "금 액" },
    ],
    rows: buildDirectExpenseRows(직접경비, ["제출도서 인쇄비", "홍보비", "현장조사 경비"]),
    totalColumns: ["금액"],
  });

  const wageTable = await environmentCalc.fetchWageTableRows(admin.firestore());
  const wageSheet = wb.addWorksheet("8.노임단가");
  excelLib.buildListSheet(wageSheet, {
    title: "노   임   단   가",
    columns: [
      { key: "직종명", type: "name", header: "직 종 명", width: 14 },
      ...["기계설비", "전기", "정보통신", "건설", "환경", "원자력", "기타"].map((f) => ({ key: f, type: "amount", header: f, width: 12 })),
    ],
    rows: wageTable,
    totalColumns: [],
  });
  // 표(직종명+7개 분야, H열까지) 바로 옆 I열에 붙인다 — 인쇄 영역도 이 이미지까지 포함하도록
  // L열까지 넓혀뒀다(excelReportLibrary.js의 applyCleanPrintFrame, "8.노임단가" 전용 여유 4칸
  // 참고, 2027-01-02 사용자 보고).
  excelLib.embedReferenceImage(wb, wageSheet, { buffer: readWageNoticeImage(), col: 8, row: 0, width: 480, height: 679 });

  excelLib.buildEngineeringInsuranceSheet(wb.addWorksheet(POST_EIA_INSURANCE_SHEET), { 견적액: 손해공제비기본값 });

  wb.eachSheet((ws) => excelLib.applyCleanPrintFrame(ws));

  return Buffer.from(await wb.xlsx.writeBuffer());
}

const POST_EIA_SCHEDULE_CATEGORIES = [
  "1. 사업의 개요 및 추진경위", "2. 항목별 사후환경영향조사 실시내용 및 조치", "3. 협의내용 관리ㆍ이행 현황",
  "4. 승인 또는 협의기관의 조사결과 및 조치내용(계획)", "5. 사후환경영향조사 결과 종합평가", "6. 부록",
];
const POST_EIA_SCHEDULE_WEIGHTS = [10, 45, 15, 10, 10, 10];
// 템플릿(construction_area.hwpx 등, 4 variant 공통) secPr 기준 usable width = pagePr.width(59530) - margin.left/right(5400×2) = 48730.
const POST_EIA_USABLE_WIDTH = 48730;
// 2026-12-28(두번째 세션) postEnvironmentalMonitoring 4개 템플릿을 pipecleaning 셸로 완전
// 재조립(header.xml 바이트 동일화, dam/waterworks/port/river와 같은 방식)하면서 앵커도 새
// 스타일 id 체계(paraPr=36, charPr=36, id=2)로 갱신.
async function buildPostEiaDirective({ variant, 용역명, 발주기관명, 과업대상지, 규모표시, 과업기간표시, 과업기간일수, 추가요구사항, 문단수정 }) {
  const templatePath = path.join(__dirname, "serviceBlueprint", "postEnvironmentalMonitoring", "templates", `${variant}.hwpx`);
  const zip = await JSZip.loadAsync(fs.readFileSync(templatePath));
  const sectionNames = Object.keys(zip.files).filter((n) => /^Contents\/section\d+\.xml$/i.test(n));

  const today = new Date().toISOString().slice(0, 10);
  const valueByToken = {
    "용역명": 용역명,
    "날짜": today,
    "발주기관명": 발주기관명,
    "과업대상지": 과업대상지,
    "면적": 규모표시,
    "과업기간": 과업기간표시,
  };

  let scheduleTableXml = "";
  if (Number.isFinite(과업기간일수) && 과업기간일수 > 0) {
    ({ xml: scheduleTableXml } = scheduleTableLib.buildScheduleTableXml({
      categories: POST_EIA_SCHEDULE_CATEGORIES,
      totalDays: 과업기간일수,
      weights: POST_EIA_SCHEDULE_WEIGHTS,
      usableWidth: POST_EIA_USABLE_WIDTH,
      // header.xml이 pipecleaning 걸로 완전 교체돼 borderFill도 pipecleaning 기본 체계(4=빈칸/
      // 5=채움색)를 그대로 쓴다(과거 61/62는 옛 header.xml 전용이었음, 더 이상 유효하지 않음).
      emptyBorderFillIDRef: "4",
      filledBorderFillIDRef: "5",
      tblBorderFillIDRef: "4",
    }));
  }

  for (const name of sectionNames) {
    let xml = await zip.file(name).async("string");
    xml = insertAfterParagraphText(xml, "Ⅳ. 예정공정표", scheduleTableXml, { last: true });
    xml = applyParagraphEdits(xml, 문단수정);
    xml = applyGenericExtraClauses(xml, 추가요구사항);
    xml = xml.replace(/\{\{([^}]+)\}\}/g, (m, token) => {
      const value = valueByToken[token.trim()];
      return value !=null ? escapeXml(value) : m;
    });
    zip.file(name, xml);
  }

  return zip.generateAsync({ type: "nodebuffer" });
}

exports.generatePostEnvironmentalMonitoringDocuments = onCall({ memory: "512MiB", timeoutSeconds: 60 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const data = request.data || {};
  const 용역명 = String(data.용역명 || "").trim();
  const 발주기관명 = String(data.발주기관명 || "").trim();
  const 과업대상지 = String(data.과업대상지 || "").trim();
  const 과업기간일수 = Number(data.과업기간일수);
  if (!용역명 || !발주기관명 || !과업대상지) {
    throw new HttpsError("invalid-argument", "용역명·발주기관명·과업대상지를 모두 입력해주세요.");
  }
  if (!Number.isFinite(과업기간일수) || 과업기간일수 <= 0) {
    throw new HttpsError("invalid-argument", "과업기간(일수)을 올바르게 입력해주세요.");
  }

  const input = assertPostEiaInput(data);
  const { criteriaRows, wageByGrade, criteriaResult, labor, statement, threshold, ratiosByItem } = await runPostEiaCalculation(input);
  await consumeGeneration(uid);

  const 규모표시 = postEiaCalc.formatScale(input.variant, input.scale);
  const 과업기간표시 = environmentCalc.formatPeriod(과업기간일수);

  const 추가요구사항 = sanitizeExtraClauses(data.추가요구사항);
  const 문단수정 = sanitizeParagraphEdits(data.문단수정);
  const [xlsxBuf, hwpxBuf] = await Promise.all([
    buildPostEiaExcel({ 용역명, 발주기관명, 과업대상지, 규모표시, 과업기간표시, input, criteriaRows, wageByGrade, criteriaResult, labor, statement, threshold, ratiosByItem }),
    buildPostEiaDirective({ 추가요구사항, 문단수정, variant: input.variant, 용역명, 발주기관명, 과업대상지, 규모표시, 과업기간표시, 과업기간일수 }),
  ]);

  return {
    fileBaseName: 용역명,
    도급예정액: statement.도급예정액,
    statement,
    xlsxBase64: xlsxBuf.toString("base64"),
    hwpxBase64: hwpxBuf.toString("base64"),
  };
});

// 미리보기 — variant가 입력값만으로 정해져서 Firestore 계산 없이도 된다.
exports.previewPostEiaDirective = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const data = request.data || {};
  const 용역명 = String(data.용역명 || "").trim();
  const 발주기관명 = String(data.발주기관명 || "").trim();
  const 과업대상지 = String(data.과업대상지 || "").trim();
  const 과업기간일수 = Number(data.과업기간일수);
  if (!용역명 || !발주기관명 || !과업대상지) {
    throw new HttpsError("invalid-argument", "용역명·발주기관명·과업대상지를 모두 입력해주세요.");
  }
  if (!Number.isFinite(과업기간일수) || 과업기간일수 <= 0) {
    throw new HttpsError("invalid-argument", "과업기간(일수)을 올바르게 입력해주세요.");
  }

  const input = assertPostEiaInput(data);
  const 규모표시 = postEiaCalc.formatScale(input.variant, input.scale);
  const 과업기간표시 = environmentCalc.formatPeriod(과업기간일수);

  const 추가요구사항 = sanitizeExtraClauses(data.추가요구사항);
  const 문단수정 = sanitizeParagraphEdits(data.문단수정);
  const hwpxBuf = await buildPostEiaDirective({ 추가요구사항, 문단수정, variant: input.variant, 용역명, 발주기관명, 과업대상지, 규모표시, 과업기간표시, 과업기간일수 });
  return { previewText: await extractReadableText(hwpxBuf) };
});

// ── 용역청사진: 설계의 안전성 검토(DFS) 대행비 산정(§22, 2026-12-09) ──────────────────
// 토목/건축 2변형을 dfsCalc.js 하나가 처리한다(postEiaCalc와 동일한 설계 이유 — 업무정의가
// 동일해 바구니 UI도 하나로 합쳤다). 시설물유형 분류표(보정계수㉮) 조회가 추가로 필요하다.
function assertDfsInput(data) {
  const d = data || {};
  if (!["토목", "건축"].includes(d.분야)) {
    throw new HttpsError("invalid-argument", "분야를 '토목' 또는 '건축' 중에서 선택해주세요.");
  }
  const variant = d.분야 === "토목" ? "civil" : "building";
  const 공사비 = Number(d.공사비);
  if (!Number.isFinite(공사비) || 공사비 <= 0) {
    throw new HttpsError("invalid-argument", "공사비(억원)를 올바르게 입력해주세요.");
  }
  const 시설물유형ID = String(d.시설물유형ID || "").trim();
  if (!시설물유형ID) {
    throw new HttpsError("invalid-argument", "시설물의 종류를 선택해주세요.");
  }
  const 교육협의횟수 = Number(d.교육협의횟수);
  if (!Number.isFinite(교육협의횟수) || 교육협의횟수 <= 0) {
    throw new HttpsError("invalid-argument", "교육 및 협의 횟수(회)를 올바르게 입력해주세요.");
  }
  return {
    variant, 분야: d.분야, 공사비, 시설물유형ID, 교육협의횟수,
    rates: d.rates ? d.rates : {},
    조정항목: sanitizeAdjustments(d.조정항목),
  };
}

async function runDfsCalculation(input) {
  const db = admin.firestore();
  const [criteriaRows, wageByGrade, facilityType] = await Promise.all([
    dfsCalc.fetchCriteriaRows(db, input.variant),
    dfsCalc.fetchWageByGrade(db),
    dfsCalc.fetchFacilityType(db, input.variant, input.시설물유형ID),
  ]);
  let criteriaResult = dfsCalc.computeCriteriaResult(criteriaRows, input.variant, input.공사비, facilityType.배수, input.교육협의횟수);
  let adjustmentNotes = [];
  let ratiosByItem = {};
  if (input.조정항목 && input.조정항목.length) {
    const baseLabor = dfsCalc.computeLaborCost(criteriaResult, wageByGrade);
    const applied = applyItemAdjustments(criteriaResult, baseLabor.rows, input.조정항목);
    criteriaResult = applied.criteriaResult;
    adjustmentNotes = applied.notes;
    ratiosByItem = applied.ratiosByItem;
  }
  const labor = dfsCalc.computeLaborCost(criteriaResult, wageByGrade);
  const statement = environmentCalc.computeStatement(labor.직접인건비, input.rates);
  return { criteriaRows, wageByGrade, criteriaResult, labor, statement, facilityType, adjustmentNotes, ratiosByItem };
}

exports.calculateDesignSafetyReviewFee = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const input = assertDfsInput(request.data);
  const { criteriaRows, labor, statement, adjustmentNotes } = await runDfsCalculation(input);

  const technicalRows = labor.rows
    .map((r, i) => ({
      업무구분: r.업무구분, 단위: r.단위, grades: r.grades, 기간: r.기간, 계: r.계,
      정의: criteriaRows[i] && criteriaRows[i].정의,
      조정됨: !!r.조정됨, 조정사유: r.조정사유,
    }))
    .filter((r) => r.계 > 0 || r.조정됨);

  return { technicalRows, 직접인건비: labor.직접인건비, statement, adjustmentNotes };
});

const DFS_SECTOR_COL = 5; // 노임단가표 "건설" 열 — dfsCalc.WAGE_FIELD와 일치
const DFS_FACTOR_SHEET = "6.보정계수·환산계수 산출";
const DFS_INSURANCE_SHEET = "9.엔지니어링공제비";

async function buildDfsExcel({
  용역명, 발주기관명, 과업대상지, 공사비표시, 과업기간표시,
  input, criteriaRows, wageByGrade, criteriaResult, labor, statement, facilityType,
  ratiosByItem = {},
}) {
  const ExcelJS = require("exceljs");

  const factorRows = criteriaRows.map((row, i) => {
    const entry = {
      업무구분: row.업무구분,
      환산계수: criteriaResult[i].환산계수,
      보정계수: criteriaResult[i].보정계수,
      비고: criteriaResult[i].비고,
    };
    dfsCalc.GRADES.forEach((g) => {
      entry[`기준_${g}`] = row.grades[g] || "";
      entry[`최종_${g}`] = criteriaResult[i].grades[g] || "";
    });
    return entry;
  });

  const 사업조건 = [
    { 항목: "분야", 값: input.분야 },
    { 항목: "공사비", 값: 공사비표시 },
    { 항목: "시설물의 종류", 값: `${facilityType.label} (${facilityType.난이도})` },
    { 항목: "교육 및 협의 횟수", 값: `${input.교육협의횟수}회` },
  ];
  const 적용계수 = [
    { 항목: "시설물유형 배수(㉮)", 값: facilityType.배수, 설명: facilityType.난이도 },
  ];
  const 과업별시작행 = excelLib.factorSheetTaskStartRow(사업조건.length, 적용계수.length);

  const laborItems = criteriaRows.map((row, i) => ({
    업무구분: row.업무구분,
    단위: row.단위,
    기간: labor.rows[i].기간 || 1,
    counts: row.grades,
    환산계수: excelLib.formulaCell(`'${DFS_FACTOR_SHEET}'!B${과업별시작행 + i}`, factorRows[i].환산계수),
    보정계수: adjustedFactorCell(`'${DFS_FACTOR_SHEET}'!C${과업별시작행 + i}`, factorRows[i].보정계수, ratiosByItem[row.업무구분]),
    조정됨: ratiosByItem[row.업무구분] != null,
  }));
  const { rows: dfsLaborRows, 직접인건비 } = excelLib.buildLaborRows(laborItems, dfsCalc.GRADES, wageByGrade, DFS_SECTOR_COL, 3, {}, { splitFactors: true });
  const dfsMoneyCol = excelLib.gradeColLetter(dfsCalc.GRADES.length + 4);
  const laborRange = `${dfsMoneyCol}3:${dfsMoneyCol}${2 + laborItems.length}`;

  const { rates } = statement;
  const byType = Object.fromEntries(statement.rows.map((r) => [r.공종, r.금액]));
  const 직접경비 = rates.직접경비;
  const 제경비 = byType["제경비"];
  const 기술료 = byType["기술료"];
  const 소계 = 직접인건비 + 직접경비 + 제경비 + 기술료;
  const 손해공제비기본값 = byType["손해공제비"];
  const 합계 = 소계 + 손해공제비기본값;
  const 부가세 = byType["부가가치세"];
  const 총용역비 = statement.도급예정액;

  const today = new Date();
  const 연도 = `${today.getFullYear()}년`;
  const 작성연월 = `${today.getFullYear()}년 ${today.getMonth() + 1}월`;

  const wb = new ExcelJS.Workbook();

  excelLib.buildCoverPageSheet(wb.addWorksheet("1.설계표지"), { 연도, 용역명, 발주기관명 });

  excelLib.buildSummarySheet(wb.addWorksheet("2.갑지"), {
    용역명,
    작성연월,
    사업위치: 과업대상지,
    사업개요: [`분야 : ${input.분야}`, `공사비 : ${공사비표시}`, `시설물유형 : ${facilityType.label}(${facilityType.난이도})`],
    사업기간: 과업기간표시,
    총용역비: excelLib.formulaCell("'3.총괄'!K22", 총용역비),
    순용역비: excelLib.formulaCell("'3.총괄'!K18", 합계),
    부가가치세: excelLib.formulaCell("'3.총괄'!K20", 부가세),
    발주기관명,
  });

  excelLib.buildOverallSheet(wb.addWorksheet("3.총괄"), {
    용역명,
    rows: [
      { label: "1. 직접인건비", 노무비: excelLib.formulaCell(`SUM('5.투입인원수 산정'!${laborRange})`, 직접인건비), 합계금액: excelLib.formulaCell("F4", 직접인건비) },
      { label: "2. 직접경비", 경비금액: excelLib.formulaCell("'7.경비'!F6", 직접경비), 합계금액: excelLib.formulaCell("J6", 직접경비) },
      { label: "3. 제경비", 합계금액: excelLib.formulaCell("K4*110/100", 제경비), 비고: `직접인건비×${rates.제경비율}%` },
      { label: "4. 기술료", 합계금액: excelLib.formulaCell("(K4+K8)*20/100", 기술료), 비고: `(직접인건비+제경비)×${rates.기술료율}%` },
      { label: "소   계", 합계금액: excelLib.formulaCell("SUM(K4:K10)", 소계), bold: true },
      { label: "5. 손해배상공제료", 합계금액: excelLib.formulaCell(`'${DFS_INSURANCE_SHEET}'!B5`, 손해공제비기본값), 비고: "엔지니어링공제조합 견적 반영" },
      { label: "6. 절   사", 합계금액: 0, 비고: "미적용(정책 미정)" },
      { label: "합   계", 합계금액: excelLib.formulaCell("SUM(K12:K16)", 합계), bold: true },
      { label: "7. 부가가치세", 합계금액: excelLib.formulaCell("K18*10/100", 부가세), 비고: `합계×${rates.부가세율}%` },
      { label: "총 용 역 비", 합계금액: excelLib.formulaCell("K18+K20", 총용역비), bold: true },
    ],
  });

  const unitPriceItemDefs = criteriaResult.map((row, i) => ({
    품목명: row.업무구분,
    기간: labor.rows[i].기간 || 1,
    등급별: dfsCalc.GRADES.filter((g) => row.grades[g] > 0).map((g) => ({
      등급: g,
      인원: excelLib.formulaCell(laborSheetCellRefSplit(dfsCalc.GRADES, g, i), row.grades[g]),
    })),
    조정됨: row.조정됨,
  }));
  excelLib.buildUnitPriceListSheet(wb.addWorksheet("4.일위대가"), {
    items: excelLib.buildUnitPriceItems(unitPriceItemDefs, wageByGrade, DFS_SECTOR_COL),
  });

  const laborSheet = wb.addWorksheet("5.투입인원수 산정");
  excelLib.buildLaborEstimateSheet(laborSheet, { GRADES: dfsCalc.GRADES, rows: dfsLaborRows, splitFactors: true });
  excelLib.embedReferenceImages(wb, laborSheet, {
    buffers: readCriteriaImages("designSafetyReview", "투입인원수_산정기준", input.variant),
    startCol: nextFreeCol(laborSheet), row: 0, width: 420, height: 594,
  });

  const factorSheet = wb.addWorksheet(DFS_FACTOR_SHEET);
  const factorSheetResult = excelLib.buildFactorSheet(factorSheet, {
    사업조건,
    적용계수,
    과업별적용: {
      columns: [
        { key: "업무구분", type: "name", header: "업 무 구 분" },
        { key: "환산계수", type: "qty", header: "환산계수" },
        { key: "보정계수", type: "qty", header: "보정계수" },
        { key: "비고", type: "note", header: "비 고", width: 28 },
        ...dfsCalc.GRADES.map((g) => ({ key: `기준_${g}`, type: "qty", header: `${g}\n(기준)` })),
        ...dfsCalc.GRADES.map((g) => ({ key: `최종_${g}`, type: "qty", header: `${g}\n(최종)` })),
      ],
      rows: factorRows,
    },
  });
  if (factorSheetResult.과업별시작행 !== 과업별시작행) {
    throw new Error(`"5.투입인원수 산정"이 참조한 행(${과업별시작행})과 실제 "${DFS_FACTOR_SHEET}" 레이아웃이 어긋났다.`);
  }
  excelLib.embedReferenceImages(wb, factorSheet, {
    buffers: readCriteriaImages("designSafetyReview", "환산계수_보정계수", input.variant),
    startCol: nextFreeCol(factorSheet), row: 0, width: 420, height: 594,
  });

  excelLib.buildListSheet(wb.addWorksheet("7.경비"), {
    title: "단   가   산   출   서",
    columns: [
      { key: "항목", type: "name", header: "항 목" },
      { key: "산출내역", type: "spec", header: "산 출 내 역", width: 32 },
      { key: "수량", type: "qty", header: "수 량" },
      { key: "단위", type: "unit", header: "단 위" },
      { key: "단가", type: "amount", header: "단 가" },
      { key: "금액", type: "amount", header: "금 액" },
    ],
    rows: buildDirectExpenseRows(직접경비, ["제출도서 인쇄비", "홍보비", "현장조사 경비"]),
    totalColumns: ["금액"],
  });

  const wageTable = await environmentCalc.fetchWageTableRows(admin.firestore());
  const wageSheet = wb.addWorksheet("8.노임단가");
  excelLib.buildListSheet(wageSheet, {
    title: "노   임   단   가",
    columns: [
      { key: "직종명", type: "name", header: "직 종 명", width: 14 },
      ...["기계설비", "전기", "정보통신", "건설", "환경", "원자력", "기타"].map((f) => ({ key: f, type: "amount", header: f, width: 12 })),
    ],
    rows: wageTable,
    totalColumns: [],
  });
  // 표(직종명+7개 분야, H열까지) 바로 옆 I열에 붙인다 — 인쇄 영역도 이 이미지까지 포함하도록
  // L열까지 넓혀뒀다(excelReportLibrary.js의 applyCleanPrintFrame, "8.노임단가" 전용 여유 4칸
  // 참고, 2027-01-02 사용자 보고).
  excelLib.embedReferenceImage(wb, wageSheet, { buffer: readWageNoticeImage(), col: 8, row: 0, width: 480, height: 679 });

  excelLib.buildEngineeringInsuranceSheet(wb.addWorksheet(DFS_INSURANCE_SHEET), { 견적액: 손해공제비기본값 });

  wb.eachSheet((ws) => excelLib.applyCleanPrintFrame(ws));

  return Buffer.from(await wb.xlsx.writeBuffer());
}

// Ⅳ.예정공정표: building/civil 둘 다 Ⅲ의 중구분이 "1.대상사업 개요 및 결과요약/2.설계 안전성
// 검토 절차/3.설계 안전성 평가/4.위험성 평가표 요약/5.잔여 위험요소/6.성과품 작성"으로 동일
// (2026-12-28 과업지시서 표준 재작성 때 확인).
const DFS_SCHEDULE_CATEGORIES = [
  "1. 대상사업 개요 및 결과요약", "2. 설계 안전성 검토 절차", "3. 설계 안전성 평가",
  "4. 위험성 평가표 요약", "5. 잔여 위험요소", "6. 성과품 작성",
];
const DFS_SCHEDULE_WEIGHTS = [10, 15, 40, 15, 10, 10];
// 템플릿(building/civil 전부 동일) secPr 기준 usable width = pagePr.width(59530) - margin.left/right(5400×2) = 48730.
const DFS_USABLE_WIDTH = 48730;
// 2026-12-28(두번째 세션) designSafetyReview 2개 템플릿을 pipecleaning 셸로 완전 재조립
// (header.xml 바이트 동일화, dam/waterworks/port/river와 같은 방식)하면서 앵커도 새 스타일
// id 체계(paraPr=36, charPr=36, id=2)로 갱신.
async function buildDfsDirective({ variant, 용역명, 발주기관명, 과업대상지, 공사비표시, 과업기간표시, 과업기간일수, 추가요구사항, 문단수정 }) {
  const templatePath = path.join(__dirname, "serviceBlueprint", "designSafetyReview", "templates", `${variant}.hwpx`);
  const zip = await JSZip.loadAsync(fs.readFileSync(templatePath));
  const sectionNames = Object.keys(zip.files).filter((n) => /^Contents\/section\d+\.xml$/i.test(n));

  const today = new Date().toISOString().slice(0, 10);
  const valueByToken = {
    "용역명": 용역명,
    "날짜": today,
    "발주기관명": 발주기관명,
    "과업대상지": 과업대상지,
    "공사비": 공사비표시,
    "과업기간": 과업기간표시,
  };

  let scheduleTableXml = "";
  if (Number.isFinite(과업기간일수) && 과업기간일수 > 0) {
    ({ xml: scheduleTableXml } = scheduleTableLib.buildScheduleTableXml({
      categories: DFS_SCHEDULE_CATEGORIES,
      totalDays: 과업기간일수,
      weights: DFS_SCHEDULE_WEIGHTS,
      usableWidth: DFS_USABLE_WIDTH,
      // header.xml이 pipecleaning 걸로 완전 교체돼 borderFill도 pipecleaning 기본 체계(4=빈칸/
      // 5=채움색)를 그대로 쓴다(과거 61/62는 옛 header.xml 전용이었음, 더 이상 유효하지 않음).
      emptyBorderFillIDRef: "4",
      filledBorderFillIDRef: "5",
      tblBorderFillIDRef: "4",
    }));
  }

  for (const name of sectionNames) {
    let xml = await zip.file(name).async("string");
    xml = applyParagraphEdits(xml, 문단수정);
    xml = applyGenericExtraClauses(xml, 추가요구사항);
    xml = insertAfterParagraphText(xml, "Ⅳ. 예정공정표", scheduleTableXml, { last: true });
    xml = xml.replace(/\{\{([^}]+)\}\}/g, (m, token) => {
      const value = valueByToken[token.trim()];
      return value != null ? escapeXml(value) : m;
    });
    zip.file(name, xml);
  }

  return zip.generateAsync({ type: "nodebuffer" });
}

exports.generateDesignSafetyReviewDocuments = onCall({ memory: "512MiB", timeoutSeconds: 60 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const data = request.data || {};
  const 용역명 = String(data.용역명 || "").trim();
  const 발주기관명 = String(data.발주기관명 || "").trim();
  const 과업대상지 = String(data.과업대상지 || "").trim();
  const 과업기간일수 = Number(data.과업기간일수);
  if (!용역명 || !발주기관명 || !과업대상지) {
    throw new HttpsError("invalid-argument", "용역명·발주기관명·과업대상지를 모두 입력해주세요.");
  }
  if (!Number.isFinite(과업기간일수) || 과업기간일수 <= 0) {
    throw new HttpsError("invalid-argument", "과업기간(일수)을 올바르게 입력해주세요.");
  }

  const input = assertDfsInput(data);
  const { criteriaRows, wageByGrade, criteriaResult, labor, statement, facilityType, ratiosByItem } = await runDfsCalculation(input);
  await consumeGeneration(uid);

  const 공사비표시 = dfsCalc.formatConstructionCost(input.공사비);
  const 과업기간표시 = environmentCalc.formatPeriod(과업기간일수);

  const 추가요구사항 = sanitizeExtraClauses(data.추가요구사항);
  const 문단수정 = sanitizeParagraphEdits(data.문단수정);
  const [xlsxBuf, hwpxBuf] = await Promise.all([
    buildDfsExcel({ 용역명, 발주기관명, 과업대상지, 공사비표시, 과업기간표시, input, criteriaRows, wageByGrade, criteriaResult, labor, statement, facilityType, ratiosByItem }),
    buildDfsDirective({ 추가요구사항, 문단수정, variant: input.variant, 용역명, 발주기관명, 과업대상지, 공사비표시, 과업기간표시, 과업기간일수 }),
  ]);

  return {
    fileBaseName: 용역명,
    도급예정액: statement.도급예정액,
    statement,
    xlsxBase64: xlsxBuf.toString("base64"),
    hwpxBase64: hwpxBuf.toString("base64"),
  };
});

// 미리보기 — 변형·공사비표시가 입력값만으로 정해져서 Firestore 계산 없이도 된다.
exports.previewDfsDirective = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const data = request.data || {};
  const 용역명 = String(data.용역명 || "").trim();
  const 발주기관명 = String(data.발주기관명 || "").trim();
  const 과업대상지 = String(data.과업대상지 || "").trim();
  const 과업기간일수 = Number(data.과업기간일수);
  if (!용역명 || !발주기관명 || !과업대상지) {
    throw new HttpsError("invalid-argument", "용역명·발주기관명·과업대상지를 모두 입력해주세요.");
  }
  if (!Number.isFinite(과업기간일수) || 과업기간일수 <= 0) {
    throw new HttpsError("invalid-argument", "과업기간(일수)을 올바르게 입력해주세요.");
  }

  const input = assertDfsInput(data);
  const 공사비표시 = dfsCalc.formatConstructionCost(input.공사비);
  const 과업기간표시 = environmentCalc.formatPeriod(과업기간일수);

  const 추가요구사항 = sanitizeExtraClauses(data.추가요구사항);
  const 문단수정 = sanitizeParagraphEdits(data.문단수정);
  const hwpxBuf = await buildDfsDirective({ 추가요구사항, 문단수정, variant: input.variant, 용역명, 발주기관명, 과업대상지, 공사비표시, 과업기간표시, 과업기간일수 });
  return { previewText: await extractReadableText(hwpxBuf) };
});

// ── 용역청사진: 상수도(타당성조사/기본설계/실시설계/기본및실시설계) 대행비 산정(2026-12-09) ──
// 상수도군 4단계를 waterworksCalc.js 하나가 처리한다(postEia/dfs와 동일한 설계 이유 — 단계별
// 투입인원수 산정기준표 틀이 동일하고 계수(α 기울기)만 다르다). 단계는 postEia의 사업유형·
// 진행단계 조합과 달리 직접 선택받는다(4지선다 하나).
const WATERWORKS_STAGE_LABELS = {
  feasibility: "타당성조사",
  basic: "기본설계",
  detail: "실시설계",
  basic_detail: "기본및실시설계",
};
function waterworksVariant(단계) {
  return Object.keys(WATERWORKS_STAGE_LABELS).find((k) => WATERWORKS_STAGE_LABELS[k] === 단계);
}

function assertWaterworksInput(data) {
  const d = data || {};
  const variant = waterworksVariant(d.단계);
  if (!variant) {
    throw new HttpsError("invalid-argument", `단계를 올바르게 선택해주세요. (${Object.values(WATERWORKS_STAGE_LABELS).join("/")})`);
  }
  const num = (v) => Math.max(0, Number(v) || 0);

  const 관로연장 = num(d.관로연장);
  if (관로연장 <= 0) {
    throw new HttpsError("invalid-argument", "관로연장(km)을 올바르게 입력해주세요.");
  }
  const 취수용량 = num(d.취수용량);
  const 정수용량 = num(d.정수용량);
  const 고도처리용량 = num(d.고도처리용량);
  // 가압장: 품셈 원문에 "타당성조사 단계 적용대상 없음"이라고 명시돼 있어 feasibility는 0 고정.
  const 가압장용량 = variant === "feasibility" ? 0 : num(d.가압장용량);
  const 배수지용량 = num(d.배수지용량);
  if (취수용량 <= 0 && 정수용량 <= 0 && 고도처리용량 <= 0 && 가압장용량 <= 0 && 배수지용량 <= 0) {
    throw new HttpsError("invalid-argument", "취수・정수・고도처리・가압장・배수지용량 중 하나 이상은 0보다 커야 합니다.");
  }
  const 터널연장 = num(d.터널연장);

  const { 공사성격, 지역특성, 관경, 수종, 공사종류 } = waterworksCalc.CORR_VALUES;
  if (!(d.공사성격 in 공사성격)) {
    throw new HttpsError("invalid-argument", `공사성격을 올바르게 선택해주세요. (${Object.keys(공사성격).join("/")})`);
  }
  if (!(d.지역특성 in 지역특성)) {
    throw new HttpsError("invalid-argument", `지역특성을 올바르게 선택해주세요. (${Object.keys(지역특성).join("/")})`);
  }
  if (!(d.관경 in 관경)) {
    throw new HttpsError("invalid-argument", `관경을 올바르게 선택해주세요. (${Object.keys(관경).join("/")})`);
  }
  if (!(d.수종 in 수종)) {
    throw new HttpsError("invalid-argument", `수종을 올바르게 선택해주세요. (${Object.keys(수종).join("/")})`);
  }
  if (!(d.공사종류 in 공사종류)) {
    throw new HttpsError("invalid-argument", `공사종류를 올바르게 선택해주세요. (${Object.keys(공사종류).join("/")})`);
  }

  return {
    variant,
    단계: d.단계,
    취수용량,
    정수용량,
    고도처리용량,
    가압장용량,
    배수지용량,
    관로연장,
    터널연장,
    공사성격: d.공사성격,
    지역특성: d.지역특성,
    관경: d.관경,
    수종: d.수종,
    공사종류: d.공사종류,
    rates: d.rates ? d.rates : {},
    조정항목: sanitizeAdjustments(d.조정항목),
  };
}

// 1회성 관리자 시딩 함수(seedWaterworksCriteria) — Firestore 업로드 완료 후 제거함
// (2026-12-09, pumsem_waterworks_criteria_{feasibility:22,basic:27,detail:33,basic_detail:33}
// 전부 업로드 확인됨 — road_detail 때와 동일한 관례: 쓰고 나면 바로 제거).

async function runWaterworksCalculation(input) {
  const db = admin.firestore();
  const [criteriaRows, wageByGrade] = await Promise.all([
    waterworksCalc.fetchCriteriaRows(db, input.variant),
    waterworksCalc.fetchWageByGrade(db),
  ]);
  let criteriaResult = waterworksCalc.computeCriteriaResult(criteriaRows, input.variant, input);
  let adjustmentNotes = [];
  let ratiosByItem = {};
  if (input.조정항목 && input.조정항목.length) {
    const baseLabor = waterworksCalc.computeLaborCost(criteriaResult, wageByGrade);
    const applied = applyItemAdjustments(criteriaResult, baseLabor.rows, input.조정항목);
    criteriaResult = applied.criteriaResult;
    adjustmentNotes = applied.notes;
    ratiosByItem = applied.ratiosByItem;
  }
  const labor = waterworksCalc.computeLaborCost(criteriaResult, wageByGrade);
  const statement = environmentCalc.computeStatement(labor.직접인건비, input.rates);
  return { criteriaRows, wageByGrade, criteriaResult, labor, statement, adjustmentNotes, ratiosByItem };
}

// 미리보기 — 금액 계산만 돌려준다(파일 생성 없음, AI 호출 없음이라 포인트 과금도 없음).
exports.calculateWaterworksFee = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const input = assertWaterworksInput(request.data);
  const { criteriaRows, labor, statement, adjustmentNotes } = await runWaterworksCalculation(input);

  const technicalRows = labor.rows
    .map((r, i) => ({
      phase: r.phase, 업무구분: r.업무구분, 단위: r.단위, grades: r.grades, 기간: r.기간, 계: r.계,
      정의: criteriaRows[i] && criteriaRows[i].정의,
      조정됨: !!r.조정됨, 조정사유: r.조정사유,
    }))
    .filter((r) => r.계 > 0 || r.조정됨);

  return { technicalRows, 직접인건비: labor.직접인건비, statement, adjustmentNotes };
});

const WATERWORKS_SECTOR_COL = 5; // 노임단가표 "건설" 열 — waterworksCalc.WAGE_FIELD와 일치
const WATERWORKS_FACTOR_SHEET = "6.보정계수·환산계수 산출";
const WATERWORKS_INSURANCE_SHEET = "9.엔지니어링공제비";

async function buildWaterworksExcel({
  용역명, 발주기관명, 과업대상지, 시설용량표시, 관로연장표시, 과업기간표시,
  input, criteriaRows, wageByGrade, criteriaResult, labor, statement,
  ratiosByItem = {},
}) {
  const ExcelJS = require("exceljs");

  const factorRows = criteriaRows.map((row, i) => {
    const entry = {
      업무구분: `[${row.phase}] ${row.업무구분}`,
      환산계수: criteriaResult[i].환산계수,
      보정계수: criteriaResult[i].보정계수,
      비고: `환산계수 코드${row.환산계수 || "없음"}`,
    };
    waterworksCalc.GRADES.forEach((g) => {
      entry[`기준_${g}`] = row.grades[g] || "";
      entry[`최종_${g}`] = criteriaResult[i].grades[g] || "";
    });
    return entry;
  });

  const 사업조건 = [
    { 항목: "단계", 값: WATERWORKS_STAGE_LABELS[input.variant] },
    { 항목: "시설용량(취수·정수·고도처리·가압장·배수지×2 중 최대)", 값: 시설용량표시 },
    { 항목: "관로연장", 값: 관로연장표시 },
    { 항목: "터널연장", 값: input.터널연장 > 0 ? waterworksCalc.formatLength(input.터널연장) : "없음" },
    { 항목: "공사종류", 값: input.공사종류 },
  ];
  const corr = waterworksCalc.computeCorrectionFactors(input);
  const 적용계수 = [
    { 항목: "보정계수(공사성격)", 값: corr.공사성격, 설명: input.공사성격 },
    { 항목: "보정계수(지역특성)", 값: corr.지역특성, 설명: input.지역특성 },
    { 항목: "보정계수(관경)", 값: corr.관경, 설명: input.관경 },
    { 항목: "보정계수(수종)", 값: corr.수종, 설명: input.수종 },
    { 항목: "보정계수(공사종류)", 값: corr.공사종류, 설명: input.공사종류 },
  ];
  const 과업별시작행 = excelLib.factorSheetTaskStartRow(사업조건.length, 적용계수.length);

  const laborItems = criteriaRows.map((row, i) => ({
    업무구분: `[${row.phase}] ${row.업무구분}`,
    단위: row.단위,
    기간: labor.rows[i].기간 || 1,
    counts: row.grades,
    환산계수: excelLib.formulaCell(`'${WATERWORKS_FACTOR_SHEET}'!B${과업별시작행 + i}`, factorRows[i].환산계수),
    보정계수: adjustedFactorCell(`'${WATERWORKS_FACTOR_SHEET}'!C${과업별시작행 + i}`, factorRows[i].보정계수, ratiosByItem[row.업무구분]),
    조정됨: ratiosByItem[row.업무구분] != null,
  }));
  const { rows: waterworksLaborRows, 직접인건비 } = excelLib.buildLaborRows(laborItems, waterworksCalc.GRADES, wageByGrade, WATERWORKS_SECTOR_COL, 3, {}, { splitFactors: true });
  const waterworksMoneyCol = excelLib.gradeColLetter(waterworksCalc.GRADES.length + 4);
  const laborRange = `${waterworksMoneyCol}3:${waterworksMoneyCol}${2 + laborItems.length}`;

  const { rates } = statement;
  const byType = Object.fromEntries(statement.rows.map((r) => [r.공종, r.금액]));
  const 직접경비 = rates.직접경비;
  const 제경비 = byType["제경비"];
  const 기술료 = byType["기술료"];
  const 소계 = 직접인건비 + 직접경비 + 제경비 + 기술료;
  const 손해공제비기본값 = byType["손해공제비"];
  const 합계 = 소계 + 손해공제비기본값;
  const 부가세 = byType["부가가치세"];
  const 총용역비 = statement.도급예정액;

  const today = new Date();
  const 연도 = `${today.getFullYear()}년`;
  const 작성연월 = `${today.getFullYear()}년 ${today.getMonth() + 1}월`;

  const wb = new ExcelJS.Workbook();

  excelLib.buildCoverPageSheet(wb.addWorksheet("1.설계표지"), { 연도, 용역명, 발주기관명 });

  excelLib.buildSummarySheet(wb.addWorksheet("2.갑지"), {
    용역명,
    작성연월,
    사업위치: 과업대상지,
    사업개요: [`단계 : ${WATERWORKS_STAGE_LABELS[input.variant]}`, `시설용량 : ${시설용량표시}`, `관로연장 : ${관로연장표시}`],
    사업기간: 과업기간표시,
    총용역비: excelLib.formulaCell("'3.총괄'!K22", 총용역비),
    순용역비: excelLib.formulaCell("'3.총괄'!K18", 합계),
    부가가치세: excelLib.formulaCell("'3.총괄'!K20", 부가세),
    발주기관명,
  });

  excelLib.buildOverallSheet(wb.addWorksheet("3.총괄"), {
    용역명,
    rows: [
      { label: "1. 직접인건비", 노무비: excelLib.formulaCell(`SUM('5.투입인원수 산정'!${laborRange})`, 직접인건비), 합계금액: excelLib.formulaCell("F4", 직접인건비) },
      { label: "2. 직접경비", 경비금액: excelLib.formulaCell("'7.경비'!F6", 직접경비), 합계금액: excelLib.formulaCell("J6", 직접경비) },
      { label: "3. 제경비", 합계금액: excelLib.formulaCell("K4*110/100", 제경비), 비고: `직접인건비×${rates.제경비율}%` },
      { label: "4. 기술료", 합계금액: excelLib.formulaCell("(K4+K8)*20/100", 기술료), 비고: `(직접인건비+제경비)×${rates.기술료율}%` },
      { label: "소   계", 합계금액: excelLib.formulaCell("SUM(K4:K10)", 소계), bold: true },
      { label: "5. 손해배상공제료", 합계금액: excelLib.formulaCell(`'${WATERWORKS_INSURANCE_SHEET}'!B5`, 손해공제비기본값), 비고: "엔지니어링공제조합 견적 반영" },
      { label: "6. 절   사", 합계금액: 0, 비고: "미적용(정책 미정)" },
      { label: "합   계", 합계금액: excelLib.formulaCell("SUM(K12:K16)", 합계), bold: true },
      { label: "7. 부가가치세", 합계금액: excelLib.formulaCell("K18*10/100", 부가세), 비고: `합계×${rates.부가세율}%` },
      { label: "총 용 역 비", 합계금액: excelLib.formulaCell("K18+K20", 총용역비), bold: true },
    ],
  });

  const unitPriceItemDefs = criteriaResult.map((row, i) => ({
    품목명: `[${row.phase}] ${row.업무구분}`,
    기간: labor.rows[i].기간 || 1,
    등급별: waterworksCalc.GRADES.filter((g) => row.grades[g] > 0).map((g) => ({
      등급: g,
      인원: excelLib.formulaCell(laborSheetCellRefSplit(waterworksCalc.GRADES, g, i), row.grades[g]),
    })),
    조정됨: row.조정됨,
  }));
  excelLib.buildUnitPriceListSheet(wb.addWorksheet("4.일위대가"), {
    items: excelLib.buildUnitPriceItems(unitPriceItemDefs, wageByGrade, WATERWORKS_SECTOR_COL),
  });

  const laborSheet = wb.addWorksheet("5.투입인원수 산정");
  excelLib.buildLaborEstimateSheet(laborSheet, { GRADES: waterworksCalc.GRADES, rows: waterworksLaborRows, splitFactors: true });
  excelLib.embedReferenceImages(wb, laborSheet, {
    buffers: readCriteriaImages("waterworks", "투입인원수_산정기준", input.variant),
    startCol: nextFreeCol(laborSheet), row: 0, width: 420, height: 594,
  });

  const factorSheet = wb.addWorksheet(WATERWORKS_FACTOR_SHEET);
  const factorSheetResult = excelLib.buildFactorSheet(factorSheet, {
    사업조건,
    적용계수,
    과업별적용: {
      columns: [
        { key: "업무구분", type: "name", header: "업 무 구 분" },
        { key: "환산계수", type: "qty", header: "환산계수" },
        { key: "보정계수", type: "qty", header: "보정계수" },
        { key: "비고", type: "note", header: "비 고" },
        ...waterworksCalc.GRADES.map((g) => ({ key: `기준_${g}`, type: "qty", header: `${g}\n(기준)` })),
        ...waterworksCalc.GRADES.map((g) => ({ key: `최종_${g}`, type: "qty", header: `${g}\n(최종)` })),
      ],
      rows: factorRows,
    },
  });
  if (factorSheetResult.과업별시작행 !== 과업별시작행) {
    throw new Error(`"5.투입인원수 산정"이 참조한 행(${과업별시작행})과 실제 "${WATERWORKS_FACTOR_SHEET}" 레이아웃이 어긋났다.`);
  }
  excelLib.embedReferenceImages(wb, factorSheet, {
    buffers: readCriteriaImages("waterworks", "환산계수_보정계수", input.variant),
    startCol: nextFreeCol(factorSheet), row: 0, width: 420, height: 594,
  });

  excelLib.buildListSheet(wb.addWorksheet("7.경비"), {
    title: "단   가   산   출   서",
    columns: [
      { key: "항목", type: "name", header: "항 목" },
      { key: "산출내역", type: "spec", header: "산 출 내 역", width: 32 },
      { key: "수량", type: "qty", header: "수 량" },
      { key: "단위", type: "unit", header: "단 위" },
      { key: "단가", type: "amount", header: "단 가" },
      { key: "금액", type: "amount", header: "금 액" },
    ],
    rows: buildDirectExpenseRows(직접경비, ["제출도서 인쇄비", "홍보비", "현장조사 경비"]),
    totalColumns: ["금액"],
  });

  const wageTable = await environmentCalc.fetchWageTableRows(admin.firestore());
  const wageSheet = wb.addWorksheet("8.노임단가");
  excelLib.buildListSheet(wageSheet, {
    title: "노   임   단   가",
    columns: [
      { key: "직종명", type: "name", header: "직 종 명", width: 14 },
      ...["기계설비", "전기", "정보통신", "건설", "환경", "원자력", "기타"].map((f) => ({ key: f, type: "amount", header: f, width: 12 })),
    ],
    rows: wageTable,
    totalColumns: [],
  });
  // 표(직종명+7개 분야, H열까지) 바로 옆 I열에 붙인다 — 인쇄 영역도 이 이미지까지 포함하도록
  // L열까지 넓혀뒀다(excelReportLibrary.js의 applyCleanPrintFrame, "8.노임단가" 전용 여유 4칸
  // 참고, 2027-01-02 사용자 보고).
  excelLib.embedReferenceImage(wb, wageSheet, { buffer: readWageNoticeImage(), col: 8, row: 0, width: 480, height: 679 });

  excelLib.buildEngineeringInsuranceSheet(wb.addWorksheet(WATERWORKS_INSURANCE_SHEET), { 견적액: 손해공제비기본값 });

  wb.eachSheet((ws) => excelLib.applyCleanPrintFrame(ws));

  return Buffer.from(await wb.xlsx.writeBuffer());
}

// Ⅳ.예정공정표: 4개 variant 전부 Ⅲ의 중구분이 "1.조사/2.계획/3.설계/4.성과품 작성"으로 동일하다
// (2026-12-28 과업지시서 표준 재작성 때 확인). 가중치는 세부 품셈 공수 배분까지는 반영하지 않은
// 대략치("간략하게라도")로, 조사ㆍ계획 대비 설계ㆍ성과품작성 비중을 더 크게 둔다.
const WATERWORKS_SCHEDULE_CATEGORIES = ["1. 조사", "2. 계획", "3. 설계", "4. 성과품 작성"];
const WATERWORKS_SCHEDULE_WEIGHTS = [15, 25, 40, 20];
// 템플릿(feasibility/basic/detail/basic_detail 전부 동일) secPr 기준 usable width =
// pagePr.width(59530) - margin.left/right(5400×2) = 48730.
const WATERWORKS_USABLE_WIDTH = 48730;
// 2026-12-28(두번째 세션) waterworks 4개 템플릿을 pipecleaning 셸로 완전 재조립
// (header.xml 바이트 동일화, port/river와 같은 방식)하면서 앵커도 새 스타일 id 체계
// (paraPr=36, charPr=36, id=2)로 갱신.
async function buildWaterworksDirective({ variant, 용역명, 발주기관명, 과업대상지, 시설용량표시, 관로연장표시, 과업기간표시, 과업기간일수, input, 추가요구사항, 문단수정 }) {
  const templatePath = path.join(__dirname, "serviceBlueprint", "waterworks", "templates", `${variant}.hwpx`);
  const zip = await JSZip.loadAsync(fs.readFileSync(templatePath));
  const sectionNames = Object.keys(zip.files).filter((n) => /^Contents\/section\d+\.xml$/i.test(n));

  const today = new Date().toISOString().slice(0, 10);
  const valueByToken = {
    "용역명": 용역명,
    "날짜": today,
    "발주기관명": 발주기관명,
    "과업대상지": 과업대상지,
    "시설용량": 시설용량표시,
    "관로연장": 관로연장표시,
    "공사종류": input.공사종류,
    "과업기간": 과업기간표시,
  };

  let scheduleTableXml = "";
  if (Number.isFinite(과업기간일수) && 과업기간일수 > 0) {
    ({ xml: scheduleTableXml } = scheduleTableLib.buildScheduleTableXml({
      categories: WATERWORKS_SCHEDULE_CATEGORIES,
      totalDays: 과업기간일수,
      weights: WATERWORKS_SCHEDULE_WEIGHTS,
      usableWidth: WATERWORKS_USABLE_WIDTH,
      // header.xml이 pipecleaning 걸로 완전 교체돼 borderFill도 pipecleaning 기본 체계(4=빈칸/
      // 5=채움색)를 그대로 쓴다(과거 61/62는 옛 header.xml 전용이었음, 더 이상 유효하지 않음).
      emptyBorderFillIDRef: "4",
      filledBorderFillIDRef: "5",
      tblBorderFillIDRef: "4",
    }));
  }

  for (const name of sectionNames) {
    let xml = await zip.file(name).async("string");
    xml = applyParagraphEdits(xml, 문단수정);
    xml = applyGenericExtraClauses(xml, 추가요구사항);
    xml = insertAfterParagraphText(xml, "Ⅳ. 예정공정표", scheduleTableXml, { last: true });
    xml = xml.replace(/\{\{([^}]+)\}\}/g, (m, token) => {
      const value = valueByToken[token.trim()];
      return value != null ? escapeXml(value) : m;
    });
    zip.file(name, xml);
  }

  return zip.generateAsync({ type: "nodebuffer" });
}

exports.generateWaterworksDocuments = onCall({ memory: "512MiB", timeoutSeconds: 60 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const data = request.data || {};
  const 용역명 = String(data.용역명 || "").trim();
  const 발주기관명 = String(data.발주기관명 || "").trim();
  const 과업대상지 = String(data.과업대상지 || "").trim();
  const 과업기간일수 = Number(data.과업기간일수);
  if (!용역명 || !발주기관명 || !과업대상지) {
    throw new HttpsError("invalid-argument", "용역명·발주기관명·과업대상지를 모두 입력해주세요.");
  }
  if (!Number.isFinite(과업기간일수) || 과업기간일수 <= 0) {
    throw new HttpsError("invalid-argument", "과업기간(일수)을 올바르게 입력해주세요.");
  }

  const input = assertWaterworksInput(data);
  const { criteriaRows, wageByGrade, criteriaResult, labor, statement, ratiosByItem } = await runWaterworksCalculation(input);
  await consumeGeneration(uid);

  const 시설용량표시 = waterworksCalc.formatCapacity(waterworksCalc.deriveCapacity(input));
  const 관로연장표시 = waterworksCalc.formatLength(input.관로연장);
  const 과업기간표시 = environmentCalc.formatPeriod(과업기간일수);

  const 추가요구사항 = sanitizeExtraClauses(data.추가요구사항);
  const 문단수정 = sanitizeParagraphEdits(data.문단수정);
  const [xlsxBuf, hwpxBuf] = await Promise.all([
    buildWaterworksExcel({ 용역명, 발주기관명, 과업대상지, 시설용량표시, 관로연장표시, 과업기간표시, input, criteriaRows, wageByGrade, criteriaResult, labor, statement, ratiosByItem }),
    buildWaterworksDirective({ 추가요구사항, 문단수정, variant: input.variant, 용역명, 발주기관명, 과업대상지, 시설용량표시, 관로연장표시, 과업기간표시, 과업기간일수, input }),
  ]);

  return {
    fileBaseName: 용역명,
    도급예정액: statement.도급예정액,
    statement,
    xlsxBase64: xlsxBuf.toString("base64"),
    hwpxBase64: hwpxBuf.toString("base64"),
  };
});

// 미리보기 — 시설용량·관로연장표시가 입력값만으로 정해져서 Firestore 계산 없이도 된다.
exports.previewWaterworksDirective = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const data = request.data || {};
  const 용역명 = String(data.용역명 || "").trim();
  const 발주기관명 = String(data.발주기관명 || "").trim();
  const 과업대상지 = String(data.과업대상지 || "").trim();
  const 과업기간일수 = Number(data.과업기간일수);
  if (!용역명 || !발주기관명 || !과업대상지) {
    throw new HttpsError("invalid-argument", "용역명·발주기관명·과업대상지를 모두 입력해주세요.");
  }
  if (!Number.isFinite(과업기간일수) || 과업기간일수 <= 0) {
    throw new HttpsError("invalid-argument", "과업기간(일수)을 올바르게 입력해주세요.");
  }

  const input = assertWaterworksInput(data);
  const 시설용량표시 = waterworksCalc.formatCapacity(waterworksCalc.deriveCapacity(input));
  const 관로연장표시 = waterworksCalc.formatLength(input.관로연장);
  const 과업기간표시 = environmentCalc.formatPeriod(과업기간일수);

  const 추가요구사항 = sanitizeExtraClauses(data.추가요구사항);
  const 문단수정 = sanitizeParagraphEdits(data.문단수정);
  const hwpxBuf = await buildWaterworksDirective({ 추가요구사항, 문단수정,
    variant: input.variant, 용역명, 발주기관명, 과업대상지, 시설용량표시, 관로연장표시, 과업기간표시, 과업기간일수, input,
  });
  return { previewText: await extractReadableText(hwpxBuf) };
});

// ── 도로(타당성조사/기본설계/실시설계/타당성조사및기본설계/기본설계및실시설계) — 「건설엔지니어링
// 대가 등에 관한 기준」[별표1] 도로분야 1-1~1-5. "1-3 실시설계"는 원래 별도 바구니(road_detail)로
// 돌아가다가 2026-12-13에 variant "detail"로 이 섹션에 병합됐다(serviceBlueprint/road/calc.js의
// 파일 상단 주석 참고). 2026-12-11 배경조사 4건(각 단계 criteria+공식+차감표 추출·이미지
// 교차검증)을 바탕으로 serviceBlueprint/road/calc.js에 구현.
const ROAD_STAGE_LABELS = {
  feasibility: "타당성조사",
  basic: "기본설계",
  detail: "실시설계",
  feasibility_basic: "타당성조사및기본설계",
  basic_detail: "기본설계및실시설계",
};
function roadVariant(단계) {
  return Object.keys(ROAD_STAGE_LABELS).find((k) => ROAD_STAGE_LABELS[k] === 단계);
}
// 차로수는 feasibility(타당성조사)의 보정계수에는 없지만 과업지시서 "과업개요"에는 표시되므로
// (해당 표에 차로수 열이 없다고 해서 질문 자체를 빼면 안 됨) 모든 variant에서 공통으로 받는다.
const ROAD_LANE_OPTIONS = ["2차로", "4차로", "6차로", "8차로이상"];

function assertRoadInput(data) {
  const d = data || {};
  const variant = roadVariant(d.단계);
  if (!variant) {
    throw new HttpsError("invalid-argument", `단계를 올바르게 선택해주세요. (${Object.values(ROAD_STAGE_LABELS).join("/")})`);
  }
  const num = (v) => Math.max(0, Number(v) || 0);

  const 노선연장 = Number(d.노선연장);
  if (!Number.isFinite(노선연장) || 노선연장 <= 0) {
    throw new HttpsError("invalid-argument", "노선연장(km)을 올바르게 입력해주세요.");
  }

  const corr = roadCalc.CORR_VALUES[variant];
  if (!(d.도로등급 in corr.도로등급)) {
    throw new HttpsError("invalid-argument", `도로등급을 올바르게 선택해주세요. (${Object.keys(corr.도로등급).join("/")})`);
  }
  if (!(d.공사성격 in corr.공사성격)) {
    throw new HttpsError("invalid-argument", `공사성격을 올바르게 선택해주세요. (${Object.keys(corr.공사성격).join("/")})`);
  }
  if (!(d.지역특성 in corr.지역특성)) {
    throw new HttpsError("invalid-argument", `지역특성을 올바르게 선택해주세요. (${Object.keys(corr.지역특성).join("/")})`);
  }
  if (!ROAD_LANE_OPTIONS.includes(d.차로수)) {
    throw new HttpsError("invalid-argument", `차로수를 올바르게 선택해주세요. (${ROAD_LANE_OPTIONS.join("/")})`);
  }

  const input = {
    variant,
    단계: d.단계,
    노선연장,
    도로등급: d.도로등급,
    공사성격: d.공사성격,
    지역특성: d.지역특성,
    차로수: d.차로수,
    rates: d.rates ? d.rates : {},
    조정항목: sanitizeAdjustments(d.조정항목),
  };

  if (variant === "feasibility") {
    // 이 표는 경간장·방재등급 구분 없이 개소 수 하나만 받는 단일식이다(formulas.md §환산계수).
    input.교량개소 = num(d.교량개소);
    input.터널개소 = num(d.터널개소);
  } else {
    const 교량있음 = !!d.교량있음;
    const 터널있음 = !!d.터널있음;
    input.BIM적용 = !!d.BIM적용;
    input.교량연장 = 교량있음 ? { A50: num(d.교량연장?.A50), B20to50: num(d.교량연장?.B20to50), C20under: num(d.교량연장?.C20under) } : null;
    input.교량개소 = 교량있음 ? { D50: num(d.교량개소?.D50), E20to50: num(d.교량개소?.E20to50), F20under: num(d.교량개소?.F20under) } : null;
    input.터널연장 = 터널있음 ? { G1: num(d.터널연장?.G1), H2: num(d.터널연장?.H2), I3: num(d.터널연장?.I3) } : null;
    input.터널개소 = 터널있음 ? { J1: num(d.터널개소?.J1), K2: num(d.터널개소?.K2), L3: num(d.터널개소?.L3) } : null;
    input.도로연장 = d.도로연장 != null && d.도로연장 !== "" ? num(d.도로연장) : 노선연장;
    // 연약지반연장/지하차도포함은 "기본설계및실시설계"(basic_detail)와 "실시설계"(detail) 표에만
    // 있는 항목이다(병합 전 road_detail도 이 둘을 항상 받고 있었음).
    if (variant === "basic_detail" || variant === "detail") {
      input.연약지반연장 = num(d.연약지반연장);
      input.지하차도포함 = !!d.지하차도포함;
    }
  }
  return input;
}

async function runRoadCalculation(input) {
  const db = admin.firestore();
  const [criteriaRows, reductionRows, wageByGrade] = await Promise.all([
    roadCalc.fetchCriteriaRows(db, input.variant),
    roadCalc.fetchReductionRows(db, input.variant),
    roadCalc.fetchWageByGrade(db),
  ]);
  let criteriaResult = roadCalc.computeCriteriaResult(input.variant, criteriaRows, input, reductionRows);
  let adjustmentNotes = [];
  let ratiosByItem = {};
  if (input.조정항목 && input.조정항목.length) {
    const baseLabor = roadCalc.computeLaborCost(criteriaResult, wageByGrade);
    const applied = applyItemAdjustments(criteriaResult, baseLabor.rows, input.조정항목);
    criteriaResult = applied.criteriaResult;
    adjustmentNotes = applied.notes;
    ratiosByItem = applied.ratiosByItem;
  }
  const labor = roadCalc.computeLaborCost(criteriaResult, wageByGrade);
  const statement = environmentCalc.computeStatement(labor.직접인건비, input.rates);
  return { criteriaRows, reductionRows, wageByGrade, criteriaResult, labor, statement, adjustmentNotes, ratiosByItem };
}

// 1회성 관리자 시딩 함수(seedRoadCriteria)는 Firestore 업로드 완료 후 제거함(road_detail·waterworks
// 때와 동일한 관례) — pumsem_road_criteria_{feasibility,basic,feasibility_basic,basic_detail}와
// pumsem_road_reduction_{...} 8개 컬렉션 업로드 완료(2026-12-11, {"feasibility":{"criteria":23,
// "reduction":6},"basic":{49,17},"feasibility_basic":{47,17},"basic_detail":{64,21}}).

// 미리보기 — 금액 계산만 돌려준다(파일 생성 없음, AI 호출 없음이라 포인트 과금도 없음).
exports.calculateRoadFee = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const input = assertRoadInput(request.data);
  const { criteriaRows, labor, statement, adjustmentNotes } = await runRoadCalculation(input);

  const technicalRows = labor.rows
    .map((r, i) => ({
      phase: r.phase, 업무구분: r.업무구분, 세부항목: r.세부항목, 단위: r.단위, grades: r.grades, 기간: r.기간, 계: r.계,
      정의: criteriaRows[i] && criteriaRows[i].정의,
      조정됨: !!r.조정됨, 조정사유: r.조정사유,
    }))
    .filter((r) => r.계 > 0 || r.조정됨);

  return { technicalRows, 직접인건비: labor.직접인건비, statement, adjustmentNotes };
});

// ROAD_SECTOR_COL/ROAD_FACTOR_SHEET/ROAD_INSURANCE_SHEET는 이 파일 앞쪽(§도로 공용 상수)에서
// 이미 선언됨 — 노임단가 "건설" 열, 시트명 전부 variant 구분 없이 동일하게 재사용.

async function buildRoadExcel({
  용역명, 발주기관명, 과업대상지, 노선연장표시, 과업기간표시,
  input, criteriaRows, wageByGrade, criteriaResult, labor, statement,
  ratiosByItem = {},
}) {
  const ExcelJS = require("exceljs");

  const factorRows = criteriaRows.map((row, i) => {
    const label = row.세부항목 ? `${row.업무구분} - ${row.세부항목}` : row.업무구분;
    const entry = {
      업무구분: `[${row.phase}] ${label}`,
      환산계수: criteriaResult[i].환산계수,
      보정계수: criteriaResult[i].보정계수,
      비고: criteriaResult[i].비고 || `환산계수 ${row.환산계수 || "없음"}`,
    };
    roadCalc.GRADES.forEach((g) => {
      entry[`기준_${g}`] = row.grades[g] || "";
      entry[`최종_${g}`] = criteriaResult[i].grades[g] || "";
    });
    return entry;
  });

  const 사업조건 = [
    { 항목: "단계", 값: ROAD_STAGE_LABELS[input.variant] },
    { 항목: "노선연장", 값: 노선연장표시 },
    { 항목: "도로등급", 값: input.도로등급 },
    { 항목: "공사성격", 값: input.공사성격 },
    { 항목: "지역특성", 값: input.지역특성 },
    { 항목: "차로수", 값: input.차로수 },
  ];
  if (input.variant !== "feasibility") {
    사업조건.push({ 항목: "BIM설계", 값: input.BIM적용 ? "적용" : "미적용" });
  }
  사업조건.push(
    { 항목: "교량", 값: (input.교량연장 || input.교량개소) ? "있음" : "없음" },
    { 항목: "터널", 값: (input.터널연장 || input.터널개소) ? "있음" : "없음" },
  );
  if (input.variant === "basic_detail" || input.variant === "detail") {
    사업조건.push({ 항목: "연약지반연장", 값: input.연약지반연장 ? roadCalc.formatLength(input.연약지반연장) : "없음" });
  }

  const corr = roadCalc.computeCorrectionFactors(input.variant, input);
  const 적용계수 = Object.keys(corr).map((key) => ({ 항목: `보정계수(${key})`, 값: corr[key], 설명: input[key] }));
  const 과업별시작행 = excelLib.factorSheetTaskStartRow(사업조건.length, 적용계수.length);

  const laborItems = criteriaRows.map((row, i) => ({
    업무구분: row.세부항목 ? `[${row.phase}] ${row.업무구분} - ${row.세부항목}` : `[${row.phase}] ${row.업무구분}`,
    단위: row.단위,
    기간: labor.rows[i].기간 || 1,
    counts: row.grades,
    환산계수: excelLib.formulaCell(`'${ROAD_FACTOR_SHEET}'!B${과업별시작행 + i}`, factorRows[i].환산계수),
    보정계수: adjustedFactorCell(`'${ROAD_FACTOR_SHEET}'!C${과업별시작행 + i}`, factorRows[i].보정계수, ratiosByItem[row.업무구분]),
    조정됨: ratiosByItem[row.업무구분] != null,
  }));
  const { rows: roadLaborRows, 직접인건비 } = excelLib.buildLaborRows(laborItems, roadCalc.GRADES, wageByGrade, ROAD_SECTOR_COL, 3, {}, { splitFactors: true });
  const roadMoneyCol = excelLib.gradeColLetter(roadCalc.GRADES.length + 4);
  const laborRange = `${roadMoneyCol}3:${roadMoneyCol}${2 + laborItems.length}`;

  const { rates } = statement;
  const byType = Object.fromEntries(statement.rows.map((r) => [r.공종, r.금액]));
  const 직접경비 = rates.직접경비;
  const 제경비 = byType["제경비"];
  const 기술료 = byType["기술료"];
  const 소계 = 직접인건비 + 직접경비 + 제경비 + 기술료;
  const 손해공제비기본값 = byType["손해공제비"];
  const 합계 = 소계 + 손해공제비기본값;
  const 부가세 = byType["부가가치세"];
  const 총용역비 = statement.도급예정액;

  const today = new Date();
  const 연도 = `${today.getFullYear()}년`;
  const 작성연월 = `${today.getFullYear()}년 ${today.getMonth() + 1}월`;

  const wb = new ExcelJS.Workbook();

  excelLib.buildCoverPageSheet(wb.addWorksheet("1.설계표지"), { 연도, 용역명, 발주기관명 });

  excelLib.buildSummarySheet(wb.addWorksheet("2.갑지"), {
    용역명,
    작성연월,
    사업위치: 과업대상지,
    사업개요: [`단계 : ${ROAD_STAGE_LABELS[input.variant]}`, `노선연장 : ${노선연장표시}`, `도로등급 : ${input.도로등급}`, `차로수 : ${input.차로수}`],
    사업기간: 과업기간표시,
    총용역비: excelLib.formulaCell("'3.총괄'!K22", 총용역비),
    순용역비: excelLib.formulaCell("'3.총괄'!K18", 합계),
    부가가치세: excelLib.formulaCell("'3.총괄'!K20", 부가세),
    발주기관명,
  });

  excelLib.buildOverallSheet(wb.addWorksheet("3.총괄"), {
    용역명,
    rows: [
      { label: "1. 직접인건비", 노무비: excelLib.formulaCell(`SUM('5.투입인원수 산정'!${laborRange})`, 직접인건비), 합계금액: excelLib.formulaCell("F4", 직접인건비) },
      { label: "2. 직접경비", 경비금액: excelLib.formulaCell("'7.경비'!F6", 직접경비), 합계금액: excelLib.formulaCell("J6", 직접경비) },
      { label: "3. 제경비", 합계금액: excelLib.formulaCell("K4*110/100", 제경비), 비고: `직접인건비×${rates.제경비율}%` },
      { label: "4. 기술료", 합계금액: excelLib.formulaCell("(K4+K8)*20/100", 기술료), 비고: `(직접인건비+제경비)×${rates.기술료율}%` },
      { label: "소   계", 합계금액: excelLib.formulaCell("SUM(K4:K10)", 소계), bold: true },
      { label: "5. 손해배상공제료", 합계금액: excelLib.formulaCell(`'${ROAD_INSURANCE_SHEET}'!B5`, 손해공제비기본값), 비고: "엔지니어링공제조합 견적 반영" },
      { label: "6. 절   사", 합계금액: 0, 비고: "미적용(정책 미정)" },
      { label: "합   계", 합계금액: excelLib.formulaCell("SUM(K12:K16)", 합계), bold: true },
      { label: "7. 부가가치세", 합계금액: excelLib.formulaCell("K18*10/100", 부가세), 비고: `합계×${rates.부가세율}%` },
      { label: "총 용 역 비", 합계금액: excelLib.formulaCell("K18+K20", 총용역비), bold: true },
    ],
  });

  const unitPriceItemDefs = criteriaResult.map((row, i) => ({
    품목명: row.세부항목 ? `[${row.phase}] ${row.업무구분} ${row.세부항목}` : `[${row.phase}] ${row.업무구분}`,
    기간: labor.rows[i].기간 || 1,
    등급별: roadCalc.GRADES.filter((g) => row.grades[g] > 0).map((g) => ({
      등급: g,
      인원: excelLib.formulaCell(laborSheetCellRefSplit(roadCalc.GRADES, g, i), row.grades[g]),
    })),
    조정됨: row.조정됨,
  }));
  excelLib.buildUnitPriceListSheet(wb.addWorksheet("4.일위대가"), {
    items: excelLib.buildUnitPriceItems(unitPriceItemDefs, wageByGrade, ROAD_SECTOR_COL),
  });

  const laborSheet = wb.addWorksheet("5.투입인원수 산정");
  excelLib.buildLaborEstimateSheet(laborSheet, { GRADES: roadCalc.GRADES, rows: roadLaborRows, splitFactors: true });
  excelLib.embedReferenceImages(wb, laborSheet, {
    buffers: readCriteriaImages("road", "투입인원수_산정기준", input.variant),
    startCol: nextFreeCol(laborSheet), row: 0, width: 420, height: 594,
  });

  const factorSheet = wb.addWorksheet(ROAD_FACTOR_SHEET);
  const factorSheetResult = excelLib.buildFactorSheet(factorSheet, {
    사업조건,
    적용계수,
    과업별적용: {
      columns: [
        { key: "업무구분", type: "name", header: "업 무 구 분" },
        { key: "환산계수", type: "qty", header: "환산계수" },
        { key: "보정계수", type: "qty", header: "보정계수" },
        { key: "비고", type: "note", header: "비 고" },
        ...roadCalc.GRADES.map((g) => ({ key: `기준_${g}`, type: "qty", header: `${g}\n(기준)` })),
        ...roadCalc.GRADES.map((g) => ({ key: `최종_${g}`, type: "qty", header: `${g}\n(최종)` })),
      ],
      rows: factorRows,
    },
  });
  if (factorSheetResult.과업별시작행 !== 과업별시작행) {
    throw new Error(`"5.투입인원수 산정"이 참조한 행(${과업별시작행})과 실제 "${ROAD_FACTOR_SHEET}" 레이아웃이 어긋났다.`);
  }
  excelLib.embedReferenceImages(wb, factorSheet, {
    buffers: readCriteriaImages("road", "환산계수_보정계수", input.variant),
    startCol: nextFreeCol(factorSheet), row: 0, width: 420, height: 594,
  });

  excelLib.buildListSheet(wb.addWorksheet("7.경비"), {
    title: "단   가   산   출   서",
    columns: [
      { key: "항목", type: "name", header: "항 목" },
      { key: "산출내역", type: "spec", header: "산 출 내 역", width: 32 },
      { key: "수량", type: "qty", header: "수 량" },
      { key: "단위", type: "unit", header: "단 위" },
      { key: "단가", type: "amount", header: "단 가" },
      { key: "금액", type: "amount", header: "금 액" },
    ],
    rows: buildDirectExpenseRows(직접경비, ["제출도서 인쇄비", "홍보비", "현장조사 경비"]),
    totalColumns: ["금액"],
  });

  const wageTable = await environmentCalc.fetchWageTableRows(admin.firestore());
  const wageSheet = wb.addWorksheet("8.노임단가");
  excelLib.buildListSheet(wageSheet, {
    title: "노   임   단   가",
    columns: [
      { key: "직종명", type: "name", header: "직 종 명", width: 14 },
      ...["기계설비", "전기", "정보통신", "건설", "환경", "원자력", "기타"].map((f) => ({ key: f, type: "amount", header: f, width: 12 })),
    ],
    rows: wageTable,
    totalColumns: [],
  });
  // 표(직종명+7개 분야, H열까지) 바로 옆 I열에 붙인다 — 인쇄 영역도 이 이미지까지 포함하도록
  // L열까지 넓혀뒀다(excelReportLibrary.js의 applyCleanPrintFrame, "8.노임단가" 전용 여유 4칸
  // 참고, 2027-01-02 사용자 보고).
  excelLib.embedReferenceImage(wb, wageSheet, { buffer: readWageNoticeImage(), col: 8, row: 0, width: 480, height: 679 });

  excelLib.buildEngineeringInsuranceSheet(wb.addWorksheet(ROAD_INSURANCE_SHEET), { 견적액: 손해공제비기본값 });

  wb.eachSheet((ws) => excelLib.applyCleanPrintFrame(ws));

  return Buffer.from(await wb.xlsx.writeBuffer());
}

// Ⅳ.예정공정표: 5개 variant(feasibility/basic/feasibility_basic/basic_detail/detail) 전부
// Ⅲ 중구분이 "1.조사/2.계획/3.설계/4.성과품 작성"으로 동일해서 신표준(표지/목차/Ⅰ~Ⅳ) 적용 완료.
// **2026-12-28(셸 통일): road 전체가 pipecleaning/directive.hwpx의 header.xml 셸(paraPr/charPr
// 41개씩·borderFill 1~5)로 통일됐다** — detail은 그날 먼저 재작성됐고, 나머지 4개(feasibility/
// basic/feasibility_basic/basic_detail)는 waterworks 계열 원본(borderFill 60여개, 본문은 이미
// 표준구조였음)을 그대로 pipecleaning 셸 위에 재조립해서 맞췄다(본문 텍스트는 보존, paraPr/charPr만
// pipecleaning id로 재매핑). 그 결과 5개 variant가 전부 같은 Ⅳ 앵커 문단 모양을 쓰게 돼서,
// variant별 분기(옛 isDetailVariant)가 더 이상 필요 없다.
// **2026-12-29~30(borderFill 2차 복구): 사용자가 한글로 5개 variant를 전부 수동편집하면서
// 위 통일 당시의 borderFill(빈칸=4/채움색=5)이 깨져, gold 정의를 새 id=5(빈칸)/6(채움)으로
// header.xml에 복원했다. 현재 유효한 매핑은 5(빈칸)/6(채움)이고, id=4는 본문 미사용 상태로
// 한글이 다른 서식으로 재활용해둔 것이라 건드리면 안 된다.
const ROAD_SCHEDULE_CATEGORIES = ["1. 조사", "2. 계획", "3. 설계", "4. 성과품 작성"];
const ROAD_SCHEDULE_WEIGHTS = [10, 20, 50, 20];
// detail(실시설계, 라이브러리 8번)은 pagePr/secPr 자체가 없는 파일이라 실측 usable width를
// 못 구해서, 다른 road variant와 똑같은 A4+여백(약 19mm) 가정값을 그대로 공유해서 쓴다(확인 필요
// 목록 참고). 나머지 4개는 템플릿(road/templates/*.hwpx) secPr 기준
// usable width = pagePr.width(59530) - margin.left/right(5400×2) = 48730로 동일.
const ROAD_USABLE_WIDTH = 48730;
async function buildRoadDirective({ variant, 용역명, 발주기관명, 과업대상지, 노선연장표시, 과업기간표시, 과업기간일수, input, 추가요구사항, 문단수정 }) {
  const templatePath = path.join(__dirname, "serviceBlueprint", "road", "templates", `${variant}.hwpx`);
  const zip = await JSZip.loadAsync(fs.readFileSync(templatePath));
  const sectionNames = Object.keys(zip.files).filter((n) => /^Contents\/section\d+\.xml$/i.test(n));

  const today = new Date().toISOString().slice(0, 10);
  const valueByToken = {
    "용역명": 용역명,
    "날짜": today,
    "발주기관명": 발주기관명,
    "과업대상지": 과업대상지,
    "노선연장": 노선연장표시,
    "도로등급": input.도로등급,
    "차로수": input.차로수,
    "과업기간": 과업기간표시,
    "성과품부수": "10", // detail(실시설계) 템플릿에만 있는 토큰(병합 전 road_detail 템플릿 그대로 재사용) — 다른 variant 템플릿엔 이 자리가 없어 무시됨.
  };

  let scheduleTableXml = "";
  if (Number.isFinite(과업기간일수) && 과업기간일수 > 0) {
    // borderFill 매핑(5=빈칸/6=채움) 경위는 위 ROAD_USABLE_WIDTH 윗부분 주석 참고.
    ({ xml: scheduleTableXml } = scheduleTableLib.buildScheduleTableXml({
      categories: ROAD_SCHEDULE_CATEGORIES,
      totalDays: 과업기간일수,
      weights: ROAD_SCHEDULE_WEIGHTS,
      usableWidth: ROAD_USABLE_WIDTH,
      emptyBorderFillIDRef: "5",
      filledBorderFillIDRef: "6",
      tblBorderFillIDRef: "5",
    }));
  }

  for (const name of sectionNames) {
    let xml = await zip.file(name).async("string");
    xml = applyParagraphEdits(xml, 문단수정);
    xml = applyGenericExtraClauses(xml, 추가요구사항);
    xml = insertAfterParagraphText(xml, "Ⅳ. 예정공정표", scheduleTableXml, { last: true });
    xml = xml.replace(/\{\{([^}]+)\}\}/g, (m, token) => {
      const value = valueByToken[token.trim()];
      return value != null ? escapeXml(value) : m;
    });
    zip.file(name, xml);
  }

  return zip.generateAsync({ type: "nodebuffer" });
}

exports.generateRoadDocuments = onCall({ memory: "512MiB", timeoutSeconds: 60 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const data = request.data || {};
  const 용역명 = String(data.용역명 || "").trim();
  const 발주기관명 = String(data.발주기관명 || "").trim();
  const 과업대상지 = String(data.과업대상지 || "").trim();
  const 과업기간일수 = Number(data.과업기간일수);
  if (!용역명 || !발주기관명 || !과업대상지) {
    throw new HttpsError("invalid-argument", "용역명·발주기관명·과업대상지를 모두 입력해주세요.");
  }
  if (!Number.isFinite(과업기간일수) || 과업기간일수 <= 0) {
    throw new HttpsError("invalid-argument", "과업기간(일수)을 올바르게 입력해주세요.");
  }

  const input = assertRoadInput(data);
  const { criteriaRows, wageByGrade, criteriaResult, labor, statement, ratiosByItem } = await runRoadCalculation(input);
  await consumeGeneration(uid);

  const 노선연장표시 = roadCalc.formatLength(input.노선연장);
  const 과업기간표시 = environmentCalc.formatPeriod(과업기간일수);

  const 추가요구사항 = sanitizeExtraClauses(data.추가요구사항);
  const 문단수정 = sanitizeParagraphEdits(data.문단수정);
  const [xlsxBuf, hwpxBuf] = await Promise.all([
    buildRoadExcel({ 용역명, 발주기관명, 과업대상지, 노선연장표시, 과업기간표시, input, criteriaRows, wageByGrade, criteriaResult, labor, statement, ratiosByItem }),
    buildRoadDirective({ 추가요구사항, 문단수정, variant: input.variant, 용역명, 발주기관명, 과업대상지, 노선연장표시, 과업기간표시, 과업기간일수, input }),
  ]);

  return {
    fileBaseName: 용역명,
    도급예정액: statement.도급예정액,
    statement,
    xlsxBase64: xlsxBuf.toString("base64"),
    hwpxBase64: hwpxBuf.toString("base64"),
  };
});

// 미리보기 — 노선연장표시가 입력값만으로 정해져서 Firestore 계산 없이도 된다.
exports.previewRoadDirective = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const data = request.data || {};
  const 용역명 = String(data.용역명 || "").trim();
  const 발주기관명 = String(data.발주기관명 || "").trim();
  const 과업대상지 = String(data.과업대상지 || "").trim();
  const 과업기간일수 = Number(data.과업기간일수);
  if (!용역명 || !발주기관명 || !과업대상지) {
    throw new HttpsError("invalid-argument", "용역명·발주기관명·과업대상지를 모두 입력해주세요.");
  }
  if (!Number.isFinite(과업기간일수) || 과업기간일수 <= 0) {
    throw new HttpsError("invalid-argument", "과업기간(일수)을 올바르게 입력해주세요.");
  }

  const input = assertRoadInput(data);
  const 노선연장표시 = roadCalc.formatLength(input.노선연장);
  const 과업기간표시 = environmentCalc.formatPeriod(과업기간일수);

  const 추가요구사항 = sanitizeExtraClauses(data.추가요구사항);
  const 문단수정 = sanitizeParagraphEdits(data.문단수정);
  const hwpxBuf = await buildRoadDirective({ 추가요구사항, 문단수정, variant: input.variant, 용역명, 발주기관명, 과업대상지, 노선연장표시, 과업기간표시, 과업기간일수, input });
  return { previewText: await extractReadableText(hwpxBuf) };
});

// ── 조경설계(기본설계/실시설계/기본및실시설계/BF예비인증) 대행비 산정 ──────────────────────
// 산업통상자원부 고시 [24년 공표] 「조경 설계 표준품셈」을 코드로 옮긴 것(2026-12-13, 사용자가
// 산출근거 라이브러리에 직접 등재한 PDF를 전수 대조해 작성 — landscape/calc.js 파일 상단 주석 참고).
// basic/detail/basic_detail 3개 variant는 입력 모양(면적·성격·난이도)이 완전히 같고, bf만
// 보정계수 구조 자체가 달라(공원유형·시설면적) 입력 검증 분기를 variant로 나눈다.
const LANDSCAPE_STAGE_LABELS = {
  basic: "기본설계",
  detail: "실시설계",
  basic_detail: "기본및실시설계",
  bf: "BF예비인증",
};
function landscapeVariant(단계) {
  return Object.keys(LANDSCAPE_STAGE_LABELS).find((k) => LANDSCAPE_STAGE_LABELS[k] === 단계);
}

function assertLandscapeInput(data) {
  const d = data || {};
  const variant = landscapeVariant(d.단계);
  if (!variant) {
    throw new HttpsError("invalid-argument", `단계를 올바르게 선택해주세요. (${Object.values(LANDSCAPE_STAGE_LABELS).join("/")})`);
  }
  const input = { variant, 단계: d.단계, rates: d.rates ? d.rates : {}, 조정항목: sanitizeAdjustments(d.조정항목) };

  if (variant === "bf") {
    if (!(d.공원유형 in landscapeCalc.BF_PARK_TYPE_COEF)) {
      throw new HttpsError("invalid-argument", `공원유형을 올바르게 선택해주세요. (${Object.keys(landscapeCalc.BF_PARK_TYPE_COEF).join("/")})`);
    }
    const 시설면적 = Number(d.시설면적);
    if (!Number.isFinite(시설면적) || 시설면적 <= 0) {
      throw new HttpsError("invalid-argument", "시설면적(㎡)을 올바르게 입력해주세요.");
    }
    input.공원유형 = d.공원유형;
    input.시설면적 = 시설면적;
  } else {
    const 면적 = Number(d.면적);
    if (!Number.isFinite(면적) || 면적 <= 0) {
      throw new HttpsError("invalid-argument", "대상 면적(㎡)을 올바르게 입력해주세요.");
    }
    if (!(d.성격 in landscapeCalc.SEONGGYEOK_COEF)) {
      throw new HttpsError("invalid-argument", `대상지 성격을 올바르게 선택해주세요. (${Object.keys(landscapeCalc.SEONGGYEOK_COEF).join("/")})`);
    }
    const nanidoMap = landscapeCalc.NANIDO_COEF[d.성격] || {};
    if (!(d.난이도 in nanidoMap)) {
      throw new HttpsError("invalid-argument", `업무난이도를 올바르게 선택해주세요. (${Object.keys(nanidoMap).join("/")})`);
    }
    input.면적 = 면적;
    input.성격 = d.성격;
    input.난이도 = d.난이도;
  }
  return input;
}

async function runLandscapeCalculation(input) {
  const db = admin.firestore();
  const [criteriaRows, wageByGrade] = await Promise.all([
    landscapeCalc.fetchCriteriaRows(db, input.variant),
    landscapeCalc.fetchWageByGrade(db),
  ]);
  let criteriaResult = landscapeCalc.computeCriteriaResult(input.variant, criteriaRows, input);
  let adjustmentNotes = [];
  let ratiosByItem = {};
  if (input.조정항목 && input.조정항목.length) {
    const baseLabor = landscapeCalc.computeLaborCost(criteriaResult, wageByGrade);
    const applied = applyItemAdjustments(criteriaResult, baseLabor.rows, input.조정항목);
    criteriaResult = applied.criteriaResult;
    adjustmentNotes = applied.notes;
    ratiosByItem = applied.ratiosByItem;
  }
  const labor = landscapeCalc.computeLaborCost(criteriaResult, wageByGrade);
  const statement = environmentCalc.computeStatement(labor.직접인건비, input.rates);
  return { criteriaRows, wageByGrade, criteriaResult, labor, statement, adjustmentNotes, ratiosByItem };
}

// 미리보기 — 금액 계산만 돌려준다(파일 생성 없음, AI 호출 없음이라 포인트 과금도 없음).
exports.calculateLandscapeFee = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const input = assertLandscapeInput(request.data);
  const { criteriaRows, labor, statement, adjustmentNotes } = await runLandscapeCalculation(input);

  const technicalRows = labor.rows
    .map((r, i) => ({
      업무구분: r.업무구분, 단위: r.단위, grades: r.grades, 기간: r.기간, 계: r.계,
      정의: criteriaRows[i] && criteriaRows[i].정의,
      조정됨: !!r.조정됨, 조정사유: r.조정사유,
    }))
    .filter((r) => r.계 > 0 || r.조정됨);

  return { technicalRows, 직접인건비: labor.직접인건비, statement, adjustmentNotes };
});

const LANDSCAPE_SECTOR_COL = 5; // 노임단가표 "건설" 열 — landscapeCalc.WAGE_FIELD와 일치
const LANDSCAPE_FACTOR_SHEET = "6.보정계수·환산계수 산출";
const LANDSCAPE_INSURANCE_SHEET = "9.엔지니어링공제비";

async function buildLandscapeExcel({
  용역명, 발주기관명, 과업대상지, 과업기간표시,
  input, criteriaRows, wageByGrade, criteriaResult, labor, statement,
  ratiosByItem = {},
}) {
  const ExcelJS = require("exceljs");

  const factorRows = criteriaRows.map((row, i) => {
    const entry = {
      업무구분: row.업무구분,
      환산계수: criteriaResult[i].환산계수,
      보정계수: criteriaResult[i].보정계수,
      비고: criteriaResult[i].비고,
    };
    landscapeCalc.GRADES.forEach((g) => {
      entry[`기준_${g}`] = row.grades[g] || "";
      entry[`최종_${g}`] = criteriaResult[i].grades[g] || "";
    });
    return entry;
  });

  const 사업조건 = input.variant === "bf"
    ? [
        { 항목: "단계", 값: LANDSCAPE_STAGE_LABELS[input.variant] },
        { 항목: "공원유형", 값: input.공원유형 },
        { 항목: "시설면적", 값: landscapeCalc.formatArea(input.시설면적) },
      ]
    : [
        { 항목: "단계", 값: LANDSCAPE_STAGE_LABELS[input.variant] },
        { 항목: "대상 면적", 값: landscapeCalc.formatArea(input.면적) },
        { 항목: "대상지 성격", 값: input.성격 },
        { 항목: "업무난이도", 값: input.난이도 },
      ];
  const 적용계수 = input.variant === "bf"
    ? [{ 항목: "보정계수(업무난이도×시설면적)", 값: landscapeCalc.computeBfCorrectionFactor(input) }]
    : [{ 항목: "보정계수(성격×난이도)", 값: landscapeCalc.computeCorrectionFactor(input) }];
  const 과업별시작행 = excelLib.factorSheetTaskStartRow(사업조건.length, 적용계수.length);

  const laborItems = criteriaRows.map((row, i) => ({
    업무구분: row.업무구분,
    단위: row.단위,
    기간: labor.rows[i].기간 || 1,
    counts: row.grades,
    환산계수: excelLib.formulaCell(`'${LANDSCAPE_FACTOR_SHEET}'!B${과업별시작행 + i}`, factorRows[i].환산계수),
    보정계수: adjustedFactorCell(`'${LANDSCAPE_FACTOR_SHEET}'!C${과업별시작행 + i}`, factorRows[i].보정계수, ratiosByItem[row.업무구분]),
    조정됨: ratiosByItem[row.업무구분] != null,
  }));
  const { rows: landscapeLaborRows, 직접인건비 } = excelLib.buildLaborRows(laborItems, landscapeCalc.GRADES, wageByGrade, LANDSCAPE_SECTOR_COL, 3, {}, { splitFactors: true });
  const landscapeMoneyCol = excelLib.gradeColLetter(landscapeCalc.GRADES.length + 4);
  const laborRange = `${landscapeMoneyCol}3:${landscapeMoneyCol}${2 + laborItems.length}`;

  const { rates } = statement;
  const byType = Object.fromEntries(statement.rows.map((r) => [r.공종, r.금액]));
  const 직접경비 = rates.직접경비;
  const 제경비 = byType["제경비"];
  const 기술료 = byType["기술료"];
  const 소계 = 직접인건비 + 직접경비 + 제경비 + 기술료;
  const 손해공제비기본값 = byType["손해공제비"];
  const 합계 = 소계 + 손해공제비기본값;
  const 부가세 = byType["부가가치세"];
  const 총용역비 = statement.도급예정액;

  const today = new Date();
  const 연도 = `${today.getFullYear()}년`;
  const 작성연월 = `${today.getFullYear()}년 ${today.getMonth() + 1}월`;

  const wb = new ExcelJS.Workbook();

  excelLib.buildCoverPageSheet(wb.addWorksheet("1.설계표지"), { 연도, 용역명, 발주기관명 });

  excelLib.buildSummarySheet(wb.addWorksheet("2.갑지"), {
    용역명,
    작성연월,
    사업위치: 과업대상지,
    사업개요: 사업조건.map((c) => `${c.항목} : ${c.값}`),
    사업기간: 과업기간표시,
    총용역비: excelLib.formulaCell("'3.총괄'!K22", 총용역비),
    순용역비: excelLib.formulaCell("'3.총괄'!K18", 합계),
    부가가치세: excelLib.formulaCell("'3.총괄'!K20", 부가세),
    발주기관명,
  });

  excelLib.buildOverallSheet(wb.addWorksheet("3.총괄"), {
    용역명,
    rows: [
      { label: "1. 직접인건비", 노무비: excelLib.formulaCell(`SUM('5.투입인원수 산정'!${laborRange})`, 직접인건비), 합계금액: excelLib.formulaCell("F4", 직접인건비) },
      { label: "2. 직접경비", 경비금액: excelLib.formulaCell("'7.경비'!F6", 직접경비), 합계금액: excelLib.formulaCell("J6", 직접경비) },
      { label: "3. 제경비", 합계금액: excelLib.formulaCell("K4*110/100", 제경비), 비고: `직접인건비×${rates.제경비율}%` },
      { label: "4. 기술료", 합계금액: excelLib.formulaCell("(K4+K8)*20/100", 기술료), 비고: `(직접인건비+제경비)×${rates.기술료율}%` },
      { label: "소   계", 합계금액: excelLib.formulaCell("SUM(K4:K10)", 소계), bold: true },
      { label: "5. 손해배상공제료", 합계금액: excelLib.formulaCell(`'${LANDSCAPE_INSURANCE_SHEET}'!B5`, 손해공제비기본값), 비고: "엔지니어링공제조합 견적 반영" },
      { label: "6. 절   사", 합계금액: 0, 비고: "미적용(정책 미정)" },
      { label: "합   계", 합계금액: excelLib.formulaCell("SUM(K12:K16)", 합계), bold: true },
      { label: "7. 부가가치세", 합계금액: excelLib.formulaCell("K18*10/100", 부가세), 비고: `합계×${rates.부가세율}%` },
      { label: "총 용 역 비", 합계금액: excelLib.formulaCell("K18+K20", 총용역비), bold: true },
    ],
  });

  const unitPriceItemDefs = criteriaResult.map((row, i) => ({
    품목명: row.업무구분,
    기간: labor.rows[i].기간 || 1,
    등급별: landscapeCalc.GRADES.filter((g) => row.grades[g] > 0).map((g) => ({
      등급: g,
      인원: excelLib.formulaCell(laborSheetCellRefSplit(landscapeCalc.GRADES, g, i), row.grades[g]),
    })),
    조정됨: row.조정됨,
  }));
  excelLib.buildUnitPriceListSheet(wb.addWorksheet("4.일위대가"), {
    items: excelLib.buildUnitPriceItems(unitPriceItemDefs, wageByGrade, LANDSCAPE_SECTOR_COL),
  });

  const laborSheet = wb.addWorksheet("5.투입인원수 산정");
  excelLib.buildLaborEstimateSheet(laborSheet, { GRADES: landscapeCalc.GRADES, rows: landscapeLaborRows, splitFactors: true });
  excelLib.embedReferenceImages(wb, laborSheet, {
    buffers: readCriteriaImages("landscape", "투입인원수_산정기준", input.variant),
    startCol: nextFreeCol(laborSheet), row: 0, width: 420, height: 594,
  });

  const factorSheet = wb.addWorksheet(LANDSCAPE_FACTOR_SHEET);
  const factorSheetResult = excelLib.buildFactorSheet(factorSheet, {
    사업조건,
    적용계수,
    과업별적용: {
      columns: [
        { key: "업무구분", type: "name", header: "업 무 구 분" },
        { key: "환산계수", type: "qty", header: "환산계수" },
        { key: "보정계수", type: "qty", header: "보정계수" },
        { key: "비고", type: "note", header: "비 고", width: 28 },
        ...landscapeCalc.GRADES.map((g) => ({ key: `기준_${g}`, type: "qty", header: `${g}\n(기준)` })),
        ...landscapeCalc.GRADES.map((g) => ({ key: `최종_${g}`, type: "qty", header: `${g}\n(최종)` })),
      ],
      rows: factorRows,
    },
  });
  if (factorSheetResult.과업별시작행 !== 과업별시작행) {
    throw new Error(`"5.투입인원수 산정"이 참조한 행(${과업별시작행})과 실제 "${LANDSCAPE_FACTOR_SHEET}" 레이아웃이 어긋났다.`);
  }
  excelLib.embedReferenceImages(wb, factorSheet, {
    buffers: readCriteriaImages("landscape", "환산계수_보정계수", input.variant),
    startCol: nextFreeCol(factorSheet), row: 0, width: 420, height: 594,
  });

  excelLib.buildListSheet(wb.addWorksheet("7.경비"), {
    title: "단   가   산   출   서",
    columns: [
      { key: "항목", type: "name", header: "항 목" },
      { key: "산출내역", type: "spec", header: "산 출 내 역", width: 32 },
      { key: "수량", type: "qty", header: "수 량" },
      { key: "단위", type: "unit", header: "단 위" },
      { key: "단가", type: "amount", header: "단 가" },
      { key: "금액", type: "amount", header: "금 액" },
    ],
    rows: buildDirectExpenseRows(직접경비, ["제출도서 인쇄비", "홍보비", "현장조사 경비"]),
    totalColumns: ["금액"],
  });

  const wageTable = await environmentCalc.fetchWageTableRows(admin.firestore());
  const wageSheet = wb.addWorksheet("8.노임단가");
  excelLib.buildListSheet(wageSheet, {
    title: "노   임   단   가",
    columns: [
      { key: "직종명", type: "name", header: "직 종 명", width: 14 },
      ...["기계설비", "전기", "정보통신", "건설", "환경", "원자력", "기타"].map((f) => ({ key: f, type: "amount", header: f, width: 12 })),
    ],
    rows: wageTable,
    totalColumns: [],
  });
  // 표(직종명+7개 분야, H열까지) 바로 옆 I열에 붙인다 — 인쇄 영역도 이 이미지까지 포함하도록
  // L열까지 넓혀뒀다(excelReportLibrary.js의 applyCleanPrintFrame, "8.노임단가" 전용 여유 4칸
  // 참고, 2027-01-02 사용자 보고).
  excelLib.embedReferenceImage(wb, wageSheet, { buffer: readWageNoticeImage(), col: 8, row: 0, width: 480, height: 679 });

  excelLib.buildEngineeringInsuranceSheet(wb.addWorksheet(LANDSCAPE_INSURANCE_SHEET), { 견적액: 손해공제비기본값 });

  wb.eachSheet((ws) => excelLib.applyCleanPrintFrame(ws));

  return Buffer.from(await wb.xlsx.writeBuffer());
}

// 과업지시서 템플릿은 2026-12-13에 "[24년 공표] 조경 설계 표준품셈" 원문(가.정의 및 적용범위,
// 다.업무별 주요내용/부록Ⅱ 세부 업무의 정의)을 그대로 근거로 삼아 초안을 생성했다 — 다른 바구니와
// 달리 실제 공고문 사례를 구하지 못해 품셈 원문 기반으로만 작성한 "초안" 단계이니, 배포 전 한 번
// 검토를 권한다(§산출근거 라이브러리/43~46. 조경설계(...)에 원문 발췌·업무정의 PDF를 같이 둠).
// Ⅳ.예정공정표: criteria 업무구분이 아니라 Ⅲ섹션 중구분(조사/설계안작성/.../기술협의)을 그대로
// 쓴다 — 2026-12-28 과업지시서 표준 재작성(surgical 방식, landscape 바구니).
const LANDSCAPE_SCHEDULE_CATEGORIES_BY_VARIANT = {
  basic: ["1. 조사", "2. 설계안 작성", "3. 기본설계", "4. 성과품 작성", "5. 기술협의"],
  basic_detail: ["1. 조사", "2. 설계안 작성", "3. 기본 및 실시설계", "4. 성과품 작성", "5. 기술협의"],
  detail: ["1. 조사", "2. 설계안 작성", "3. 실시설계", "4. 성과품 작성", "5. 기술협의"],
  bf: ["1. 계획 수립", "2. 도서 작성", "3. 인증 심의"],
};
const LANDSCAPE_SCHEDULE_WEIGHTS_BY_VARIANT = {
  basic: [10, 15, 45, 15, 15],
  basic_detail: [10, 15, 45, 15, 15],
  detail: [10, 15, 45, 15, 15],
  bf: [30, 40, 30],
};
// 템플릿(basic.hwpx 등) secPr 기준 usable width = pagePr.width(59530) - margin.left/right(5400×2) = 48730.
const LANDSCAPE_USABLE_WIDTH = 48730;
// 2026-12-28 pipecleaning 셸로 서식 통일 — header.xml이 pipecleaning 걸로 완전 교체되면서
// Ⅳ 헤더 문단도 환경/댐과 동일한 id=2/paraPr=36/charPr=36 패턴으로 바뀌었다(4개 variant 전부 동일).
async function buildLandscapeDirective({ variant, 용역명, 발주기관명, 과업대상지, 과업기간표시, 과업기간일수, input, 추가요구사항, 문단수정 }) {
  const templatePath = path.join(__dirname, "serviceBlueprint", "landscape", "templates", `${variant}.hwpx`);
  const zip = await JSZip.loadAsync(fs.readFileSync(templatePath));
  const sectionNames = Object.keys(zip.files).filter((n) => /^Contents\/section\d+\.xml$/i.test(n));

  const today = new Date().toISOString().slice(0, 10);
  const valueByToken = variant === "bf"
    ? {
        "용역명": 용역명, "날짜": today, "발주기관명": 발주기관명, "과업대상지": 과업대상지,
        "공원유형": input.공원유형, "시설면적": landscapeCalc.formatArea(input.시설면적),
        "과업기간": 과업기간표시,
      }
    : {
        "용역명": 용역명, "날짜": today, "발주기관명": 발주기관명, "과업대상지": 과업대상지,
        "면적": landscapeCalc.formatArea(input.면적), "성격": input.성격, "난이도": input.난이도,
        "과업기간": 과업기간표시,
      };

  const scheduleCategories = LANDSCAPE_SCHEDULE_CATEGORIES_BY_VARIANT[variant];
  let scheduleTableXml = "";
  if (scheduleCategories && Number.isFinite(과업기간일수) && 과업기간일수 > 0) {
    ({ xml: scheduleTableXml } = scheduleTableLib.buildScheduleTableXml({
      categories: scheduleCategories,
      totalDays: 과업기간일수,
      weights: LANDSCAPE_SCHEDULE_WEIGHTS_BY_VARIANT[variant],
      usableWidth: LANDSCAPE_USABLE_WIDTH,
      // header.xml이 pipecleaning 걸로 완전 교체돼 borderFill도 pipecleaning 기본 체계(4=빈칸/
      // 5=채움색)를 그대로 쓴다(과거 61/62는 옛 header.xml 전용이었음, 더 이상 유효하지 않음).
      emptyBorderFillIDRef: "4",
      filledBorderFillIDRef: "5",
      tblBorderFillIDRef: "4",
    }));
  }

  for (const name of sectionNames) {
    let xml = await zip.file(name).async("string");
    xml = applyParagraphEdits(xml, 문단수정);
    xml = applyGenericExtraClauses(xml, 추가요구사항);
    xml = insertAfterParagraphText(xml, "Ⅳ. 예정공정표", scheduleTableXml, { last: true });
    xml = xml.replace(/\{\{([^}]+)\}\}/g, (m, token) => {
      const value = valueByToken[token.trim()];
      return value != null ? escapeXml(value) : m;
    });
    zip.file(name, xml);
  }

  return zip.generateAsync({ type: "nodebuffer" });
}

exports.generateLandscapeDocuments = onCall({ memory: "512MiB", timeoutSeconds: 60 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const data = request.data || {};
  const 용역명 = String(data.용역명 || "").trim();
  const 발주기관명 = String(data.발주기관명 || "").trim();
  const 과업대상지 = String(data.과업대상지 || "").trim();
  const 과업기간일수 = Number(data.과업기간일수);
  if (!용역명 || !발주기관명 || !과업대상지) {
    throw new HttpsError("invalid-argument", "용역명·발주기관명·과업대상지를 모두 입력해주세요.");
  }
  if (!Number.isFinite(과업기간일수) || 과업기간일수 <= 0) {
    throw new HttpsError("invalid-argument", "과업기간(일수)을 올바르게 입력해주세요.");
  }

  const input = assertLandscapeInput(data);
  const { criteriaRows, wageByGrade, criteriaResult, labor, statement, ratiosByItem } = await runLandscapeCalculation(input);
  await consumeGeneration(uid);

  const 과업기간표시 = environmentCalc.formatPeriod(과업기간일수);

  const 추가요구사항 = sanitizeExtraClauses(data.추가요구사항);
  const 문단수정 = sanitizeParagraphEdits(data.문단수정);
  const [xlsxBuf, hwpxBuf] = await Promise.all([
    buildLandscapeExcel({ 용역명, 발주기관명, 과업대상지, 과업기간표시, input, criteriaRows, wageByGrade, criteriaResult, labor, statement, ratiosByItem }),
    buildLandscapeDirective({ 추가요구사항, 문단수정, variant: input.variant, 용역명, 발주기관명, 과업대상지, 과업기간표시, 과업기간일수, input }),
  ]);

  return {
    fileBaseName: 용역명,
    도급예정액: statement.도급예정액,
    statement,
    xlsxBase64: xlsxBuf.toString("base64"),
    hwpxBase64: hwpxBuf.toString("base64"),
  };
});

// 1회성 관리자 시딩 함수(seedLandscapeCriteria)는 Firestore 업로드 완료 후 제거함(다른 바구니
// 때와 동일한 관례) — pumsem_landscape_criteria_{basic,detail,basic_detail,bf} 4개 컬렉션
// 업로드 완료(2026-12-14, {"basic":27,"detail":27,"basic_detail":28,"bf":5}).

// 미리보기 — Firestore 계산 없이도 된다.
exports.previewLandscapeDirective = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const data = request.data || {};
  const 용역명 = String(data.용역명 || "").trim();
  const 발주기관명 = String(data.발주기관명 || "").trim();
  const 과업대상지 = String(data.과업대상지 || "").trim();
  const 과업기간일수 = Number(data.과업기간일수);
  if (!용역명 || !발주기관명 || !과업대상지) {
    throw new HttpsError("invalid-argument", "용역명·발주기관명·과업대상지를 모두 입력해주세요.");
  }
  if (!Number.isFinite(과업기간일수) || 과업기간일수 <= 0) {
    throw new HttpsError("invalid-argument", "과업기간(일수)을 올바르게 입력해주세요.");
  }

  const input = assertLandscapeInput(data);
  const 과업기간표시 = environmentCalc.formatPeriod(과업기간일수);

  const 추가요구사항 = sanitizeExtraClauses(data.추가요구사항);
  const 문단수정 = sanitizeParagraphEdits(data.문단수정);
  const hwpxBuf = await buildLandscapeDirective({ 추가요구사항, 문단수정, variant: input.variant, 용역명, 발주기관명, 과업대상지, 과업기간표시, 과업기간일수, input });
  return { previewText: await extractReadableText(hwpxBuf) };
});

// ── 철도(노반)(타당성조사/타당성조사및기본계획/기본설계/실시설계/기본설계및실시설계) —
// 「건설엔지니어링 대가 등에 관한 기준」[별표1] 제2장 철도(노반)분야 설계 2-1~2-5를 코드로
// 옮긴 것(2026-12-16, 산출근거 라이브러리 13~17번 폴더 이미지 직접 대조 후
// serviceBlueprint/railway/calc.js에 구현). road 섹션의 assertRoadInput/runRoadCalculation/
// buildRoadExcel/buildRoadDirective 패턴을 그대로 본떴다 — 다른 점은 variant가 "simple"(교량·
// 터널을 개소 수 하나로만 받음, BIM 질문 없음)과 "complex"(①~⑧ 8개 환산계수 코드 + BIM설계
// 적용시 grades_bim로 치환 + BIM 전용 신설 업무 bimOnly)로 나뉜다는 점(railwayCalc.SIMPLE_VARIANTS/
// COMPLEX_VARIANTS 참고).
const RAILWAY_STAGE_LABELS = {
  feasibility: "타당성조사",
  feasibility_basic: "타당성조사및기본계획",
  basic: "기본설계",
  detail: "실시설계",
  basic_detail: "기본설계및실시설계",
};
function railwayVariant(단계) {
  return Object.keys(RAILWAY_STAGE_LABELS).find((k) => RAILWAY_STAGE_LABELS[k] === 단계);
}

function assertRailwayInput(data) {
  const d = data || {};
  const variant = railwayVariant(d.단계);
  if (!variant) {
    throw new HttpsError("invalid-argument", `단계를 올바르게 선택해주세요. (${Object.values(RAILWAY_STAGE_LABELS).join("/")})`);
  }
  const num = (v) => Math.max(0, Number(v) || 0);

  const 노선연장 = Number(d.노선연장);
  if (!Number.isFinite(노선연장) || 노선연장 <= 0) {
    throw new HttpsError("invalid-argument", "노선연장(km)을 올바르게 입력해주세요.");
  }

  const corr = railwayCalc.CORR_VALUES[variant];
  if (!(d.철도유형 in corr.철도유형)) {
    throw new HttpsError("invalid-argument", `철도유형을 올바르게 선택해주세요. (${Object.keys(corr.철도유형).join("/")})`);
  }
  if (!(d.공사성격 in corr.공사성격)) {
    throw new HttpsError("invalid-argument", `공사성격을 올바르게 선택해주세요. (${Object.keys(corr.공사성격).join("/")})`);
  }
  if (!(d.지역특성 in corr.지역특성)) {
    throw new HttpsError("invalid-argument", `지역특성을 올바르게 선택해주세요. (${Object.keys(corr.지역특성).join("/")})`);
  }

  const input = {
    variant,
    단계: d.단계,
    노선연장,
    철도유형: d.철도유형,
    공사성격: d.공사성격,
    지역특성: d.지역특성,
    rates: d.rates ? d.rates : {},
    조정항목: sanitizeAdjustments(d.조정항목),
  };

  if (railwayCalc.SIMPLE_VARIANTS.includes(variant)) {
    // 타당성조사·타당성조사및기본계획 — 교량·터널 전부 "개소 수" 하나만 받는 단순식.
    input.교량개소 = num(d.교량개소);
    input.터널개소 = num(d.터널개소);
  } else {
    const 교량있음 = !!d.교량있음;
    const 터널있음 = !!d.터널있음;
    input.BIM적용 = !!d.BIM적용;
    input.교량연장 = 교량있음 ? { A50: num(d.교량연장?.A50), B20to50: num(d.교량연장?.B20to50), C20under: num(d.교량연장?.C20under) } : null;
    input.교량개소 = 교량있음 ? { D50: num(d.교량개소?.D50), E20to50: num(d.교량개소?.E20to50), F20under: num(d.교량개소?.F20under) } : null;
    input.터널연장 = 터널있음 ? { G1: num(d.터널연장?.G1), H2: num(d.터널연장?.H2), I3: num(d.터널연장?.I3) } : null;
    input.터널개소 = 터널있음 ? { J1: num(d.터널개소?.J1), K2: num(d.터널개소?.K2), L3: num(d.터널개소?.L3) } : null;
    input.연약지반연장 = num(d.연약지반연장);
    // 토공연장은 질문하지 않고 노선연장을 그대로 쓴다(road의 "도로연장" 기본값 관례와 동일) —
    // 사용자가 별도 값을 준 경우에만 그 값을 쓴다.
    input.토공연장 = d.토공연장 != null && d.토공연장 !== "" ? num(d.토공연장) : 노선연장;
  }
  return input;
}

async function runRailwayCalculation(input) {
  const db = admin.firestore();
  const [criteriaRows, reductionRows, wageByGrade] = await Promise.all([
    railwayCalc.fetchCriteriaRows(db, input.variant),
    railwayCalc.fetchReductionRows(db, input.variant),
    railwayCalc.fetchWageByGrade(db),
  ]);
  let criteriaResult = railwayCalc.computeCriteriaResult(input.variant, criteriaRows, input, reductionRows);
  let adjustmentNotes = [];
  let ratiosByItem = {};
  if (input.조정항목 && input.조정항목.length) {
    const baseLabor = railwayCalc.computeLaborCost(criteriaResult, wageByGrade);
    const applied = applyItemAdjustments(criteriaResult, baseLabor.rows, input.조정항목);
    criteriaResult = applied.criteriaResult;
    adjustmentNotes = applied.notes;
    ratiosByItem = applied.ratiosByItem;
  }
  const labor = railwayCalc.computeLaborCost(criteriaResult, wageByGrade);
  const statement = environmentCalc.computeStatement(labor.직접인건비, input.rates);
  return { criteriaRows, reductionRows, wageByGrade, criteriaResult, labor, statement, adjustmentNotes, ratiosByItem };
}

// 미리보기 — 금액 계산만 돌려준다(파일 생성 없음, AI 호출 없음이라 포인트 과금도 없음).
exports.calculateRailwayFee = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const input = assertRailwayInput(request.data);
  const { criteriaRows, labor, statement, adjustmentNotes } = await runRailwayCalculation(input);

  const technicalRows = labor.rows
    .map((r, i) => ({
      phase: r.phase, 업무구분: r.업무구분, 세부항목: r.세부항목, 단위: r.단위, grades: r.grades, 기간: r.기간, 계: r.계,
      정의: criteriaRows[i] && criteriaRows[i].정의,
      조정됨: !!r.조정됨, 조정사유: r.조정사유,
    }))
    .filter((r) => r.계 > 0 || r.조정됨);

  return { technicalRows, 직접인건비: labor.직접인건비, statement, adjustmentNotes };
});

const RAILWAY_SECTOR_COL = 5; // 노임단가표 "건설" 열 — railwayCalc.WAGE_FIELD와 일치
const RAILWAY_FACTOR_SHEET = "6.보정계수·환산계수 산출";
const RAILWAY_INSURANCE_SHEET = "9.엔지니어링공제비";

async function buildRailwayExcel({
  용역명, 발주기관명, 과업대상지, 노선연장표시, 과업기간표시,
  input, criteriaRows, wageByGrade, criteriaResult, labor, statement,
  ratiosByItem = {},
}) {
  const ExcelJS = require("exceljs");

  const factorRows = criteriaRows.map((row, i) => {
    const label = row.세부항목 ? `${row.업무구분} - ${row.세부항목}` : row.업무구분;
    const entry = {
      업무구분: `[${row.phase}] ${label}`,
      환산계수: criteriaResult[i].환산계수,
      보정계수: criteriaResult[i].보정계수,
      비고: criteriaResult[i].비고 || `환산계수 ${row.환산계수 || "없음"}`,
    };
    railwayCalc.GRADES.forEach((g) => {
      entry[`기준_${g}`] = row.grades[g] || "";
      entry[`최종_${g}`] = criteriaResult[i].grades[g] || "";
    });
    return entry;
  });

  const 사업조건 = [
    { 항목: "단계", 값: RAILWAY_STAGE_LABELS[input.variant] },
    { 항목: "노선연장", 값: 노선연장표시 },
    { 항목: "철도유형", 값: input.철도유형 },
    { 항목: "공사성격", 값: input.공사성격 },
    { 항목: "지역특성", 값: input.지역특성 },
  ];
  if (railwayCalc.isComplex(input.variant)) {
    사업조건.push({ 항목: "BIM설계", 값: input.BIM적용 ? "적용" : "미적용" });
  }
  사업조건.push(
    { 항목: "교량", 값: (input.교량연장 || input.교량개소) ? "있음" : "없음" },
    { 항목: "터널", 값: (input.터널연장 || input.터널개소) ? "있음" : "없음" },
  );
  if (railwayCalc.isComplex(input.variant)) {
    사업조건.push({ 항목: "연약지반연장", 값: input.연약지반연장 ? railwayCalc.formatLength(input.연약지반연장) : "없음" });
  }

  const corr = railwayCalc.computeCorrectionFactors(input.variant, input);
  const 적용계수 = Object.keys(corr).map((key) => ({ 항목: `보정계수(${key})`, 값: corr[key], 설명: input[key] }));
  const 과업별시작행 = excelLib.factorSheetTaskStartRow(사업조건.length, 적용계수.length);

  const laborItems = criteriaRows.map((row, i) => ({
    업무구분: row.세부항목 ? `[${row.phase}] ${row.업무구분} - ${row.세부항목}` : `[${row.phase}] ${row.업무구분}`,
    단위: row.단위,
    기간: labor.rows[i].기간 || 1,
    counts: row.grades,
    환산계수: excelLib.formulaCell(`'${RAILWAY_FACTOR_SHEET}'!B${과업별시작행 + i}`, factorRows[i].환산계수),
    보정계수: adjustedFactorCell(`'${RAILWAY_FACTOR_SHEET}'!C${과업별시작행 + i}`, factorRows[i].보정계수, ratiosByItem[row.업무구분]),
    조정됨: ratiosByItem[row.업무구분] != null,
  }));
  const { rows: railwayLaborRows, 직접인건비 } = excelLib.buildLaborRows(laborItems, railwayCalc.GRADES, wageByGrade, RAILWAY_SECTOR_COL, 3, {}, { splitFactors: true });
  const railwayMoneyCol = excelLib.gradeColLetter(railwayCalc.GRADES.length + 4);
  const laborRange = `${railwayMoneyCol}3:${railwayMoneyCol}${2 + laborItems.length}`;

  const { rates } = statement;
  const byType = Object.fromEntries(statement.rows.map((r) => [r.공종, r.금액]));
  const 직접경비 = rates.직접경비;
  const 제경비 = byType["제경비"];
  const 기술료 = byType["기술료"];
  const 소계 = 직접인건비 + 직접경비 + 제경비 + 기술료;
  const 손해공제비기본값 = byType["손해공제비"];
  const 합계 = 소계 + 손해공제비기본값;
  const 부가세 = byType["부가가치세"];
  const 총용역비 = statement.도급예정액;

  const today = new Date();
  const 연도 = `${today.getFullYear()}년`;
  const 작성연월 = `${today.getFullYear()}년 ${today.getMonth() + 1}월`;

  const wb = new ExcelJS.Workbook();

  excelLib.buildCoverPageSheet(wb.addWorksheet("1.설계표지"), { 연도, 용역명, 발주기관명 });

  excelLib.buildSummarySheet(wb.addWorksheet("2.갑지"), {
    용역명,
    작성연월,
    사업위치: 과업대상지,
    사업개요: [`단계 : ${RAILWAY_STAGE_LABELS[input.variant]}`, `노선연장 : ${노선연장표시}`, `철도유형 : ${input.철도유형}`, `공사성격 : ${input.공사성격}`],
    사업기간: 과업기간표시,
    총용역비: excelLib.formulaCell("'3.총괄'!K22", 총용역비),
    순용역비: excelLib.formulaCell("'3.총괄'!K18", 합계),
    부가가치세: excelLib.formulaCell("'3.총괄'!K20", 부가세),
    발주기관명,
  });

  excelLib.buildOverallSheet(wb.addWorksheet("3.총괄"), {
    용역명,
    rows: [
      { label: "1. 직접인건비", 노무비: excelLib.formulaCell(`SUM('5.투입인원수 산정'!${laborRange})`, 직접인건비), 합계금액: excelLib.formulaCell("F4", 직접인건비) },
      { label: "2. 직접경비", 경비금액: excelLib.formulaCell("'7.경비'!F6", 직접경비), 합계금액: excelLib.formulaCell("J6", 직접경비) },
      { label: "3. 제경비", 합계금액: excelLib.formulaCell("K4*110/100", 제경비), 비고: `직접인건비×${rates.제경비율}%` },
      { label: "4. 기술료", 합계금액: excelLib.formulaCell("(K4+K8)*20/100", 기술료), 비고: `(직접인건비+제경비)×${rates.기술료율}%` },
      { label: "소   계", 합계금액: excelLib.formulaCell("SUM(K4:K10)", 소계), bold: true },
      { label: "5. 손해배상공제료", 합계금액: excelLib.formulaCell(`'${RAILWAY_INSURANCE_SHEET}'!B5`, 손해공제비기본값), 비고: "엔지니어링공제조합 견적 반영" },
      { label: "6. 절   사", 합계금액: 0, 비고: "미적용(정책 미정)" },
      { label: "합   계", 합계금액: excelLib.formulaCell("SUM(K12:K16)", 합계), bold: true },
      { label: "7. 부가가치세", 합계금액: excelLib.formulaCell("K18*10/100", 부가세), 비고: `합계×${rates.부가세율}%` },
      { label: "총 용 역 비", 합계금액: excelLib.formulaCell("K18+K20", 총용역비), bold: true },
    ],
  });

  const unitPriceItemDefs = criteriaResult.map((row, i) => ({
    품목명: row.세부항목 ? `[${row.phase}] ${row.업무구분} ${row.세부항목}` : `[${row.phase}] ${row.업무구분}`,
    기간: labor.rows[i].기간 || 1,
    등급별: railwayCalc.GRADES.filter((g) => row.grades[g] > 0).map((g) => ({
      등급: g,
      인원: excelLib.formulaCell(laborSheetCellRefSplit(railwayCalc.GRADES, g, i), row.grades[g]),
    })),
    조정됨: row.조정됨,
  }));
  excelLib.buildUnitPriceListSheet(wb.addWorksheet("4.일위대가"), {
    items: excelLib.buildUnitPriceItems(unitPriceItemDefs, wageByGrade, RAILWAY_SECTOR_COL),
  });

  const laborSheet = wb.addWorksheet("5.투입인원수 산정");
  excelLib.buildLaborEstimateSheet(laborSheet, { GRADES: railwayCalc.GRADES, rows: railwayLaborRows, splitFactors: true });
  excelLib.embedReferenceImages(wb, laborSheet, {
    buffers: readCriteriaImages("railway", "투입인원수_산정기준", input.variant),
    startCol: nextFreeCol(laborSheet), row: 0, width: 420, height: 594,
  });

  const factorSheet = wb.addWorksheet(RAILWAY_FACTOR_SHEET);
  const factorSheetResult = excelLib.buildFactorSheet(factorSheet, {
    사업조건,
    적용계수,
    과업별적용: {
      columns: [
        { key: "업무구분", type: "name", header: "업 무 구 분" },
        { key: "환산계수", type: "qty", header: "환산계수" },
        { key: "보정계수", type: "qty", header: "보정계수" },
        { key: "비고", type: "note", header: "비 고" },
        ...railwayCalc.GRADES.map((g) => ({ key: `기준_${g}`, type: "qty", header: `${g}\n(기준)` })),
        ...railwayCalc.GRADES.map((g) => ({ key: `최종_${g}`, type: "qty", header: `${g}\n(최종)` })),
      ],
      rows: factorRows,
    },
  });
  if (factorSheetResult.과업별시작행 !== 과업별시작행) {
    throw new Error(`"5.투입인원수 산정"이 참조한 행(${과업별시작행})과 실제 "${RAILWAY_FACTOR_SHEET}" 레이아웃이 어긋났다.`);
  }
  excelLib.embedReferenceImages(wb, factorSheet, {
    buffers: readCriteriaImages("railway", "환산계수_보정계수", input.variant),
    startCol: nextFreeCol(factorSheet), row: 0, width: 420, height: 594,
  });

  excelLib.buildListSheet(wb.addWorksheet("7.경비"), {
    title: "단   가   산   출   서",
    columns: [
      { key: "항목", type: "name", header: "항 목" },
      { key: "산출내역", type: "spec", header: "산 출 내 역", width: 32 },
      { key: "수량", type: "qty", header: "수 량" },
      { key: "단위", type: "unit", header: "단 위" },
      { key: "단가", type: "amount", header: "단 가" },
      { key: "금액", type: "amount", header: "금 액" },
    ],
    rows: buildDirectExpenseRows(직접경비, ["제출도서 인쇄비", "홍보비", "현장조사 경비"]),
    totalColumns: ["금액"],
  });

  const wageTable = await environmentCalc.fetchWageTableRows(admin.firestore());
  const wageSheet = wb.addWorksheet("8.노임단가");
  excelLib.buildListSheet(wageSheet, {
    title: "노   임   단   가",
    columns: [
      { key: "직종명", type: "name", header: "직 종 명", width: 14 },
      ...["기계설비", "전기", "정보통신", "건설", "환경", "원자력", "기타"].map((f) => ({ key: f, type: "amount", header: f, width: 12 })),
    ],
    rows: wageTable,
    totalColumns: [],
  });
  // 표(직종명+7개 분야, H열까지) 바로 옆 I열에 붙인다 — 인쇄 영역도 이 이미지까지 포함하도록
  // L열까지 넓혀뒀다(excelReportLibrary.js의 applyCleanPrintFrame, "8.노임단가" 전용 여유 4칸
  // 참고, 2027-01-02 사용자 보고).
  excelLib.embedReferenceImage(wb, wageSheet, { buffer: readWageNoticeImage(), col: 8, row: 0, width: 480, height: 679 });

  excelLib.buildEngineeringInsuranceSheet(wb.addWorksheet(RAILWAY_INSURANCE_SHEET), { 견적액: 손해공제비기본값 });

  wb.eachSheet((ws) => excelLib.applyCleanPrintFrame(ws));

  return Buffer.from(await wb.xlsx.writeBuffer());
}

// Ⅳ.예정공정표: 5개 variant 전부 Ⅲ 중구분이 "1.조사/2.계획/3.설계/4.성과품 작성" 4개로 동일(criteria와도
// 일치). 가중치는 "설계"가 실제 작업량 대부분을 차지한다고 보고 가장 크게(railwayTrack과 같은 기준).
// **2026-12-28(셸 통일): railway 5개 variant 전부 pipecleaning/directive.hwpx의 header.xml 셸
// (paraPr/charPr 41개씩·borderFill 1~5)로 통일됐다** — 본문은 기존 표준구조(표지/목차/Ⅰ~Ⅳ) 텍스트를
// 그대로 보존한 채 pipecleaning 셸 위에 재조립했다. 그 결과 road와 같은 Ⅳ 앵커 문단 모양을 쓰게
// 돼서, 예전의 변종(61/62) 고정값·앵커는 더 이상 쓰지 않는다.
// **2026-12-30(borderFill 2차 복구): 사용자가 한글로 5개 variant를 전부 수동편집하면서
// 위 통일 당시의 borderFill(빈칸=4/채움색=5)이 깨져, gold 정의를 새 id=5(빈칸)/6(채움)으로
// header.xml에 복원했다(road와 동일 패턴). 현재 유효한 매핑은 5(빈칸)/6(채움)이다.
const RAILWAY_SCHEDULE_CATEGORIES = ["1. 조사", "2. 계획", "3. 설계", "4. 성과품 작성"];
const RAILWAY_SCHEDULE_WEIGHTS = [10, 20, 50, 20];
// 템플릿(railway/templates/*.hwpx) secPr 기준 usable width = pagePr.width(59530) - margin.left/right(5400×2) = 48730.
const RAILWAY_USABLE_WIDTH = 48730;
async function buildRailwayDirective({ variant, 용역명, 발주기관명, 과업대상지, 노선연장표시, 과업기간표시, 과업기간일수, input, 추가요구사항, 문단수정 }) {
  const templatePath = path.join(__dirname, "serviceBlueprint", "railway", "templates", `${variant}.hwpx`);
  const zip = await JSZip.loadAsync(fs.readFileSync(templatePath));
  const sectionNames = Object.keys(zip.files).filter((n) => /^Contents\/section\d+\.xml$/i.test(n));

  const today = new Date().toISOString().slice(0, 10);
  const valueByToken = {
    "용역명": 용역명,
    "날짜": today,
    "발주기관명": 발주기관명,
    "과업대상지": 과업대상지,
    "노선연장": 노선연장표시,
    "철도유형": input.철도유형,
    "공사성격": input.공사성격,
    "과업기간": 과업기간표시,
  };

  let scheduleTableXml = "";
  if (Number.isFinite(과업기간일수) && 과업기간일수 > 0) {
    // borderFill 매핑(5=빈칸/6=채움) 경위는 위 RAILWAY_USABLE_WIDTH 윗부분 주석 참고.
    ({ xml: scheduleTableXml } = scheduleTableLib.buildScheduleTableXml({
      categories: RAILWAY_SCHEDULE_CATEGORIES,
      totalDays: 과업기간일수,
      weights: RAILWAY_SCHEDULE_WEIGHTS,
      usableWidth: RAILWAY_USABLE_WIDTH,
      emptyBorderFillIDRef: "5",
      filledBorderFillIDRef: "6",
      tblBorderFillIDRef: "5",
    }));
  }

  for (const name of sectionNames) {
    let xml = await zip.file(name).async("string");
    xml = applyParagraphEdits(xml, 문단수정);
    xml = applyGenericExtraClauses(xml, 추가요구사항);
    xml = insertAfterParagraphText(xml, "Ⅳ. 예정공정표", scheduleTableXml, { last: true });
    xml = xml.replace(/\{\{([^}]+)\}\}/g, (m, token) => {
      const value = valueByToken[token.trim()];
      return value != null ? escapeXml(value) : m;
    });
    zip.file(name, xml);
  }

  return zip.generateAsync({ type: "nodebuffer" });
}

exports.generateRailwayDocuments = onCall({ memory: "512MiB", timeoutSeconds: 60 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const data = request.data || {};
  const 용역명 = String(data.용역명 || "").trim();
  const 발주기관명 = String(data.발주기관명 || "").trim();
  const 과업대상지 = String(data.과업대상지 || "").trim();
  const 과업기간일수 = Number(data.과업기간일수);
  if (!용역명 || !발주기관명 || !과업대상지) {
    throw new HttpsError("invalid-argument", "용역명·발주기관명·과업대상지를 모두 입력해주세요.");
  }
  if (!Number.isFinite(과업기간일수) || 과업기간일수 <= 0) {
    throw new HttpsError("invalid-argument", "과업기간(일수)을 올바르게 입력해주세요.");
  }

  const input = assertRailwayInput(data);
  const { criteriaRows, wageByGrade, criteriaResult, labor, statement, ratiosByItem } = await runRailwayCalculation(input);
  await consumeGeneration(uid);

  const 노선연장표시 = railwayCalc.formatLength(input.노선연장);
  const 과업기간표시 = environmentCalc.formatPeriod(과업기간일수);

  const 추가요구사항 = sanitizeExtraClauses(data.추가요구사항);
  const 문단수정 = sanitizeParagraphEdits(data.문단수정);
  const [xlsxBuf, hwpxBuf] = await Promise.all([
    buildRailwayExcel({ 용역명, 발주기관명, 과업대상지, 노선연장표시, 과업기간표시, input, criteriaRows, wageByGrade, criteriaResult, labor, statement, ratiosByItem }),
    buildRailwayDirective({ 추가요구사항, 문단수정, variant: input.variant, 용역명, 발주기관명, 과업대상지, 노선연장표시, 과업기간표시, 과업기간일수, input }),
  ]);

  return {
    fileBaseName: 용역명,
    도급예정액: statement.도급예정액,
    statement,
    xlsxBase64: xlsxBuf.toString("base64"),
    hwpxBase64: hwpxBuf.toString("base64"),
  };
});

// 미리보기 — 노선연장표시가 입력값만으로 정해져서 Firestore 계산 없이도 된다.
exports.previewRailwayDirective = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const data = request.data || {};
  const 용역명 = String(data.용역명 || "").trim();
  const 발주기관명 = String(data.발주기관명 || "").trim();
  const 과업대상지 = String(data.과업대상지 || "").trim();
  const 과업기간일수 = Number(data.과업기간일수);
  if (!용역명 || !발주기관명 || !과업대상지) {
    throw new HttpsError("invalid-argument", "용역명·발주기관명·과업대상지를 모두 입력해주세요.");
  }
  if (!Number.isFinite(과업기간일수) || 과업기간일수 <= 0) {
    throw new HttpsError("invalid-argument", "과업기간(일수)을 올바르게 입력해주세요.");
  }

  const input = assertRailwayInput(data);
  const 노선연장표시 = railwayCalc.formatLength(input.노선연장);
  const 과업기간표시 = environmentCalc.formatPeriod(과업기간일수);

  const 추가요구사항 = sanitizeExtraClauses(data.추가요구사항);
  const 문단수정 = sanitizeParagraphEdits(data.문단수정);
  const hwpxBuf = await buildRailwayDirective({ 추가요구사항, 문단수정, variant: input.variant, 용역명, 발주기관명, 과업대상지, 노선연장표시, 과업기간표시, 과업기간일수, input });
  return { previewText: await extractReadableText(hwpxBuf) };
});

// ── 철도궤도(기본설계/실시설계/기본및실시설계) — 「건설엔지니어링 대가 등에 관한 기준」[별표1]
// 제3장 철도궤도분야 설계 3-1~3-3을 코드로 옮긴 것(2026-12-16, 산출근거 라이브러리 18~20번 폴더
// 이미지 직접 대조 후 serviceBlueprint/railwayTrack/calc.js에 구현). 철도(노반)과 달리 교량·터널
// 차감표가 아예 없어 reduction 관련 로직을 통째로 뺐다. 대신 "정거장개소"(⑥)·"시종착개소"(⑦)가
// 도로·노반류의 "유사구조물 할인"과는 다른 가중합산+할인식이고, 실시설계·기본및실시설계에만
// "TPS유무"(기초열차운행 행 전용)·"궤도형식"(BIM 개방형 포맷 행 전용, 자갈궤도연장·콘크리트궤도연장
// 입력에서 자동 판정) 보정계수가 추가로 붙는다.
const RAILWAYTRACK_STAGE_LABELS = {
  basic: "기본설계",
  detail: "실시설계",
  basic_detail: "기본및실시설계",
};
function railwayTrackVariant(단계) {
  return Object.keys(RAILWAYTRACK_STAGE_LABELS).find((k) => RAILWAYTRACK_STAGE_LABELS[k] === 단계);
}
// hwpx 템플릿 토큰("궤도구조형식")에 넣을 표시용 라벨 — calc.js의 deriveTrackType 판정값(자갈/콘크리트/혼합)과
// 1:1 대응시킨 것일 뿐 별도 판정 로직이 아니다(buildRailwayTrackDirective에서 재사용).
const TRACK_TYPE_LABELS = { 자갈: "자갈궤도", 콘크리트: "콘크리트궤도", 혼합: "자갈·콘크리트 혼합궤도" };
function railwayTrackTypeLabel(input) {
  const gravel = Number(input.자갈궤도연장) > 0;
  const concrete = Number(input.콘크리트궤도연장) > 0;
  if (gravel && concrete) return TRACK_TYPE_LABELS.혼합;
  if (concrete) return TRACK_TYPE_LABELS.콘크리트;
  return TRACK_TYPE_LABELS.자갈;
}

function assertRailwayTrackInput(data) {
  const d = data || {};
  const variant = railwayTrackVariant(d.단계);
  if (!variant) {
    throw new HttpsError("invalid-argument", `단계를 올바르게 선택해주세요. (${Object.values(RAILWAYTRACK_STAGE_LABELS).join("/")})`);
  }
  const num = (v) => Math.max(0, Number(v) || 0);

  const 노선연장 = Number(d.노선연장);
  if (!Number.isFinite(노선연장) || 노선연장 <= 0) {
    throw new HttpsError("invalid-argument", "노선연장(km)을 올바르게 입력해주세요.");
  }

  const corr = railwayTrackCalc.CORR_VALUES[variant];
  if (!(d.철도유형 in corr.철도유형)) {
    throw new HttpsError("invalid-argument", `철도유형을 올바르게 선택해주세요. (${Object.keys(corr.철도유형).join("/")})`);
  }
  if (!(d.공사성격 in corr.공사성격)) {
    throw new HttpsError("invalid-argument", `공사성격을 올바르게 선택해주세요. (${Object.keys(corr.공사성격).join("/")})`);
  }
  if (!(d.지역특성 in corr.지역특성)) {
    throw new HttpsError("invalid-argument", `지역특성을 올바르게 선택해주세요. (${Object.keys(corr.지역특성).join("/")})`);
  }

  const input = {
    variant,
    단계: d.단계,
    노선연장,
    철도유형: d.철도유형,
    공사성격: d.공사성격,
    지역특성: d.지역특성,
    BIM적용: !!d.BIM적용,
    자갈궤도연장: num(d.자갈궤도연장),
    콘크리트궤도연장: num(d.콘크리트궤도연장),
    궤도철거연장: num(d.궤도철거연장),
    정거장개소: {
      passenger: num(d.여객용정거장개소),
      freight: num(d.화물용정거장개소),
      urban: num(d.도시철도정거장개소),
    },
    시종착개소: {
      general: num(d.일반철도시종착개소),
      urban: num(d.도시철도시종착개소),
    },
    rates: d.rates ? d.rates : {},
    조정항목: sanitizeAdjustments(d.조정항목),
  };
  if (railwayTrackCalc.VARIANTS_WITH_TPS.includes(variant)) {
    input.TPS유무 = !!d.TPS적용; // "기초열차운행(TPS)" 행에만 적용되는 보정계수(유=1/무=0)
  }
  return input;
}

async function runRailwayTrackCalculation(input) {
  const db = admin.firestore();
  const [criteriaRows, wageByGrade] = await Promise.all([
    railwayTrackCalc.fetchCriteriaRows(db, input.variant),
    railwayTrackCalc.fetchWageByGrade(db),
  ]);
  let criteriaResult = railwayTrackCalc.computeCriteriaResult(input.variant, criteriaRows, input);
  let adjustmentNotes = [];
  let ratiosByItem = {};
  if (input.조정항목 && input.조정항목.length) {
    const baseLabor = railwayTrackCalc.computeLaborCost(criteriaResult, wageByGrade);
    const applied = applyItemAdjustments(criteriaResult, baseLabor.rows, input.조정항목);
    criteriaResult = applied.criteriaResult;
    adjustmentNotes = applied.notes;
    ratiosByItem = applied.ratiosByItem;
  }
  const labor = railwayTrackCalc.computeLaborCost(criteriaResult, wageByGrade);
  const statement = environmentCalc.computeStatement(labor.직접인건비, input.rates);
  return { criteriaRows, wageByGrade, criteriaResult, labor, statement, adjustmentNotes, ratiosByItem };
}

exports.calculateRailwayTrackFee = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const input = assertRailwayTrackInput(request.data);
  const { criteriaRows, labor, statement, adjustmentNotes } = await runRailwayTrackCalculation(input);

  const technicalRows = labor.rows
    .map((r, i) => ({
      phase: r.phase, 업무구분: r.업무구분, 세부항목: r.세부항목, 단위: r.단위, grades: r.grades, 기간: r.기간, 계: r.계,
      정의: criteriaRows[i] && criteriaRows[i].정의,
      조정됨: !!r.조정됨, 조정사유: r.조정사유,
    }))
    .filter((r) => r.계 > 0 || r.조정됨);

  return { technicalRows, 직접인건비: labor.직접인건비, statement, adjustmentNotes };
});

const RAILWAYTRACK_SECTOR_COL = 5;
const RAILWAYTRACK_FACTOR_SHEET = "6.보정계수·환산계수 산출";
const RAILWAYTRACK_INSURANCE_SHEET = "9.엔지니어링공제비";

async function buildRailwayTrackExcel({
  용역명, 발주기관명, 과업대상지, 노선연장표시, 과업기간표시,
  input, criteriaRows, wageByGrade, criteriaResult, labor, statement,
  ratiosByItem = {},
}) {
  const ExcelJS = require("exceljs");

  const factorRows = criteriaRows.map((row, i) => {
    const label = row.세부항목 ? `${row.업무구분} - ${row.세부항목}` : row.업무구분;
    const entry = {
      업무구분: `[${row.phase}] ${label}`,
      환산계수: criteriaResult[i].환산계수,
      보정계수: criteriaResult[i].보정계수,
      비고: criteriaResult[i].비고 || `환산계수 ${row.환산계수 || "없음"}`,
    };
    railwayTrackCalc.GRADES.forEach((g) => {
      entry[`기준_${g}`] = row.grades[g] || "";
      entry[`최종_${g}`] = criteriaResult[i].grades[g] || "";
    });
    return entry;
  });

  const 사업조건 = [
    { 항목: "단계", 값: RAILWAYTRACK_STAGE_LABELS[input.variant] },
    { 항목: "노선연장", 값: 노선연장표시 },
    { 항목: "철도유형", 값: input.철도유형 },
    { 항목: "공사성격", 값: input.공사성격 },
    { 항목: "지역특성", 값: input.지역특성 },
    { 항목: "BIM설계", 값: input.BIM적용 ? "적용" : "미적용" },
    { 항목: "자갈궤도연장", 값: railwayTrackCalc.formatLength(input.자갈궤도연장) },
    { 항목: "콘크리트궤도연장", 값: railwayTrackCalc.formatLength(input.콘크리트궤도연장) },
    { 항목: "궤도철거연장", 값: railwayTrackCalc.formatLength(input.궤도철거연장) },
    { 항목: "정거장개소(여객/화물/도시철도)", 값: `${input.정거장개소.passenger}/${input.정거장개소.freight}/${input.정거장개소.urban}` },
    { 항목: "시종착개소(일반철도/도시철도)", 값: `${input.시종착개소.general}/${input.시종착개소.urban}` },
  ];
  if (railwayTrackCalc.VARIANTS_WITH_TPS.includes(input.variant)) {
    사업조건.push({ 항목: "열차운영계획(TPS)", 값: input.TPS유무 ? "유" : "무" });
  }

  const corr = railwayTrackCalc.computeCorrectionFactors(input.variant, input);
  const 적용계수 = Object.keys(corr).map((key) => ({ 항목: `보정계수(${key})`, 값: corr[key] }));
  const 과업별시작행 = excelLib.factorSheetTaskStartRow(사업조건.length, 적용계수.length);

  const laborItems = criteriaRows.map((row, i) => ({
    업무구분: row.세부항목 ? `[${row.phase}] ${row.업무구분} - ${row.세부항목}` : `[${row.phase}] ${row.업무구분}`,
    단위: row.단위,
    기간: labor.rows[i].기간 || 1,
    counts: row.grades,
    환산계수: excelLib.formulaCell(`'${RAILWAYTRACK_FACTOR_SHEET}'!B${과업별시작행 + i}`, factorRows[i].환산계수),
    보정계수: adjustedFactorCell(`'${RAILWAYTRACK_FACTOR_SHEET}'!C${과업별시작행 + i}`, factorRows[i].보정계수, ratiosByItem[row.업무구분]),
    조정됨: ratiosByItem[row.업무구분] != null,
  }));
  const { rows: railwayTrackLaborRows, 직접인건비 } = excelLib.buildLaborRows(laborItems, railwayTrackCalc.GRADES, wageByGrade, RAILWAYTRACK_SECTOR_COL, 3, {}, { splitFactors: true });
  const railwayTrackMoneyCol = excelLib.gradeColLetter(railwayTrackCalc.GRADES.length + 4);
  const laborRange = `${railwayTrackMoneyCol}3:${railwayTrackMoneyCol}${2 + laborItems.length}`;

  const { rates } = statement;
  const byType = Object.fromEntries(statement.rows.map((r) => [r.공종, r.금액]));
  const 직접경비 = rates.직접경비;
  const 제경비 = byType["제경비"];
  const 기술료 = byType["기술료"];
  const 소계 = 직접인건비 + 직접경비 + 제경비 + 기술료;
  const 손해공제비기본값 = byType["손해공제비"];
  const 합계 = 소계 + 손해공제비기본값;
  const 부가세 = byType["부가가치세"];
  const 총용역비 = statement.도급예정액;

  const today = new Date();
  const 연도 = `${today.getFullYear()}년`;
  const 작성연월 = `${today.getFullYear()}년 ${today.getMonth() + 1}월`;

  const wb = new ExcelJS.Workbook();

  excelLib.buildCoverPageSheet(wb.addWorksheet("1.설계표지"), { 연도, 용역명, 발주기관명 });

  excelLib.buildSummarySheet(wb.addWorksheet("2.갑지"), {
    용역명,
    작성연월,
    사업위치: 과업대상지,
    사업개요: [`단계 : ${RAILWAYTRACK_STAGE_LABELS[input.variant]}`, `노선연장 : ${노선연장표시}`, `철도유형 : ${input.철도유형}`, `궤도구조형식 : ${railwayTrackTypeLabel(input)}`],
    사업기간: 과업기간표시,
    총용역비: excelLib.formulaCell("'3.총괄'!K22", 총용역비),
    순용역비: excelLib.formulaCell("'3.총괄'!K18", 합계),
    부가가치세: excelLib.formulaCell("'3.총괄'!K20", 부가세),
    발주기관명,
  });

  excelLib.buildOverallSheet(wb.addWorksheet("3.총괄"), {
    용역명,
    rows: [
      { label: "1. 직접인건비", 노무비: excelLib.formulaCell(`SUM('5.투입인원수 산정'!${laborRange})`, 직접인건비), 합계금액: excelLib.formulaCell("F4", 직접인건비) },
      { label: "2. 직접경비", 경비금액: excelLib.formulaCell("'7.경비'!F6", 직접경비), 합계금액: excelLib.formulaCell("J6", 직접경비) },
      { label: "3. 제경비", 합계금액: excelLib.formulaCell("K4*110/100", 제경비), 비고: `직접인건비×${rates.제경비율}%` },
      { label: "4. 기술료", 합계금액: excelLib.formulaCell("(K4+K8)*20/100", 기술료), 비고: `(직접인건비+제경비)×${rates.기술료율}%` },
      { label: "소   계", 합계금액: excelLib.formulaCell("SUM(K4:K10)", 소계), bold: true },
      { label: "5. 손해배상공제료", 합계금액: excelLib.formulaCell(`'${RAILWAYTRACK_INSURANCE_SHEET}'!B5`, 손해공제비기본값), 비고: "엔지니어링공제조합 견적 반영" },
      { label: "6. 절   사", 합계금액: 0, 비고: "미적용(정책 미정)" },
      { label: "합   계", 합계금액: excelLib.formulaCell("SUM(K12:K16)", 합계), bold: true },
      { label: "7. 부가가치세", 합계금액: excelLib.formulaCell("K18*10/100", 부가세), 비고: `합계×${rates.부가세율}%` },
      { label: "총 용 역 비", 합계금액: excelLib.formulaCell("K18+K20", 총용역비), bold: true },
    ],
  });

  const unitPriceItemDefs = criteriaResult.map((row, i) => ({
    품목명: row.세부항목 ? `[${row.phase}] ${row.업무구분} ${row.세부항목}` : `[${row.phase}] ${row.업무구분}`,
    기간: labor.rows[i].기간 || 1,
    등급별: railwayTrackCalc.GRADES.filter((g) => row.grades[g] > 0).map((g) => ({
      등급: g,
      인원: excelLib.formulaCell(laborSheetCellRefSplit(railwayTrackCalc.GRADES, g, i), row.grades[g]),
    })),
    조정됨: row.조정됨,
  }));
  excelLib.buildUnitPriceListSheet(wb.addWorksheet("4.일위대가"), {
    items: excelLib.buildUnitPriceItems(unitPriceItemDefs, wageByGrade, RAILWAYTRACK_SECTOR_COL),
  });

  const laborSheet = wb.addWorksheet("5.투입인원수 산정");
  excelLib.buildLaborEstimateSheet(laborSheet, { GRADES: railwayTrackCalc.GRADES, rows: railwayTrackLaborRows, splitFactors: true });
  excelLib.embedReferenceImages(wb, laborSheet, {
    buffers: readCriteriaImages("railwayTrack", "투입인원수_산정기준", input.variant),
    startCol: nextFreeCol(laborSheet), row: 0, width: 420, height: 594,
  });

  const factorSheet = wb.addWorksheet(RAILWAYTRACK_FACTOR_SHEET);
  const factorSheetResult = excelLib.buildFactorSheet(factorSheet, {
    사업조건,
    적용계수,
    과업별적용: {
      columns: [
        { key: "업무구분", type: "name", header: "업 무 구 분" },
        { key: "환산계수", type: "qty", header: "환산계수" },
        { key: "보정계수", type: "qty", header: "보정계수" },
        { key: "비고", type: "note", header: "비 고" },
        ...railwayTrackCalc.GRADES.map((g) => ({ key: `기준_${g}`, type: "qty", header: `${g}\n(기준)` })),
        ...railwayTrackCalc.GRADES.map((g) => ({ key: `최종_${g}`, type: "qty", header: `${g}\n(최종)` })),
      ],
      rows: factorRows,
    },
  });
  if (factorSheetResult.과업별시작행 !== 과업별시작행) {
    throw new Error(`"5.투입인원수 산정"이 참조한 행(${과업별시작행})과 실제 "${RAILWAYTRACK_FACTOR_SHEET}" 레이아웃이 어긋났다.`);
  }
  excelLib.embedReferenceImages(wb, factorSheet, {
    buffers: readCriteriaImages("railwayTrack", "환산계수_보정계수", input.variant),
    startCol: nextFreeCol(factorSheet), row: 0, width: 420, height: 594,
  });

  excelLib.buildListSheet(wb.addWorksheet("7.경비"), {
    title: "단   가   산   출   서",
    columns: [
      { key: "항목", type: "name", header: "항 목" },
      { key: "산출내역", type: "spec", header: "산 출 내 역", width: 32 },
      { key: "수량", type: "qty", header: "수 량" },
      { key: "단위", type: "unit", header: "단 위" },
      { key: "단가", type: "amount", header: "단 가" },
      { key: "금액", type: "amount", header: "금 액" },
    ],
    rows: buildDirectExpenseRows(직접경비, ["제출도서 인쇄비", "홍보비", "현장조사 경비"]),
    totalColumns: ["금액"],
  });

  const wageTable = await environmentCalc.fetchWageTableRows(admin.firestore());
  const wageSheet = wb.addWorksheet("8.노임단가");
  excelLib.buildListSheet(wageSheet, {
    title: "노   임   단   가",
    columns: [
      { key: "직종명", type: "name", header: "직 종 명", width: 14 },
      ...["기계설비", "전기", "정보통신", "건설", "환경", "원자력", "기타"].map((f) => ({ key: f, type: "amount", header: f, width: 12 })),
    ],
    rows: wageTable,
    totalColumns: [],
  });
  // 표(직종명+7개 분야, H열까지) 바로 옆 I열에 붙인다 — 인쇄 영역도 이 이미지까지 포함하도록
  // L열까지 넓혀뒀다(excelReportLibrary.js의 applyCleanPrintFrame, "8.노임단가" 전용 여유 4칸
  // 참고, 2027-01-02 사용자 보고).
  excelLib.embedReferenceImage(wb, wageSheet, { buffer: readWageNoticeImage(), col: 8, row: 0, width: 480, height: 679 });

  excelLib.buildEngineeringInsuranceSheet(wb.addWorksheet(RAILWAYTRACK_INSURANCE_SHEET), { 견적액: 손해공제비기본값 });

  wb.eachSheet((ws) => excelLib.applyCleanPrintFrame(ws));

  return Buffer.from(await wb.xlsx.writeBuffer());
}

// **2026-12-28(셸 통일): railwayTrack 3개 variant 전부 pipecleaning/directive.hwpx의 header.xml 셸
// (paraPr/charPr 41개씩·borderFill 1~5)로 통일됐다** — railway와 같은 작업, 본문 텍스트는 보존.
// **2026-12-30(borderFill 2차 복구): 사용자가 한글로 3개 variant를 전부 수동편집하면서
// 위 통일 당시의 borderFill(빈칸=4/채움색=5)이 깨져, gold 정의를 새 id=5(빈칸)/6(채움)으로
// header.xml에 복원했다(road·railway와 동일 패턴). 현재 유효한 매핑은 5(빈칸)/6(채움)이다.
const RAILWAY_TRACK_SCHEDULE_CATEGORIES = ["1. 조사", "2. 계획", "3. 설계", "4. 성과품 작성"];
const RAILWAY_TRACK_SCHEDULE_WEIGHTS = [10, 20, 50, 20];
// 템플릿(basic/basic_detail/detail.hwpx 공통) secPr 기준 usable width = pagePr.width(59530) - margin.left/right(5400×2) = 48730.
const RAILWAY_TRACK_USABLE_WIDTH = 48730;
async function buildRailwayTrackDirective({ variant, 용역명, 발주기관명, 과업대상지, 노선연장표시, 과업기간표시, 과업기간일수, input, 추가요구사항, 문단수정 }) {
  const templatePath = path.join(__dirname, "serviceBlueprint", "railwayTrack", "templates", `${variant}.hwpx`);
  const zip = await JSZip.loadAsync(fs.readFileSync(templatePath));
  const sectionNames = Object.keys(zip.files).filter((n) => /^Contents\/section\d+\.xml$/i.test(n));

  const today = new Date().toISOString().slice(0, 10);
  const valueByToken = {
    "용역명": 용역명,
    "날짜": today,
    "발주기관명": 발주기관명,
    "과업대상지": 과업대상지,
    "노선연장": 노선연장표시,
    "궤도구조형식": railwayTrackTypeLabel(input),
    "공사성격": input.공사성격,
    "과업기간": 과업기간표시,
  };

  let scheduleTableXml = "";
  if (Number.isFinite(과업기간일수) && 과업기간일수 > 0) {
    // borderFill 매핑(5=빈칸/6=채움) 경위는 위 RAILWAY_TRACK_USABLE_WIDTH 윗부분 주석 참고.
    ({ xml: scheduleTableXml } = scheduleTableLib.buildScheduleTableXml({
      categories: RAILWAY_TRACK_SCHEDULE_CATEGORIES,
      totalDays: 과업기간일수,
      weights: RAILWAY_TRACK_SCHEDULE_WEIGHTS,
      usableWidth: RAILWAY_TRACK_USABLE_WIDTH,
      emptyBorderFillIDRef: "5",
      filledBorderFillIDRef: "6",
      tblBorderFillIDRef: "5",
    }));
  }

  for (const name of sectionNames) {
    let xml = await zip.file(name).async("string");
    xml = insertAfterParagraphText(xml, "Ⅳ. 예정공정표", scheduleTableXml, { last: true });
    xml = applyParagraphEdits(xml, 문단수정);
    xml = applyGenericExtraClauses(xml, 추가요구사항);
    xml = xml.replace(/\{\{([^}]+)\}\}/g, (m, token) => {
      const value = valueByToken[token.trim()];
      return value != null ? escapeXml(value) : m;
    });
    zip.file(name, xml);
  }

  return zip.generateAsync({ type: "nodebuffer" });
}

exports.generateRailwayTrackDocuments = onCall({ memory: "512MiB", timeoutSeconds: 60 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const data = request.data || {};
  const 용역명 = String(data.용역명 || "").trim();
  const 발주기관명 = String(data.발주기관명 || "").trim();
  const 과업대상지 = String(data.과업대상지 || "").trim();
  const 과업기간일수 = Number(data.과업기간일수);
  if (!용역명 || !발주기관명 || !과업대상지) {
    throw new HttpsError("invalid-argument", "용역명·발주기관명·과업대상지를 모두 입력해주세요.");
  }
  if (!Number.isFinite(과업기간일수) || 과업기간일수 <= 0) {
    throw new HttpsError("invalid-argument", "과업기간(일수)을 올바르게 입력해주세요.");
  }

  const input = assertRailwayTrackInput(data);
  const { criteriaRows, wageByGrade, criteriaResult, labor, statement, ratiosByItem } = await runRailwayTrackCalculation(input);
  await consumeGeneration(uid);

  const 노선연장표시 = railwayTrackCalc.formatLength(input.노선연장);
  const 과업기간표시 = environmentCalc.formatPeriod(과업기간일수);

  const 추가요구사항 = sanitizeExtraClauses(data.추가요구사항);
  const 문단수정 = sanitizeParagraphEdits(data.문단수정);
  const [xlsxBuf, hwpxBuf] = await Promise.all([
    buildRailwayTrackExcel({ 용역명, 발주기관명, 과업대상지, 노선연장표시, 과업기간표시, input, criteriaRows, wageByGrade, criteriaResult, labor, statement, ratiosByItem }),
    buildRailwayTrackDirective({ 추가요구사항, 문단수정, variant: input.variant, 용역명, 발주기관명, 과업대상지, 노선연장표시, 과업기간표시, 과업기간일수, input }),
  ]);

  return {
    fileBaseName: 용역명,
    도급예정액: statement.도급예정액,
    statement,
    xlsxBase64: xlsxBuf.toString("base64"),
    hwpxBase64: hwpxBuf.toString("base64"),
  };
});

exports.previewRailwayTrackDirective = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const data = request.data || {};
  const 용역명 = String(data.용역명 || "").trim();
  const 발주기관명 = String(data.발주기관명 || "").trim();
  const 과업대상지 = String(data.과업대상지 || "").trim();
  const 과업기간일수 = Number(data.과업기간일수);
  if (!용역명 || !발주기관명 || !과업대상지) {
    throw new HttpsError("invalid-argument", "용역명·발주기관명·과업대상지를 모두 입력해주세요.");
  }
  if (!Number.isFinite(과업기간일수) || 과업기간일수 <= 0) {
    throw new HttpsError("invalid-argument", "과업기간(일수)을 올바르게 입력해주세요.");
  }

  const input = assertRailwayTrackInput(data);
  const 노선연장표시 = railwayTrackCalc.formatLength(input.노선연장);
  const 과업기간표시 = environmentCalc.formatPeriod(과업기간일수);

  const 추가요구사항 = sanitizeExtraClauses(data.추가요구사항);
  const 문단수정 = sanitizeParagraphEdits(data.문단수정);
  const hwpxBuf = await buildRailwayTrackDirective({ 추가요구사항, 문단수정, variant: input.variant, 용역명, 발주기관명, 과업대상지, 노선연장표시, 과업기간표시, 과업기간일수, input });
  return { previewText: await extractReadableText(hwpxBuf) };
});

// ── 항만(타당성조사/기본계획/기본설계/실시설계/기본및실시설계) — 「건설엔지니어링 대가 등에
// 관한 기준」[별표1] 제4장 항만분야 설계 4-1~4-5를 코드로 옮긴 것(2026-12-16, 산출근거 라이브러리
// 21~25번 폴더 이미지 직접 대조 후 serviceBlueprint/port/calc.js에 구현). road/railway류와 근본
// 적으로 다른 적용수량 축(노선연장 대신 "과업대상면적")을 쓰고, 교량·터널 차감표 같은 reduction
// 개념이 없다. 보정계수 축(항만유형/지역/기본계획성격/공사성격/수심)도 variant마다 달라서
// portCalc.CORR_AXES_BY_VARIANT로 variant별 선택지를 그때그때 검증한다.
const PORT_STAGE_LABELS = {
  feasibility: "타당성조사",
  basic_plan: "기본계획",
  basic: "기본설계",
  detail: "실시설계",
  basic_detail: "기본및실시설계",
};
function portVariant(단계) {
  return Object.keys(PORT_STAGE_LABELS).find((k) => PORT_STAGE_LABELS[k] === 단계);
}

function assertPortInput(data) {
  const d = data || {};
  const variant = portVariant(d.단계);
  if (!variant) {
    throw new HttpsError("invalid-argument", `단계를 올바르게 선택해주세요. (${Object.values(PORT_STAGE_LABELS).join("/")})`);
  }
  const num = (v) => Math.max(0, Number(v) || 0);

  const 과업대상면적 = Number(d.과업대상면적);
  if (!Number.isFinite(과업대상면적) || 과업대상면적 <= 0) {
    throw new HttpsError("invalid-argument", "과업대상면적(㎡)을 올바르게 입력해주세요.");
  }

  const axes = portCalc.CORR_AXES_BY_VARIANT[variant];
  for (const key of Object.keys(axes)) {
    if (!(d[key] in axes[key])) {
      throw new HttpsError("invalid-argument", `${key}을(를) 올바르게 선택해주세요. (${Object.keys(axes[key]).join("/")})`);
    }
  }

  const input = {
    variant, 단계: d.단계, 과업대상면적,
    rates: d.rates ? d.rates : {},
    조정항목: sanitizeAdjustments(d.조정항목),
  };
  for (const key of Object.keys(axes)) input[key] = d[key];

  input.접안시설연장 = num(d.접안시설연장);
  if (variant === "feasibility") {
    // 타당성조사는 방파제·호안을 따로 설계하지 않아 "시설연장"을 사용자에게 직접 묻는다.
    input.시설연장 = num(d.시설연장);
  } else {
    input.연약지반면적 = num(d.연약지반면적);
    input.항만수역시설면적 = num(d.항만수역시설면적);
    input.항로준설수역시설면적 = num(d.항로준설수역시설면적);
    input.배후부지면적 = num(d.배후부지면적);
    input.방파제연장 = num(d.방파제연장);
    input.호안연장 = num(d.호안연장);
    // 시설연장=(방파제+접안시설+호안)연장 — 질문으로 따로 받지 않고 자동 합산(이미지 "나." 표 정의 그대로).
    input.시설연장 = input.방파제연장 + input.접안시설연장 + input.호안연장;
  }
  // "각종성과검토"(해역이용협의/교통영향평가/해상교통안전성평가) + "해양공간적정성평가"는
  // basic variant는 해양공간적정성평가 하나만, detail·basic_detail은 4개 전부 조건부 행으로
  // 존재한다 — 해당 없는 variant에서도 플래그 자체는 그냥 무해하게 무시된다.
  input.해역이용협의적용 = !!d.해역이용협의적용;
  input.교통영향평가적용 = !!d.교통영향평가적용;
  input.해상교통안전성평가적용 = !!d.해상교통안전성평가적용;
  input.해양공간적정성평가적용 = !!d.해양공간적정성평가적용;

  return input;
}

async function runPortCalculation(input) {
  const db = admin.firestore();
  const [criteriaRows, wageByGrade] = await Promise.all([
    portCalc.fetchCriteriaRows(db, input.variant),
    portCalc.fetchWageByGrade(db),
  ]);
  let criteriaResult = portCalc.computeCriteriaResult(input.variant, criteriaRows, input);
  let adjustmentNotes = [];
  let ratiosByItem = {};
  if (input.조정항목 && input.조정항목.length) {
    const baseLabor = portCalc.computeLaborCost(criteriaResult, wageByGrade);
    const applied = applyItemAdjustments(criteriaResult, baseLabor.rows, input.조정항목);
    criteriaResult = applied.criteriaResult;
    adjustmentNotes = applied.notes;
    ratiosByItem = applied.ratiosByItem;
  }
  const labor = portCalc.computeLaborCost(criteriaResult, wageByGrade);
  const statement = environmentCalc.computeStatement(labor.직접인건비, input.rates);
  // criteriaRows는 criteriaResult와 길이가 다를 수 있다(조건부 행이 빠질 수 있음) — 정의 표시용으로
  // 업무구분+세부항목 키로 다시 매칭한다.
  const criteriaByKey = {};
  criteriaRows.forEach((row) => { criteriaByKey[`${row.업무구분}|${row.세부항목 || ""}`] = row; });
  return { criteriaRows, criteriaByKey, wageByGrade, criteriaResult, labor, statement, adjustmentNotes, ratiosByItem };
}

exports.calculatePortFee = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const input = assertPortInput(request.data);
  const { criteriaByKey, labor, statement, adjustmentNotes } = await runPortCalculation(input);

  const technicalRows = labor.rows
    .map((r) => {
      const src = criteriaByKey[`${r.업무구분}|${r.세부항목 || ""}`];
      return {
        phase: r.phase, 업무구분: r.업무구분, 세부항목: r.세부항목, 단위: r.단위, grades: r.grades, 기간: r.기간, 계: r.계,
        정의: src && src.정의,
        조정됨: !!r.조정됨, 조정사유: r.조정사유,
      };
    })
    .filter((r) => r.계 > 0 || r.조정됨);

  return { technicalRows, 직접인건비: labor.직접인건비, statement, adjustmentNotes };
});

const PORT_SECTOR_COL = 5;
const PORT_FACTOR_SHEET = "6.보정계수·환산계수 산출";
const PORT_INSURANCE_SHEET = "9.엔지니어링공제비";

async function buildPortExcel({
  용역명, 발주기관명, 과업대상지, 과업기간표시,
  input, criteriaRows, wageByGrade, criteriaResult, labor, statement,
  ratiosByItem = {},
}) {
  const ExcelJS = require("exceljs");

  const factorRows = criteriaRows.map((row, i) => {
    const label = row.세부항목 ? `${row.업무구분} - ${row.세부항목}` : row.업무구분;
    const entry = {
      업무구분: `[${row.phase}] ${label}`,
      환산계수: criteriaResult[i] ? criteriaResult[i].환산계수 : 1,
      보정계수: criteriaResult[i] ? criteriaResult[i].보정계수 : 1,
      비고: criteriaResult[i] ? criteriaResult[i].비고 : "해당 업무를 수행하지 않아 미적용",
    };
    portCalc.GRADES.forEach((g) => {
      entry[`기준_${g}`] = row.grades[g] || "";
      entry[`최종_${g}`] = criteriaResult[i] ? (criteriaResult[i].grades[g] || "") : "";
    });
    return entry;
  });

  const 사업조건 = [
    { 항목: "단계", 값: PORT_STAGE_LABELS[input.variant] },
    { 항목: "과업대상면적", 값: portCalc.formatArea(input.과업대상면적) },
    { 항목: "항만유형", 값: input.항만유형 },
    { 항목: "지역", 값: input.지역 },
    { 항목: "접안시설연장", 값: portCalc.formatLengthM(input.접안시설연장) },
  ];
  if (input.기본계획성격) 사업조건.push({ 항목: "기본계획성격", 값: input.기본계획성격 });
  if (input.공사성격) 사업조건.push({ 항목: "공사성격", 값: input.공사성격 });
  if (input.수심) 사업조건.push({ 항목: "수심", 값: input.수심 });
  if (input.variant !== "feasibility") {
    사업조건.push(
      { 항목: "방파제연장", 값: portCalc.formatLengthM(input.방파제연장 || 0) },
      { 항목: "호안연장", 값: portCalc.formatLengthM(input.호안연장 || 0) },
      { 항목: "연약지반면적", 값: portCalc.formatArea(input.연약지반면적 || 0) },
      { 항목: "배후부지면적", 값: portCalc.formatArea(input.배후부지면적 || 0) },
    );
  }

  const corr = portCalc.computeCorrectionFactors(input.variant, input);
  const 적용계수 = Object.keys(corr).map((key) => ({ 항목: `보정계수(${key})`, 값: corr[key] }));
  const 과업별시작행 = excelLib.factorSheetTaskStartRow(사업조건.length, 적용계수.length);

  // criteriaResult는 조건부 행이 빠져 길이가 criteriaRows보다 짧을 수 있다 — criteriaRows 기준으로
  // 순회하되, 해당 행이 criteriaResult에 없으면(=조건부 미적용) 0으로 채운다.
  const resultByKey = {};
  criteriaResult.forEach((r) => { resultByKey[`${r.업무구분}|${r.세부항목 || ""}`] = r; });
  const laborByKey = {};
  labor.rows.forEach((r) => { laborByKey[`${r.업무구분}|${r.세부항목 || ""}`] = r; });

  const laborItems = criteriaRows.map((row, i) => {
    const key = `${row.업무구분}|${row.세부항목 || ""}`;
    const r = resultByKey[key];
    const l = laborByKey[key];
    return {
      업무구분: row.세부항목 ? `[${row.phase}] ${row.업무구분} - ${row.세부항목}` : `[${row.phase}] ${row.업무구분}`,
      단위: row.단위,
      기간: (l && l.기간) || 1,
      counts: row.grades,
      환산계수: excelLib.formulaCell(`'${PORT_FACTOR_SHEET}'!B${과업별시작행 + i}`, r ? r.환산계수 : 1),
      보정계수: adjustedFactorCell(`'${PORT_FACTOR_SHEET}'!C${과업별시작행 + i}`, r ? r.보정계수 : 0, ratiosByItem[row.업무구분]),
      조정됨: ratiosByItem[row.업무구분] != null,
    };
  });
  const { rows: portLaborRows, 직접인건비 } = excelLib.buildLaborRows(laborItems, portCalc.GRADES, wageByGrade, PORT_SECTOR_COL, 3, {}, { splitFactors: true });
  const portMoneyCol = excelLib.gradeColLetter(portCalc.GRADES.length + 4);
  const laborRange = `${portMoneyCol}3:${portMoneyCol}${2 + laborItems.length}`;

  const { rates } = statement;
  const byType = Object.fromEntries(statement.rows.map((r) => [r.공종, r.금액]));
  const 직접경비 = rates.직접경비;
  const 제경비 = byType["제경비"];
  const 기술료 = byType["기술료"];
  const 소계 = 직접인건비 + 직접경비 + 제경비 + 기술료;
  const 손해공제비기본값 = byType["손해공제비"];
  const 합계 = 소계 + 손해공제비기본값;
  const 부가세 = byType["부가가치세"];
  const 총용역비 = statement.도급예정액;

  const today = new Date();
  const 연도 = `${today.getFullYear()}년`;
  const 작성연월 = `${today.getFullYear()}년 ${today.getMonth() + 1}월`;

  const wb = new ExcelJS.Workbook();

  excelLib.buildCoverPageSheet(wb.addWorksheet("1.설계표지"), { 연도, 용역명, 발주기관명 });

  excelLib.buildSummarySheet(wb.addWorksheet("2.갑지"), {
    용역명,
    작성연월,
    사업위치: 과업대상지,
    사업개요: [`단계 : ${PORT_STAGE_LABELS[input.variant]}`, `과업대상면적 : ${portCalc.formatArea(input.과업대상면적)}`, `항만유형 : ${input.항만유형}`, `지역 : ${input.지역}`],
    사업기간: 과업기간표시,
    총용역비: excelLib.formulaCell("'3.총괄'!K22", 총용역비),
    순용역비: excelLib.formulaCell("'3.총괄'!K18", 합계),
    부가가치세: excelLib.formulaCell("'3.총괄'!K20", 부가세),
    발주기관명,
  });

  excelLib.buildOverallSheet(wb.addWorksheet("3.총괄"), {
    용역명,
    rows: [
      { label: "1. 직접인건비", 노무비: excelLib.formulaCell(`SUM('5.투입인원수 산정'!${laborRange})`, 직접인건비), 합계금액: excelLib.formulaCell("F4", 직접인건비) },
      { label: "2. 직접경비", 경비금액: excelLib.formulaCell("'7.경비'!F6", 직접경비), 합계금액: excelLib.formulaCell("J6", 직접경비) },
      { label: "3. 제경비", 합계금액: excelLib.formulaCell("K4*110/100", 제경비), 비고: `직접인건비×${rates.제경비율}%` },
      { label: "4. 기술료", 합계금액: excelLib.formulaCell("(K4+K8)*20/100", 기술료), 비고: `(직접인건비+제경비)×${rates.기술료율}%` },
      { label: "소   계", 합계금액: excelLib.formulaCell("SUM(K4:K10)", 소계), bold: true },
      { label: "5. 손해배상공제료", 합계금액: excelLib.formulaCell(`'${PORT_INSURANCE_SHEET}'!B5`, 손해공제비기본값), 비고: "엔지니어링공제조합 견적 반영" },
      { label: "6. 절   사", 합계금액: 0, 비고: "미적용(정책 미정)" },
      { label: "합   계", 합계금액: excelLib.formulaCell("SUM(K12:K16)", 합계), bold: true },
      { label: "7. 부가가치세", 합계금액: excelLib.formulaCell("K18*10/100", 부가세), 비고: `합계×${rates.부가세율}%` },
      { label: "총 용 역 비", 합계금액: excelLib.formulaCell("K18+K20", 총용역비), bold: true },
    ],
  });

  const unitPriceItemDefs = criteriaRows.map((row, i) => {
    const key = `${row.업무구분}|${row.세부항목 || ""}`;
    const r = resultByKey[key];
    const l = laborByKey[key];
    return {
      품목명: row.세부항목 ? `[${row.phase}] ${row.업무구분} ${row.세부항목}` : `[${row.phase}] ${row.업무구분}`,
      기간: (l && l.기간) || 1,
      등급별: r ? portCalc.GRADES.filter((g) => r.grades[g] > 0).map((g) => ({
        등급: g,
        인원: excelLib.formulaCell(laborSheetCellRefSplit(portCalc.GRADES, g, i), r.grades[g]),
      })) : [],
      조정됨: r && r.조정됨,
    };
  });
  excelLib.buildUnitPriceListSheet(wb.addWorksheet("4.일위대가"), {
    items: excelLib.buildUnitPriceItems(unitPriceItemDefs, wageByGrade, PORT_SECTOR_COL),
  });

  const laborSheet = wb.addWorksheet("5.투입인원수 산정");
  excelLib.buildLaborEstimateSheet(laborSheet, { GRADES: portCalc.GRADES, rows: portLaborRows, splitFactors: true });
  excelLib.embedReferenceImages(wb, laborSheet, {
    buffers: readCriteriaImages("port", "투입인원수_산정기준", input.variant),
    startCol: nextFreeCol(laborSheet), row: 0, width: 420, height: 594,
  });

  const factorSheet = wb.addWorksheet(PORT_FACTOR_SHEET);
  const factorSheetResult = excelLib.buildFactorSheet(factorSheet, {
    사업조건,
    적용계수,
    과업별적용: {
      columns: [
        { key: "업무구분", type: "name", header: "업 무 구 분" },
        { key: "환산계수", type: "qty", header: "환산계수" },
        { key: "보정계수", type: "qty", header: "보정계수" },
        { key: "비고", type: "note", header: "비 고" },
        ...portCalc.GRADES.map((g) => ({ key: `기준_${g}`, type: "qty", header: `${g}\n(기준)` })),
        ...portCalc.GRADES.map((g) => ({ key: `최종_${g}`, type: "qty", header: `${g}\n(최종)` })),
      ],
      rows: factorRows,
    },
  });
  if (factorSheetResult.과업별시작행 !== 과업별시작행) {
    throw new Error(`"5.투입인원수 산정"이 참조한 행(${과업별시작행})과 실제 "${PORT_FACTOR_SHEET}" 레이아웃이 어긋났다.`);
  }
  excelLib.embedReferenceImages(wb, factorSheet, {
    buffers: readCriteriaImages("port", "환산계수_보정계수", input.variant),
    startCol: nextFreeCol(factorSheet), row: 0, width: 420, height: 594,
  });

  excelLib.buildListSheet(wb.addWorksheet("7.경비"), {
    title: "단   가   산   출   서",
    columns: [
      { key: "항목", type: "name", header: "항 목" },
      { key: "산출내역", type: "spec", header: "산 출 내 역", width: 32 },
      { key: "수량", type: "qty", header: "수 량" },
      { key: "단위", type: "unit", header: "단 위" },
      { key: "단가", type: "amount", header: "단 가" },
      { key: "금액", type: "amount", header: "금 액" },
    ],
    rows: buildDirectExpenseRows(직접경비, ["제출도서 인쇄비", "홍보비", "현장조사 경비"]),
    totalColumns: ["금액"],
  });

  const wageTable = await environmentCalc.fetchWageTableRows(admin.firestore());
  const wageSheet = wb.addWorksheet("8.노임단가");
  excelLib.buildListSheet(wageSheet, {
    title: "노   임   단   가",
    columns: [
      { key: "직종명", type: "name", header: "직 종 명", width: 14 },
      ...["기계설비", "전기", "정보통신", "건설", "환경", "원자력", "기타"].map((f) => ({ key: f, type: "amount", header: f, width: 12 })),
    ],
    rows: wageTable,
    totalColumns: [],
  });
  // 표(직종명+7개 분야, H열까지) 바로 옆 I열에 붙인다 — 인쇄 영역도 이 이미지까지 포함하도록
  // L열까지 넓혀뒀다(excelReportLibrary.js의 applyCleanPrintFrame, "8.노임단가" 전용 여유 4칸
  // 참고, 2027-01-02 사용자 보고).
  excelLib.embedReferenceImage(wb, wageSheet, { buffer: readWageNoticeImage(), col: 8, row: 0, width: 480, height: 679 });

  excelLib.buildEngineeringInsuranceSheet(wb.addWorksheet(PORT_INSURANCE_SHEET), { 견적액: 손해공제비기본값 });

  wb.eachSheet((ws) => excelLib.applyCleanPrintFrame(ws));

  return Buffer.from(await wb.xlsx.writeBuffer());
}

// Ⅳ.예정공정표: 2026-12-28 과업지시서 표준 재작성(surgical 방식). 5개 variant 전부 Ⅲ 중구분이
// "1.조사/2.계획/3.설계/4.성과품 작성" 4개로 동일.
const PORT_SCHEDULE_CATEGORIES = ["1. 조사", "2. 계획", "3. 설계", "4. 성과품 작성"];
const PORT_SCHEDULE_WEIGHTS = [15, 25, 40, 20];
// 템플릿 secPr 기준 usable width = pagePr.width(59530) - margin.left/right(5400×2) = 48730.
const PORT_USABLE_WIDTH = 48730;
// 2026-12-28 port 5개 템플릿을 pipecleaning 셸로 완전 재조립(header.xml 바이트 동일화)하면서
// 앵커도 road/railway와 동일한 새 스타일 id 체계(paraPr=36, charPr=36, id=2)로 갱신.
async function buildPortDirective({ variant, 용역명, 발주기관명, 과업대상지, 과업기간표시, 과업기간일수, input, 추가요구사항, 문단수정 }) {
  const templatePath = path.join(__dirname, "serviceBlueprint", "port", "templates", `${variant}.hwpx`);
  const zip = await JSZip.loadAsync(fs.readFileSync(templatePath));
  const sectionNames = Object.keys(zip.files).filter((n) => /^Contents\/section\d+\.xml$/i.test(n));

  const today = new Date().toISOString().slice(0, 10);
  const valueByToken = {
    "용역명": 용역명,
    "날짜": today,
    "발주기관명": 발주기관명,
    "과업대상지": 과업대상지,
    "항만유형": input.항만유형,
    "지역": input.지역,
    "기존계획성격": input.기본계획성격, // basic_plan 템플릿 전용 토큰(이름이 "기존계획성격"으로 다름 — calc.js의 "기본계획성격" 값을 그대로 넣음)
    "공사성격": input.공사성격,
    "설계수심": input.수심, // basic/detail/basic_detail 템플릿 전용 토큰(calc.js 쪽 필드명은 "수심")
    "과업기간": 과업기간표시,
  };

  let scheduleTableXml = "";
  if (Number.isFinite(과업기간일수) && 과업기간일수 > 0) {
    ({ xml: scheduleTableXml } = scheduleTableLib.buildScheduleTableXml({
      categories: PORT_SCHEDULE_CATEGORIES,
      totalDays: 과업기간일수,
      weights: PORT_SCHEDULE_WEIGHTS,
      usableWidth: PORT_USABLE_WIDTH,
      // 2027-01-01 사용자가 라이브러리 5개 템플릿(한글 수동편집)을 넘기며 한글 저장 시 borderFill
      // id=5(채움색)가 통째로 사라지고 id=4(빈칸)까지 다른 서식으로 바뀌는 동일 버그 재발 — 기존
      // id=4/5 정의를 5/6으로 새로 추가해 복구했다(기존 id=4는 건드리지 않음, 변경된 내용을 그대로
      // 다른 용도로 쓰고 있을 수 있어서).
      emptyBorderFillIDRef: "5",
      filledBorderFillIDRef: "6",
      tblBorderFillIDRef: "5",
    }));
  }

  for (const name of sectionNames) {
    let xml = await zip.file(name).async("string");
    xml = applyParagraphEdits(xml, 문단수정);
    xml = applyGenericExtraClauses(xml, 추가요구사항);
    xml = insertAfterParagraphText(xml, "Ⅳ. 예정공정표", scheduleTableXml, { last: true });
    xml = xml.replace(/\{\{([^}]+)\}\}/g, (m, token) => {
      const value = valueByToken[token.trim()];
      return value != null ? escapeXml(value) : m;
    });
    zip.file(name, xml);
  }

  return zip.generateAsync({ type: "nodebuffer" });
}

exports.generatePortDocuments = onCall({ memory: "512MiB", timeoutSeconds: 60 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const data = request.data || {};
  const 용역명 = String(data.용역명 || "").trim();
  const 발주기관명 = String(data.발주기관명 || "").trim();
  const 과업대상지 = String(data.과업대상지 || "").trim();
  const 과업기간일수 = Number(data.과업기간일수);
  if (!용역명 || !발주기관명 || !과업대상지) {
    throw new HttpsError("invalid-argument", "용역명·발주기관명·과업대상지를 모두 입력해주세요.");
  }
  if (!Number.isFinite(과업기간일수) || 과업기간일수 <= 0) {
    throw new HttpsError("invalid-argument", "과업기간(일수)을 올바르게 입력해주세요.");
  }

  const input = assertPortInput(data);
  const { criteriaRows, wageByGrade, criteriaResult, labor, statement, ratiosByItem } = await runPortCalculation(input);
  await consumeGeneration(uid);

  const 과업기간표시 = environmentCalc.formatPeriod(과업기간일수);

  const 추가요구사항 = sanitizeExtraClauses(data.추가요구사항);
  const 문단수정 = sanitizeParagraphEdits(data.문단수정);
  const [xlsxBuf, hwpxBuf] = await Promise.all([
    buildPortExcel({ 용역명, 발주기관명, 과업대상지, 과업기간표시, input, criteriaRows, wageByGrade, criteriaResult, labor, statement, ratiosByItem }),
    buildPortDirective({ 추가요구사항, 문단수정, variant: input.variant, 용역명, 발주기관명, 과업대상지, 과업기간표시, 과업기간일수, input }),
  ]);

  return {
    fileBaseName: 용역명,
    도급예정액: statement.도급예정액,
    statement,
    xlsxBase64: xlsxBuf.toString("base64"),
    hwpxBase64: hwpxBuf.toString("base64"),
  };
});

exports.previewPortDirective = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const data = request.data || {};
  const 용역명 = String(data.용역명 || "").trim();
  const 발주기관명 = String(data.발주기관명 || "").trim();
  const 과업대상지 = String(data.과업대상지 || "").trim();
  const 과업기간일수 = Number(data.과업기간일수);
  if (!용역명 || !발주기관명 || !과업대상지) {
    throw new HttpsError("invalid-argument", "용역명·발주기관명·과업대상지를 모두 입력해주세요.");
  }
  if (!Number.isFinite(과업기간일수) || 과업기간일수 <= 0) {
    throw new HttpsError("invalid-argument", "과업기간(일수)을 올바르게 입력해주세요.");
  }

  const input = assertPortInput(data);
  const 과업기간표시 = environmentCalc.formatPeriod(과업기간일수);

  const 추가요구사항 = sanitizeExtraClauses(data.추가요구사항);
  const 문단수정 = sanitizeParagraphEdits(data.문단수정);
  const hwpxBuf = await buildPortDirective({ 추가요구사항, 문단수정, variant: input.variant, 용역명, 발주기관명, 과업대상지, 과업기간표시, 과업기간일수, input });
  return { previewText: await extractReadableText(hwpxBuf) };
});

// ── 하천(하천개수실시설계/생태하천실시설계) — 「건설엔지니어링 대가 등에 관한 기준」[별표1]
// 제5장 하천분야 설계 5-1~5-2를 코드로 옮긴 것(2026-12-16, 산출근거 라이브러리 26~27번 폴더
// 이미지 직접 대조 후 serviceBlueprint/river/calc.js에 구현). **이 바구니는 다른 군과 달리
// "단계"가 아니라 "유형"이 다른 것이다** — 하천개수실시설계·생태하천실시설계 둘 다 "실시설계"
// 한 단계뿐이고 사업 성격 자체가 다르다. 그래서 질문도 "단계 선택"이 아니라 "유형 선택"으로
// 설계했다(assertRiverInput의 `유형` 필드, chat.html의 RIVER_QUESTIONS "유형" 질문 참고).
const RIVER_TYPE_LABELS = riverCalc.VARIANT_LABELS; // { channel: "하천개수실시설계", eco: "생태하천실시설계" }
function riverVariant(유형) {
  return Object.keys(RIVER_TYPE_LABELS).find((k) => RIVER_TYPE_LABELS[k] === 유형);
}

function assertRiverInput(data) {
  const d = data || {};
  const variant = riverVariant(d.유형);
  if (!variant) {
    throw new HttpsError("invalid-argument", `유형을 올바르게 선택해주세요. (${Object.values(RIVER_TYPE_LABELS).join("/")})`);
  }
  const num = (v) => Math.max(0, Number(v) || 0);

  if (!(d.지역특성 in riverCalc.CORR_VALUES.지역특성)) {
    throw new HttpsError("invalid-argument", `지역특성을 올바르게 선택해주세요. (${Object.keys(riverCalc.CORR_VALUES.지역특성).join("/")})`);
  }
  const gradeOptions = riverCalc.riverGradeOptions(variant);
  if (!(d.하천등급 in gradeOptions)) {
    throw new HttpsError("invalid-argument", `하천등급을 올바르게 선택해주세요. (${Object.keys(gradeOptions).join("/")})`);
  }
  if (!(d.기본계획경과년수 in riverCalc.CORR_VALUES.기본계획경과년수)) {
    throw new HttpsError("invalid-argument", `기본계획경과년수를 올바르게 선택해주세요. (${Object.keys(riverCalc.CORR_VALUES.기본계획경과년수).join("/")})`);
  }

  const input = {
    variant, 유형: d.유형,
    지역특성: d.지역특성, 하천등급: d.하천등급, 기본계획경과년수: d.기본계획경과년수,
    연약지반있음: !!d.연약지반있음, 기본계획변경있음: !!d.기본계획변경있음,
    rates: d.rates ? d.rates : {},
    조정항목: sanitizeAdjustments(d.조정항목),
  };

  if (variant === "channel") {
    // channel(하천개수)은 "축제(축보)연장"이 전체 공통 스케일 변수다.
    const 축제축보연장 = Number(d.축제축보연장);
    if (!Number.isFinite(축제축보연장) || 축제축보연장 <= 0) {
      throw new HttpsError("invalid-argument", "축제(축보)연장(km)을 올바르게 입력해주세요.");
    }
    input.축제축보연장 = 축제축보연장;
    input.연약지반연장 = input.연약지반있음 ? num(d.연약지반연장) : 0;
  } else {
    // eco(생태하천)는 "하천연장"이 공통 스케일 변수이고, "축제(축보)연장"은 "제방 및 호안설계"
    // 행 하나에만 쓰이는 별개 변수다.
    const 하천연장 = Number(d.하천연장);
    if (!Number.isFinite(하천연장) || 하천연장 <= 0) {
      throw new HttpsError("invalid-argument", "하천연장(km)을 올바르게 입력해주세요.");
    }
    input.하천연장 = 하천연장;
    input.축제축보연장 = num(d.축제축보연장);
  }

  const 교량있음 = !!d.교량있음;
  input.교량있음 = 교량있음;
  input.교량연장 = 교량있음
    ? { A: num(d.교량연장A), B: num(d.교량연장B), C: num(d.교량연장C), D: num(d.교량연장D) }
    : null;
  input.교량개소 = 교량있음
    ? { A: num(d.교량개소A), B: num(d.교량개소B), C: num(d.교량개소C), D: num(d.교량개소D) }
    : null;

  return input;
}

async function runRiverCalculation(input) {
  const db = admin.firestore();
  const [criteriaRows, wageByGrade] = await Promise.all([
    riverCalc.fetchCriteriaRows(db, input.variant),
    riverCalc.fetchWageByGrade(db),
  ]);
  let criteriaResult = riverCalc.computeCriteriaResult(input.variant, criteriaRows, input);
  let adjustmentNotes = [];
  let ratiosByItem = {};
  if (input.조정항목 && input.조정항목.length) {
    const baseLabor = riverCalc.computeLaborCost(criteriaResult, wageByGrade);
    const applied = applyItemAdjustments(criteriaResult, baseLabor.rows, input.조정항목);
    criteriaResult = applied.criteriaResult;
    adjustmentNotes = applied.notes;
    ratiosByItem = applied.ratiosByItem;
  }
  const labor = riverCalc.computeLaborCost(criteriaResult, wageByGrade);
  const statement = environmentCalc.computeStatement(labor.직접인건비, input.rates);
  return { criteriaRows, wageByGrade, criteriaResult, labor, statement, adjustmentNotes, ratiosByItem };
}

exports.calculateRiverFee = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const input = assertRiverInput(request.data);
  const { criteriaRows, labor, statement, adjustmentNotes } = await runRiverCalculation(input);

  const technicalRows = labor.rows
    .map((r, i) => ({
      phase: r.phase, 업무구분: r.업무구분, 세부항목: r.세부항목, 단위: r.단위, grades: r.grades, 기간: r.기간, 계: r.계,
      정의: criteriaRows[i] && criteriaRows[i].정의,
      조정됨: !!r.조정됨, 조정사유: r.조정사유,
    }))
    .filter((r) => r.계 > 0 || r.조정됨);

  return { technicalRows, 직접인건비: labor.직접인건비, statement, adjustmentNotes };
});

const RIVER_SECTOR_COL = 5;
const RIVER_FACTOR_SHEET = "6.보정계수·환산계수 산출";
const RIVER_INSURANCE_SHEET = "9.엔지니어링공제비";

function riverLengthLabel(input) {
  // channel은 "축제(축보)연장"이 공통 스케일 변수라 이걸 "하천연장" 자리에 대신 표시한다
  // (hwpx 템플릿 토큰이 두 variant 전부 "하천연장" 하나뿐이라 그 자리에 넣을 값).
  return input.variant === "channel" ? riverCalc.formatLength(input.축제축보연장) : riverCalc.formatLength(input.하천연장);
}

async function buildRiverExcel({
  용역명, 발주기관명, 과업대상지, 과업기간표시,
  input, criteriaRows, wageByGrade, criteriaResult, labor, statement,
  ratiosByItem = {},
}) {
  const ExcelJS = require("exceljs");

  const factorRows = criteriaRows.map((row, i) => {
    const label = row.세부항목 ? `${row.업무구분} - ${row.세부항목}` : row.업무구분;
    const entry = {
      업무구분: `[${row.phase}] ${label}`,
      환산계수: criteriaResult[i].환산계수,
      보정계수: criteriaResult[i].보정계수,
      비고: criteriaResult[i].비고 || `환산계수 ${row.환산계수 || "없음"}`,
    };
    riverCalc.GRADES.forEach((g) => {
      entry[`기준_${g}`] = row.grades[g] || "";
      entry[`최종_${g}`] = criteriaResult[i].grades[g] || "";
    });
    return entry;
  });

  const 사업조건 = [
    { 항목: "유형", 값: RIVER_TYPE_LABELS[input.variant] },
    { 항목: "지역특성", 값: input.지역특성 },
    { 항목: "하천등급", 값: input.하천등급 },
    { 항목: "연약지반", 값: input.연약지반있음 ? "유" : "무" },
    { 항목: "기본계획경과년수", 값: input.기본계획경과년수 },
    { 항목: "기본계획변경", 값: input.기본계획변경있음 ? "유" : "무" },
  ];
  if (input.variant === "channel") {
    사업조건.push({ 항목: "축제(축보)연장", 값: riverCalc.formatLength(input.축제축보연장) });
    if (input.연약지반있음) 사업조건.push({ 항목: "연약지반연장", 값: riverCalc.formatLength(input.연약지반연장) });
  } else {
    사업조건.push(
      { 항목: "하천연장", 값: riverCalc.formatLength(input.하천연장) },
      { 항목: "축제(축보)연장(제방·호안설계용)", 값: riverCalc.formatLength(input.축제축보연장) },
    );
  }
  사업조건.push({ 항목: "교량", 값: input.교량있음 ? "있음" : "없음" });

  const corr = riverCalc.computeCorrectionFactors(input.variant, input);
  const 적용계수 = Object.keys(corr).map((key) => ({ 항목: `보정계수(${key})`, 값: corr[key] }));
  const 과업별시작행 = excelLib.factorSheetTaskStartRow(사업조건.length, 적용계수.length);

  const laborItems = criteriaRows.map((row, i) => ({
    업무구분: row.세부항목 ? `[${row.phase}] ${row.업무구분} - ${row.세부항목}` : `[${row.phase}] ${row.업무구분}`,
    단위: row.단위,
    기간: labor.rows[i].기간 || 1,
    counts: row.grades,
    환산계수: excelLib.formulaCell(`'${RIVER_FACTOR_SHEET}'!B${과업별시작행 + i}`, factorRows[i].환산계수),
    보정계수: adjustedFactorCell(`'${RIVER_FACTOR_SHEET}'!C${과업별시작행 + i}`, factorRows[i].보정계수, ratiosByItem[row.업무구분]),
    조정됨: ratiosByItem[row.업무구분] != null,
  }));
  const { rows: riverLaborRows, 직접인건비 } = excelLib.buildLaborRows(laborItems, riverCalc.GRADES, wageByGrade, RIVER_SECTOR_COL, 3, {}, { splitFactors: true });
  const riverMoneyCol = excelLib.gradeColLetter(riverCalc.GRADES.length + 4);
  const laborRange = `${riverMoneyCol}3:${riverMoneyCol}${2 + laborItems.length}`;

  const { rates } = statement;
  const byType = Object.fromEntries(statement.rows.map((r) => [r.공종, r.금액]));
  const 직접경비 = rates.직접경비;
  const 제경비 = byType["제경비"];
  const 기술료 = byType["기술료"];
  const 소계 = 직접인건비 + 직접경비 + 제경비 + 기술료;
  const 손해공제비기본값 = byType["손해공제비"];
  const 합계 = 소계 + 손해공제비기본값;
  const 부가세 = byType["부가가치세"];
  const 총용역비 = statement.도급예정액;

  const today = new Date();
  const 연도 = `${today.getFullYear()}년`;
  const 작성연월 = `${today.getFullYear()}년 ${today.getMonth() + 1}월`;

  const wb = new ExcelJS.Workbook();

  excelLib.buildCoverPageSheet(wb.addWorksheet("1.설계표지"), { 연도, 용역명, 발주기관명 });

  excelLib.buildSummarySheet(wb.addWorksheet("2.갑지"), {
    용역명,
    작성연월,
    사업위치: 과업대상지,
    사업개요: [`유형 : ${RIVER_TYPE_LABELS[input.variant]}`, `하천등급 : ${input.하천등급}`, `${input.variant === "channel" ? "축제(축보)연장" : "하천연장"} : ${riverLengthLabel(input)}`],
    사업기간: 과업기간표시,
    총용역비: excelLib.formulaCell("'3.총괄'!K22", 총용역비),
    순용역비: excelLib.formulaCell("'3.총괄'!K18", 합계),
    부가가치세: excelLib.formulaCell("'3.총괄'!K20", 부가세),
    발주기관명,
  });

  excelLib.buildOverallSheet(wb.addWorksheet("3.총괄"), {
    용역명,
    rows: [
      { label: "1. 직접인건비", 노무비: excelLib.formulaCell(`SUM('5.투입인원수 산정'!${laborRange})`, 직접인건비), 합계금액: excelLib.formulaCell("F4", 직접인건비) },
      { label: "2. 직접경비", 경비금액: excelLib.formulaCell("'7.경비'!F6", 직접경비), 합계금액: excelLib.formulaCell("J6", 직접경비) },
      { label: "3. 제경비", 합계금액: excelLib.formulaCell("K4*110/100", 제경비), 비고: `직접인건비×${rates.제경비율}%` },
      { label: "4. 기술료", 합계금액: excelLib.formulaCell("(K4+K8)*20/100", 기술료), 비고: `(직접인건비+제경비)×${rates.기술료율}%` },
      { label: "소   계", 합계금액: excelLib.formulaCell("SUM(K4:K10)", 소계), bold: true },
      { label: "5. 손해배상공제료", 합계금액: excelLib.formulaCell(`'${RIVER_INSURANCE_SHEET}'!B5`, 손해공제비기본값), 비고: "엔지니어링공제조합 견적 반영" },
      { label: "6. 절   사", 합계금액: 0, 비고: "미적용(정책 미정)" },
      { label: "합   계", 합계금액: excelLib.formulaCell("SUM(K12:K16)", 합계), bold: true },
      { label: "7. 부가가치세", 합계금액: excelLib.formulaCell("K18*10/100", 부가세), 비고: `합계×${rates.부가세율}%` },
      { label: "총 용 역 비", 합계금액: excelLib.formulaCell("K18+K20", 총용역비), bold: true },
    ],
  });

  const unitPriceItemDefs = criteriaResult.map((row, i) => ({
    품목명: row.세부항목 ? `[${row.phase}] ${row.업무구분} ${row.세부항목}` : `[${row.phase}] ${row.업무구분}`,
    기간: labor.rows[i].기간 || 1,
    등급별: riverCalc.GRADES.filter((g) => row.grades[g] > 0).map((g) => ({
      등급: g,
      인원: excelLib.formulaCell(laborSheetCellRefSplit(riverCalc.GRADES, g, i), row.grades[g]),
    })),
    조정됨: row.조정됨,
  }));
  excelLib.buildUnitPriceListSheet(wb.addWorksheet("4.일위대가"), {
    items: excelLib.buildUnitPriceItems(unitPriceItemDefs, wageByGrade, RIVER_SECTOR_COL),
  });

  const laborSheet = wb.addWorksheet("5.투입인원수 산정");
  excelLib.buildLaborEstimateSheet(laborSheet, { GRADES: riverCalc.GRADES, rows: riverLaborRows, splitFactors: true });
  excelLib.embedReferenceImages(wb, laborSheet, {
    buffers: readCriteriaImages("river", "투입인원수_산정기준", input.variant),
    startCol: nextFreeCol(laborSheet), row: 0, width: 420, height: 594,
  });

  const factorSheet = wb.addWorksheet(RIVER_FACTOR_SHEET);
  const factorSheetResult = excelLib.buildFactorSheet(factorSheet, {
    사업조건,
    적용계수,
    과업별적용: {
      columns: [
        { key: "업무구분", type: "name", header: "업 무 구 분" },
        { key: "환산계수", type: "qty", header: "환산계수" },
        { key: "보정계수", type: "qty", header: "보정계수" },
        { key: "비고", type: "note", header: "비 고" },
        ...riverCalc.GRADES.map((g) => ({ key: `기준_${g}`, type: "qty", header: `${g}\n(기준)` })),
        ...riverCalc.GRADES.map((g) => ({ key: `최종_${g}`, type: "qty", header: `${g}\n(최종)` })),
      ],
      rows: factorRows,
    },
  });
  if (factorSheetResult.과업별시작행 !== 과업별시작행) {
    throw new Error(`"5.투입인원수 산정"이 참조한 행(${과업별시작행})과 실제 "${RIVER_FACTOR_SHEET}" 레이아웃이 어긋났다.`);
  }
  excelLib.embedReferenceImages(wb, factorSheet, {
    buffers: readCriteriaImages("river", "환산계수_보정계수", input.variant),
    startCol: nextFreeCol(factorSheet), row: 0, width: 420, height: 594,
  });

  excelLib.buildListSheet(wb.addWorksheet("7.경비"), {
    title: "단   가   산   출   서",
    columns: [
      { key: "항목", type: "name", header: "항 목" },
      { key: "산출내역", type: "spec", header: "산 출 내 역", width: 32 },
      { key: "수량", type: "qty", header: "수 량" },
      { key: "단위", type: "unit", header: "단 위" },
      { key: "단가", type: "amount", header: "단 가" },
      { key: "금액", type: "amount", header: "금 액" },
    ],
    rows: buildDirectExpenseRows(직접경비, ["제출도서 인쇄비", "홍보비", "현장조사 경비"]),
    totalColumns: ["금액"],
  });

  const wageTable = await environmentCalc.fetchWageTableRows(admin.firestore());
  const wageSheet = wb.addWorksheet("8.노임단가");
  excelLib.buildListSheet(wageSheet, {
    title: "노   임   단   가",
    columns: [
      { key: "직종명", type: "name", header: "직 종 명", width: 14 },
      ...["기계설비", "전기", "정보통신", "건설", "환경", "원자력", "기타"].map((f) => ({ key: f, type: "amount", header: f, width: 12 })),
    ],
    rows: wageTable,
    totalColumns: [],
  });
  // 표(직종명+7개 분야, H열까지) 바로 옆 I열에 붙인다 — 인쇄 영역도 이 이미지까지 포함하도록
  // L열까지 넓혀뒀다(excelReportLibrary.js의 applyCleanPrintFrame, "8.노임단가" 전용 여유 4칸
  // 참고, 2027-01-02 사용자 보고).
  excelLib.embedReferenceImage(wb, wageSheet, { buffer: readWageNoticeImage(), col: 8, row: 0, width: 480, height: 679 });

  excelLib.buildEngineeringInsuranceSheet(wb.addWorksheet(RIVER_INSURANCE_SHEET), { 견적액: 손해공제비기본값 });

  wb.eachSheet((ws) => excelLib.applyCleanPrintFrame(ws));

  return Buffer.from(await wb.xlsx.writeBuffer());
}

// Ⅳ.예정공정표: 2개 variant(channel/eco) 전부 Ⅲ 중구분이 "1.조사/2.계획/3.설계/4.성과품 작성" 4개로
// 동일(criteria와도 일치). 가중치는 "설계"가 실제 작업량 대부분을 차지한다고 보고 가장 크게.
const RIVER_SCHEDULE_CATEGORIES = ["1. 조사", "2. 계획", "3. 설계", "4. 성과품 작성"];
const RIVER_SCHEDULE_WEIGHTS = [10, 20, 50, 20];
// 템플릿(river/templates/*.hwpx) secPr 기준 usable width = pagePr.width(59530) - margin.left/right(5400×2) = 48730.
const RIVER_USABLE_WIDTH = 48730;
// 2026-12-28 river 2개 템플릿을 pipecleaning 셸로 완전 재조립(header.xml 바이트 동일화)하면서
// 앵커도 road/railway와 동일한 새 스타일 id 체계(paraPr=36, charPr=36, id=2)로 갱신.
async function buildRiverDirective({ variant, 용역명, 발주기관명, 과업대상지, 과업기간표시, 과업기간일수, input, 추가요구사항, 문단수정 }) {
  const templatePath = path.join(__dirname, "serviceBlueprint", "river", "templates", `${variant}.hwpx`);
  const zip = await JSZip.loadAsync(fs.readFileSync(templatePath));
  const sectionNames = Object.keys(zip.files).filter((n) => /^Contents\/section\d+\.xml$/i.test(n));

  const today = new Date().toISOString().slice(0, 10);
  const valueByToken = {
    "용역명": 용역명,
    "날짜": today,
    "발주기관명": 발주기관명,
    "과업대상지": 과업대상지,
    "하천등급": input.하천등급,
    "하천연장": riverLengthLabel(input),
    "연약지반유무": input.연약지반있음 ? "유" : "무",
    "과업기간": 과업기간표시,
  };

  let scheduleTableXml = "";
  if (Number.isFinite(과업기간일수) && 과업기간일수 > 0) {
    ({ xml: scheduleTableXml } = scheduleTableLib.buildScheduleTableXml({
      categories: RIVER_SCHEDULE_CATEGORIES,
      totalDays: 과업기간일수,
      weights: RIVER_SCHEDULE_WEIGHTS,
      usableWidth: RIVER_USABLE_WIDTH,
      // 2027-01-01 사용자가 라이브러리 2개 템플릿(한글 수동편집)을 넘기며 한글 저장 시 borderFill
      // id=5(채움색)가 통째로 사라지고 id=4(빈칸)까지 다른 서식으로 바뀌는 동일 버그 재발 — 기존
      // id=4/5 정의를 5/6으로 새로 추가해 복구했다(기존 id=4는 건드리지 않음, 변경된 내용을 그대로
      // 다른 용도로 쓰고 있을 수 있어서).
      emptyBorderFillIDRef: "5",
      filledBorderFillIDRef: "6",
      tblBorderFillIDRef: "5",
    }));
  }

  for (const name of sectionNames) {
    let xml = await zip.file(name).async("string");
    xml = applyParagraphEdits(xml, 문단수정);
    xml = applyGenericExtraClauses(xml, 추가요구사항);
    xml = insertAfterParagraphText(xml, "Ⅳ. 예정공정표", scheduleTableXml, { last: true });
    xml = xml.replace(/\{\{([^}]+)\}\}/g, (m, token) => {
      const value = valueByToken[token.trim()];
      return value != null ? escapeXml(value) : m;
    });
    zip.file(name, xml);
  }

  return zip.generateAsync({ type: "nodebuffer" });
}

exports.generateRiverDocuments = onCall({ memory: "512MiB", timeoutSeconds: 60 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const data = request.data || {};
  const 용역명 = String(data.용역명 || "").trim();
  const 발주기관명 = String(data.발주기관명 || "").trim();
  const 과업대상지 = String(data.과업대상지 || "").trim();
  const 과업기간일수 = Number(data.과업기간일수);
  if (!용역명 || !발주기관명 || !과업대상지) {
    throw new HttpsError("invalid-argument", "용역명·발주기관명·과업대상지를 모두 입력해주세요.");
  }
  if (!Number.isFinite(과업기간일수) || 과업기간일수 <= 0) {
    throw new HttpsError("invalid-argument", "과업기간(일수)을 올바르게 입력해주세요.");
  }

  const input = assertRiverInput(data);
  const { criteriaRows, wageByGrade, criteriaResult, labor, statement, ratiosByItem } = await runRiverCalculation(input);
  await consumeGeneration(uid);

  const 과업기간표시 = environmentCalc.formatPeriod(과업기간일수);

  const 추가요구사항 = sanitizeExtraClauses(data.추가요구사항);
  const 문단수정 = sanitizeParagraphEdits(data.문단수정);
  const [xlsxBuf, hwpxBuf] = await Promise.all([
    buildRiverExcel({ 용역명, 발주기관명, 과업대상지, 과업기간표시, input, criteriaRows, wageByGrade, criteriaResult, labor, statement, ratiosByItem }),
    buildRiverDirective({ 추가요구사항, 문단수정, variant: input.variant, 용역명, 발주기관명, 과업대상지, 과업기간표시, 과업기간일수, input }),
  ]);

  return {
    fileBaseName: 용역명,
    도급예정액: statement.도급예정액,
    statement,
    xlsxBase64: xlsxBuf.toString("base64"),
    hwpxBase64: hwpxBuf.toString("base64"),
  };
});

exports.previewRiverDirective = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const data = request.data || {};
  const 용역명 = String(data.용역명 || "").trim();
  const 발주기관명 = String(data.발주기관명 || "").trim();
  const 과업대상지 = String(data.과업대상지 || "").trim();
  const 과업기간일수 = Number(data.과업기간일수);
  if (!용역명 || !발주기관명 || !과업대상지) {
    throw new HttpsError("invalid-argument", "용역명·발주기관명·과업대상지를 모두 입력해주세요.");
  }
  if (!Number.isFinite(과업기간일수) || 과업기간일수 <= 0) {
    throw new HttpsError("invalid-argument", "과업기간(일수)을 올바르게 입력해주세요.");
  }

  const input = assertRiverInput(data);
  const 과업기간표시 = environmentCalc.formatPeriod(과업기간일수);

  const 추가요구사항 = sanitizeExtraClauses(data.추가요구사항);
  const 문단수정 = sanitizeParagraphEdits(data.문단수정);
  const hwpxBuf = await buildRiverDirective({ 추가요구사항, 문단수정, variant: input.variant, 용역명, 발주기관명, 과업대상지, 과업기간표시, 과업기간일수, input });
  return { previewText: await extractReadableText(hwpxBuf) };
});

// ── 댐(타당성조사/기본계획/기본설계/실시설계) — 「건설엔지니어링 대가 등에 관한 기준」[별표1]
// 제6장 댐분야 설계 6-1~6-4를 코드로 옮긴 것(2026-12-16, 산출근거 라이브러리 28~31번 폴더 이미지
// 직접 대조 후 serviceBlueprint/dam/calc.js에 구현). §목표에 명시된 5개 군 중 마지막(5번째) 군.
// 적용수량 축이 7개(유역면적/유역면적(식)/건축면적/댐높이/진입도로연장/시설용량/저수용량)로 다른
// 어떤 바구니보다 많다 — reduction(차감표) 개념은 없다(항만·철도궤도·하천과 동일).
const DAM_STAGE_LABELS = damCalc.VARIANT_LABELS; // { feasibility: "타당성조사", basic_plan: "기본계획", basic: "기본설계", detail: "실시설계" }
function damVariant(단계) {
  return Object.keys(DAM_STAGE_LABELS).find((k) => DAM_STAGE_LABELS[k] === 단계);
}

function assertDamInput(data) {
  const d = data || {};
  const variant = damVariant(d.단계);
  if (!variant) {
    throw new HttpsError("invalid-argument", `단계를 올바르게 선택해주세요. (${Object.values(DAM_STAGE_LABELS).join("/")})`);
  }
  const num = (v) => Math.max(0, Number(v) || 0);

  for (const key of Object.keys(damCalc.CORR_VALUES)) {
    if (!(d[key] in damCalc.CORR_VALUES[key])) {
      throw new HttpsError("invalid-argument", `${key}을(를) 올바르게 선택해주세요. (${Object.keys(damCalc.CORR_VALUES[key]).join("/")})`);
    }
  }

  const 댐높이 = Number(d.댐높이);
  if (!Number.isFinite(댐높이) || 댐높이 <= 0) {
    throw new HttpsError("invalid-argument", "댐높이(m)를 올바르게 입력해주세요.");
  }
  const 저수용량 = Number(d.저수용량);
  if (!Number.isFinite(저수용량) || 저수용량 <= 0) {
    throw new HttpsError("invalid-argument", "저수용량(천만톤)을 올바르게 입력해주세요.");
  }

  return {
    variant, 단계: d.단계,
    유역면적: num(d.유역면적),
    건축면적: num(d.건축면적),
    댐높이,
    진입도로연장: num(d.진입도로연장),
    시설용량: num(d.시설용량),
    저수용량,
    댐형식: d.댐형식, 여수로형식: d.여수로형식, 경과년수: d.경과년수, 댐연장: d.댐연장,
    rates: d.rates ? d.rates : {},
    조정항목: sanitizeAdjustments(d.조정항목),
  };
}

async function runDamCalculation(input) {
  const db = admin.firestore();
  const [criteriaRows, wageByGrade] = await Promise.all([
    damCalc.fetchCriteriaRows(db, input.variant),
    damCalc.fetchWageByGrade(db),
  ]);
  let criteriaResult = damCalc.computeCriteriaResult(input.variant, criteriaRows, input);
  let adjustmentNotes = [];
  let ratiosByItem = {};
  if (input.조정항목 && input.조정항목.length) {
    const baseLabor = damCalc.computeLaborCost(criteriaResult, wageByGrade);
    const applied = applyItemAdjustments(criteriaResult, baseLabor.rows, input.조정항목);
    criteriaResult = applied.criteriaResult;
    adjustmentNotes = applied.notes;
    ratiosByItem = applied.ratiosByItem;
  }
  const labor = damCalc.computeLaborCost(criteriaResult, wageByGrade);
  const statement = environmentCalc.computeStatement(labor.직접인건비, input.rates);
  return { criteriaRows, wageByGrade, criteriaResult, labor, statement, adjustmentNotes, ratiosByItem };
}

exports.calculateDamFee = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const input = assertDamInput(request.data);
  const { criteriaRows, labor, statement, adjustmentNotes } = await runDamCalculation(input);

  const technicalRows = labor.rows
    .map((r, i) => ({
      phase: r.phase, 업무구분: r.업무구분, 세부항목: r.세부항목, 단위: r.단위, grades: r.grades, 기간: r.기간, 계: r.계,
      정의: criteriaRows[i] && criteriaRows[i].정의,
      조정됨: !!r.조정됨, 조정사유: r.조정사유,
    }))
    .filter((r) => r.계 > 0 || r.조정됨);

  return { technicalRows, 직접인건비: labor.직접인건비, statement, adjustmentNotes };
});

const DAM_SECTOR_COL = 5;
const DAM_FACTOR_SHEET = "6.보정계수·환산계수 산출";
const DAM_INSURANCE_SHEET = "9.엔지니어링공제비";

async function buildDamExcel({
  용역명, 발주기관명, 과업대상지, 과업기간표시,
  input, criteriaRows, wageByGrade, criteriaResult, labor, statement,
  ratiosByItem = {},
}) {
  const ExcelJS = require("exceljs");

  const factorRows = criteriaRows.map((row, i) => {
    const label = row.세부항목 ? `${row.업무구분} - ${row.세부항목}` : row.업무구분;
    const entry = {
      업무구분: `[${row.phase}] ${label}`,
      환산계수: criteriaResult[i].환산계수,
      보정계수: criteriaResult[i].보정계수,
      비고: criteriaResult[i].비고 || `환산계수 ${row.환산계수 || "없음"}`,
    };
    damCalc.GRADES.forEach((g) => {
      entry[`기준_${g}`] = row.grades[g] || "";
      entry[`최종_${g}`] = criteriaResult[i].grades[g] || "";
    });
    return entry;
  });

  const 사업조건 = [
    { 항목: "단계", 값: DAM_STAGE_LABELS[input.variant] },
    { 항목: "유역면적", 값: `${input.유역면적}km²` },
    { 항목: "댐높이", 값: damCalc.formatHeight(input.댐높이) },
    { 항목: "저수용량", 값: `${input.저수용량}천만톤` },
    { 항목: "건축면적", 값: `${input.건축면적}㎡` },
    { 항목: "진입도로연장", 값: `${input.진입도로연장}km` },
    { 항목: "시설용량", 값: `${input.시설용량}kw` },
    { 항목: "댐형식", 값: input.댐형식 },
    { 항목: "여수로형식", 값: input.여수로형식 },
    { 항목: "경과년수", 값: input.경과년수 },
    { 항목: "댐연장", 값: input.댐연장 },
  ];

  const corr = damCalc.computeCorrectionFactors(input);
  const 적용계수 = Object.keys(corr).map((key) => ({ 항목: `보정계수(${key})`, 값: corr[key] }));
  const 과업별시작행 = excelLib.factorSheetTaskStartRow(사업조건.length, 적용계수.length);

  const laborItems = criteriaRows.map((row, i) => ({
    업무구분: row.세부항목 ? `[${row.phase}] ${row.업무구분} - ${row.세부항목}` : `[${row.phase}] ${row.업무구분}`,
    단위: row.단위,
    기간: labor.rows[i].기간 || 1,
    counts: row.grades,
    환산계수: excelLib.formulaCell(`'${DAM_FACTOR_SHEET}'!B${과업별시작행 + i}`, factorRows[i].환산계수),
    보정계수: adjustedFactorCell(`'${DAM_FACTOR_SHEET}'!C${과업별시작행 + i}`, factorRows[i].보정계수, ratiosByItem[row.업무구분]),
    조정됨: ratiosByItem[row.업무구분] != null,
  }));
  const { rows: damLaborRows, 직접인건비 } = excelLib.buildLaborRows(laborItems, damCalc.GRADES, wageByGrade, DAM_SECTOR_COL, 3, {}, { splitFactors: true });
  const damMoneyCol = excelLib.gradeColLetter(damCalc.GRADES.length + 4);
  const laborRange = `${damMoneyCol}3:${damMoneyCol}${2 + laborItems.length}`;

  const { rates } = statement;
  const byType = Object.fromEntries(statement.rows.map((r) => [r.공종, r.금액]));
  const 직접경비 = rates.직접경비;
  const 제경비 = byType["제경비"];
  const 기술료 = byType["기술료"];
  const 소계 = 직접인건비 + 직접경비 + 제경비 + 기술료;
  const 손해공제비기본값 = byType["손해공제비"];
  const 합계 = 소계 + 손해공제비기본값;
  const 부가세 = byType["부가가치세"];
  const 총용역비 = statement.도급예정액;

  const today = new Date();
  const 연도 = `${today.getFullYear()}년`;
  const 작성연월 = `${today.getFullYear()}년 ${today.getMonth() + 1}월`;

  const wb = new ExcelJS.Workbook();

  excelLib.buildCoverPageSheet(wb.addWorksheet("1.설계표지"), { 연도, 용역명, 발주기관명 });

  excelLib.buildSummarySheet(wb.addWorksheet("2.갑지"), {
    용역명,
    작성연월,
    사업위치: 과업대상지,
    사업개요: [`단계 : ${DAM_STAGE_LABELS[input.variant]}`, `댐형식 : ${input.댐형식}`, `댐높이 : ${damCalc.formatHeight(input.댐높이)}`, `저수용량 : ${input.저수용량}천만톤`],
    사업기간: 과업기간표시,
    총용역비: excelLib.formulaCell("'3.총괄'!K22", 총용역비),
    순용역비: excelLib.formulaCell("'3.총괄'!K18", 합계),
    부가가치세: excelLib.formulaCell("'3.총괄'!K20", 부가세),
    발주기관명,
  });

  excelLib.buildOverallSheet(wb.addWorksheet("3.총괄"), {
    용역명,
    rows: [
      { label: "1. 직접인건비", 노무비: excelLib.formulaCell(`SUM('5.투입인원수 산정'!${laborRange})`, 직접인건비), 합계금액: excelLib.formulaCell("F4", 직접인건비) },
      { label: "2. 직접경비", 경비금액: excelLib.formulaCell("'7.경비'!F6", 직접경비), 합계금액: excelLib.formulaCell("J6", 직접경비) },
      { label: "3. 제경비", 합계금액: excelLib.formulaCell("K4*110/100", 제경비), 비고: `직접인건비×${rates.제경비율}%` },
      { label: "4. 기술료", 합계금액: excelLib.formulaCell("(K4+K8)*20/100", 기술료), 비고: `(직접인건비+제경비)×${rates.기술료율}%` },
      { label: "소   계", 합계금액: excelLib.formulaCell("SUM(K4:K10)", 소계), bold: true },
      { label: "5. 손해배상공제료", 합계금액: excelLib.formulaCell(`'${DAM_INSURANCE_SHEET}'!B5`, 손해공제비기본값), 비고: "엔지니어링공제조합 견적 반영" },
      { label: "6. 절   사", 합계금액: 0, 비고: "미적용(정책 미정)" },
      { label: "합   계", 합계금액: excelLib.formulaCell("SUM(K12:K16)", 합계), bold: true },
      { label: "7. 부가가치세", 합계금액: excelLib.formulaCell("K18*10/100", 부가세), 비고: `합계×${rates.부가세율}%` },
      { label: "총 용 역 비", 합계금액: excelLib.formulaCell("K18+K20", 총용역비), bold: true },
    ],
  });

  const unitPriceItemDefs = criteriaResult.map((row, i) => ({
    품목명: row.세부항목 ? `[${row.phase}] ${row.업무구분} ${row.세부항목}` : `[${row.phase}] ${row.업무구분}`,
    기간: labor.rows[i].기간 || 1,
    등급별: damCalc.GRADES.filter((g) => row.grades[g] > 0).map((g) => ({
      등급: g,
      인원: excelLib.formulaCell(laborSheetCellRefSplit(damCalc.GRADES, g, i), row.grades[g]),
    })),
    조정됨: row.조정됨,
  }));
  excelLib.buildUnitPriceListSheet(wb.addWorksheet("4.일위대가"), {
    items: excelLib.buildUnitPriceItems(unitPriceItemDefs, wageByGrade, DAM_SECTOR_COL),
  });

  const laborSheet = wb.addWorksheet("5.투입인원수 산정");
  excelLib.buildLaborEstimateSheet(laborSheet, { GRADES: damCalc.GRADES, rows: damLaborRows, splitFactors: true });
  excelLib.embedReferenceImages(wb, laborSheet, {
    buffers: readCriteriaImages("dam", "투입인원수_산정기준", input.variant),
    startCol: nextFreeCol(laborSheet), row: 0, width: 420, height: 594,
    // 기본계획(원본 "29번" 폴더)의 천만톤 단위 8개 업무(수문수리분석·최적개발규모·이설도로및
    // 이주대책·재개발사업·관계기관및주민의견수렴·기계예비설계·기본계획보고서·수리계산서)는
    // 원문 표에 환산계수 ⑥(시설용량, 100kw 단위)으로 표기돼 있으나 단위가 맞지 않아(해당
    // 항목은 저수용량·천만톤 단위) 본 산정에서는 ⑦(저수용량) 환산계수를 적용함(2026-12-19,
    // 사용자가 원본 책자로 재확인 — 원문 표기 오류로 판단).
    note: input.variant === "basic_plan"
      ? "※ 위 표의 「2.수문·수리분석/4.최적개발규모/7.이설도로 및 이주대책/9.재개발사업 추진시 문제점 및 대책/10.관계기관 및 주민 의견수렴」(천만톤) 및 「기계 예비설계/기본계획보고서 및 기타보고서/수리계산서」(천만톤) 항목은 원문 환산계수가 ⑥(시설용량, 100kw 단위)으로 표기되어 있으나 단위가 맞지 않아(해당 항목은 저수용량·천만톤 단위), 본 산정에서는 ⑦(저수용량) 환산계수를 적용했습니다."
      : undefined,
  });

  const factorSheet = wb.addWorksheet(DAM_FACTOR_SHEET);
  const factorSheetResult = excelLib.buildFactorSheet(factorSheet, {
    사업조건,
    적용계수,
    과업별적용: {
      columns: [
        { key: "업무구분", type: "name", header: "업 무 구 분" },
        { key: "환산계수", type: "qty", header: "환산계수" },
        { key: "보정계수", type: "qty", header: "보정계수" },
        { key: "비고", type: "note", header: "비 고" },
        ...damCalc.GRADES.map((g) => ({ key: `기준_${g}`, type: "qty", header: `${g}\n(기준)` })),
        ...damCalc.GRADES.map((g) => ({ key: `최종_${g}`, type: "qty", header: `${g}\n(최종)` })),
      ],
      rows: factorRows,
    },
  });
  if (factorSheetResult.과업별시작행 !== 과업별시작행) {
    throw new Error(`"5.투입인원수 산정"이 참조한 행(${과업별시작행})과 실제 "${DAM_FACTOR_SHEET}" 레이아웃이 어긋났다.`);
  }
  excelLib.embedReferenceImages(wb, factorSheet, {
    buffers: readCriteriaImages("dam", "환산계수_보정계수", input.variant),
    startCol: nextFreeCol(factorSheet), row: 0, width: 420, height: 594,
  });

  excelLib.buildListSheet(wb.addWorksheet("7.경비"), {
    title: "단   가   산   출   서",
    columns: [
      { key: "항목", type: "name", header: "항 목" },
      { key: "산출내역", type: "spec", header: "산 출 내 역", width: 32 },
      { key: "수량", type: "qty", header: "수 량" },
      { key: "단위", type: "unit", header: "단 위" },
      { key: "단가", type: "amount", header: "단 가" },
      { key: "금액", type: "amount", header: "금 액" },
    ],
    rows: buildDirectExpenseRows(직접경비, ["제출도서 인쇄비", "홍보비", "현장조사 경비"]),
    totalColumns: ["금액"],
  });

  const wageTable = await environmentCalc.fetchWageTableRows(admin.firestore());
  const wageSheet = wb.addWorksheet("8.노임단가");
  excelLib.buildListSheet(wageSheet, {
    title: "노   임   단   가",
    columns: [
      { key: "직종명", type: "name", header: "직 종 명", width: 14 },
      ...["기계설비", "전기", "정보통신", "건설", "환경", "원자력", "기타"].map((f) => ({ key: f, type: "amount", header: f, width: 12 })),
    ],
    rows: wageTable,
    totalColumns: [],
  });
  // 표(직종명+7개 분야, H열까지) 바로 옆 I열에 붙인다 — 인쇄 영역도 이 이미지까지 포함하도록
  // L열까지 넓혀뒀다(excelReportLibrary.js의 applyCleanPrintFrame, "8.노임단가" 전용 여유 4칸
  // 참고, 2027-01-02 사용자 보고).
  excelLib.embedReferenceImage(wb, wageSheet, { buffer: readWageNoticeImage(), col: 8, row: 0, width: 480, height: 679 });

  excelLib.buildEngineeringInsuranceSheet(wb.addWorksheet(DAM_INSURANCE_SHEET), { 견적액: 손해공제비기본값 });

  wb.eachSheet((ws) => excelLib.applyCleanPrintFrame(ws));

  return Buffer.from(await wb.xlsx.writeBuffer());
}

// Ⅳ.예정공정표: 4개 variant 전부 Ⅲ의 중구분이 "1.조사/2.계획/3.설계/4.성과품 작성"으로 동일
// (2026-12-28 과업지시서 표준 재작성 때 확인, waterworks와 같은 원본 계열 템플릿).
const DAM_SCHEDULE_CATEGORIES = ["1. 조사", "2. 계획", "3. 설계", "4. 성과품 작성"];
const DAM_SCHEDULE_WEIGHTS = [15, 25, 40, 20];
// 템플릿(4개 variant 전부 동일) secPr 기준 usable width = pagePr.width(59530) - margin.left/right(5400×2) = 48730.
const DAM_USABLE_WIDTH = 48730;
// 2026-12-28(두번째 세션) dam 4개 템플릿을 pipecleaning 셸로 완전 재조립(header.xml 바이트
// 동일화, port/river와 같은 방식)하면서 앵커도 새 스타일 id 체계(paraPr=36, charPr=36, id=2)로 갱신.
async function buildDamDirective({ variant, 용역명, 발주기관명, 과업대상지, 과업기간표시, 과업기간일수, input, 추가요구사항, 문단수정 }) {
  const templatePath = path.join(__dirname, "serviceBlueprint", "dam", "templates", `${variant}.hwpx`);
  const zip = await JSZip.loadAsync(fs.readFileSync(templatePath));
  const sectionNames = Object.keys(zip.files).filter((n) => /^Contents\/section\d+\.xml$/i.test(n));

  const today = new Date().toISOString().slice(0, 10);
  const valueByToken = {
    "용역명": 용역명,
    "날짜": today,
    "발주기관명": 발주기관명,
    "과업대상지": 과업대상지,
    "댐형식": input.댐형식,
    "댐높이": damCalc.formatHeight(input.댐높이),
    "저수용량": `${input.저수용량}천만톤`,
    "과업기간": 과업기간표시,
  };

  let scheduleTableXml = "";
  if (Number.isFinite(과업기간일수) && 과업기간일수 > 0) {
    ({ xml: scheduleTableXml } = scheduleTableLib.buildScheduleTableXml({
      categories: DAM_SCHEDULE_CATEGORIES,
      totalDays: 과업기간일수,
      weights: DAM_SCHEDULE_WEIGHTS,
      usableWidth: DAM_USABLE_WIDTH,
      // header.xml이 pipecleaning 걸로 완전 교체돼 borderFill도 pipecleaning 기본 체계(4=빈칸/
      // 5=채움색)를 그대로 쓴다(과거 61/62는 옛 header.xml 전용이었음, 더 이상 유효하지 않음).
      emptyBorderFillIDRef: "4",
      filledBorderFillIDRef: "5",
      tblBorderFillIDRef: "4",
    }));
  }

  for (const name of sectionNames) {
    let xml = await zip.file(name).async("string");
    xml = applyParagraphEdits(xml, 문단수정);
    xml = applyGenericExtraClauses(xml, 추가요구사항);
    xml = insertAfterParagraphText(xml, "Ⅳ. 예정공정표", scheduleTableXml, { last: true });
    xml = xml.replace(/\{\{([^}]+)\}\}/g, (m, token) => {
      const value = valueByToken[token.trim()];
      return value != null ? escapeXml(value) : m;
    });
    zip.file(name, xml);
  }

  return zip.generateAsync({ type: "nodebuffer" });
}

exports.generateDamDocuments = onCall({ memory: "512MiB", timeoutSeconds: 60 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const data = request.data || {};
  const 용역명 = String(data.용역명 || "").trim();
  const 발주기관명 = String(data.발주기관명 || "").trim();
  const 과업대상지 = String(data.과업대상지 || "").trim();
  const 과업기간일수 = Number(data.과업기간일수);
  if (!용역명 || !발주기관명 || !과업대상지) {
    throw new HttpsError("invalid-argument", "용역명·발주기관명·과업대상지를 모두 입력해주세요.");
  }
  if (!Number.isFinite(과업기간일수) || 과업기간일수 <= 0) {
    throw new HttpsError("invalid-argument", "과업기간(일수)을 올바르게 입력해주세요.");
  }

  const input = assertDamInput(data);
  const { criteriaRows, wageByGrade, criteriaResult, labor, statement, ratiosByItem } = await runDamCalculation(input);
  await consumeGeneration(uid);

  const 과업기간표시 = environmentCalc.formatPeriod(과업기간일수);

  const 추가요구사항 = sanitizeExtraClauses(data.추가요구사항);
  const 문단수정 = sanitizeParagraphEdits(data.문단수정);
  const [xlsxBuf, hwpxBuf] = await Promise.all([
    buildDamExcel({ 용역명, 발주기관명, 과업대상지, 과업기간표시, input, criteriaRows, wageByGrade, criteriaResult, labor, statement, ratiosByItem }),
    buildDamDirective({ 추가요구사항, 문단수정, variant: input.variant, 용역명, 발주기관명, 과업대상지, 과업기간표시, 과업기간일수, input }),
  ]);

  return {
    fileBaseName: 용역명,
    도급예정액: statement.도급예정액,
    statement,
    xlsxBase64: xlsxBuf.toString("base64"),
    hwpxBase64: hwpxBuf.toString("base64"),
  };
});

exports.previewDamDirective = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const data = request.data || {};
  const 용역명 = String(data.용역명 || "").trim();
  const 발주기관명 = String(data.발주기관명 || "").trim();
  const 과업대상지 = String(data.과업대상지 || "").trim();
  const 과업기간일수 = Number(data.과업기간일수);
  if (!용역명 || !발주기관명 || !과업대상지) {
    throw new HttpsError("invalid-argument", "용역명·발주기관명·과업대상지를 모두 입력해주세요.");
  }
  if (!Number.isFinite(과업기간일수) || 과업기간일수 <= 0) {
    throw new HttpsError("invalid-argument", "과업기간(일수)을 올바르게 입력해주세요.");
  }

  const input = assertDamInput(data);
  const 과업기간표시 = environmentCalc.formatPeriod(과업기간일수);

  const 추가요구사항 = sanitizeExtraClauses(data.추가요구사항);
  const 문단수정 = sanitizeParagraphEdits(data.문단수정);
  const hwpxBuf = await buildDamDirective({ 추가요구사항, 문단수정, variant: input.variant, 용역명, 발주기관명, 과업대상지, 과업기간표시, 과업기간일수, input });
  return { previewText: await extractReadableText(hwpxBuf) };
});

// ── 간이공공하수처리시설(기본설계/실시설계/기본및실시설계) 대행비 산정 ─────────────────────
// 「간이공공하수처리시설 설계 표준품셈」(2026년 공표, 산업통상부)을 그대로 코드로 옮긴 것.
// waterworks와 달리 "건설엔지니어링 대가 등에 관한 기준" [별표1]이 아니라 별도 고시 문서지만,
// 구조(단계 3개, 시설용량 단일 축, 공사성격·시설위치특성·처리특성 보정계수)가 거의 같아
// waterworksCalc 패턴을 그대로 따른다.
const SIMPLE_SEWAGE_STAGE_LABELS = {
  basic: "기본설계",
  detail: "실시설계",
  basic_detail: "기본및실시설계",
};
function simpleSewageVariant(단계) {
  return Object.keys(SIMPLE_SEWAGE_STAGE_LABELS).find((k) => SIMPLE_SEWAGE_STAGE_LABELS[k] === 단계);
}

function assertSimpleSewageInput(data) {
  const d = data || {};
  const variant = simpleSewageVariant(d.단계);
  if (!variant) {
    throw new HttpsError("invalid-argument", `단계를 올바르게 선택해주세요. (${Object.values(SIMPLE_SEWAGE_STAGE_LABELS).join("/")})`);
  }
  const num = (v) => Math.max(0, Number(v) || 0);

  const 시설용량 = num(d.시설용량);
  if (시설용량 <= 0) {
    throw new HttpsError("invalid-argument", "시설용량(㎥/일)을 올바르게 입력해주세요.");
  }
  // 기타 인허가 지원(환산계수③)은 실시설계류에만 있는 업무라, 기본설계에선 질문 자체가 없다.
  const 기타인허가지원건수 = variant === "basic" ? 0 : num(d.기타인허가지원건수);

  const { 공사성격, 시설위치특성, 처리특성 } = simpleSewageCalc.CORR_VALUES;
  if (!(d.공사성격 in 공사성격)) {
    throw new HttpsError("invalid-argument", `공사성격을 올바르게 선택해주세요. (${Object.keys(공사성격).join("/")})`);
  }
  if (!(d.시설위치특성 in 시설위치특성)) {
    throw new HttpsError("invalid-argument", `시설위치특성을 올바르게 선택해주세요. (${Object.keys(시설위치특성).join("/")})`);
  }
  if (!(d.처리특성 in 처리특성)) {
    throw new HttpsError("invalid-argument", `처리특성을 올바르게 선택해주세요. (${Object.keys(처리특성).join("/")})`);
  }

  return {
    variant,
    단계: d.단계,
    시설용량,
    기타인허가지원건수,
    공사성격: d.공사성격,
    시설위치특성: d.시설위치특성,
    처리특성: d.처리특성,
    rates: d.rates ? d.rates : {},
    조정항목: sanitizeAdjustments(d.조정항목),
  };
}

async function runSimpleSewageCalculation(input) {
  const db = admin.firestore();
  const [criteriaRows, wageByGrade] = await Promise.all([
    simpleSewageCalc.fetchCriteriaRows(db, input.variant),
    simpleSewageCalc.fetchWageByGrade(db),
  ]);
  let criteriaResult = simpleSewageCalc.computeCriteriaResult(criteriaRows, input.variant, input);
  let adjustmentNotes = [];
  let ratiosByItem = {};
  if (input.조정항목 && input.조정항목.length) {
    const baseLabor = simpleSewageCalc.computeLaborCost(criteriaResult, wageByGrade);
    const applied = applyItemAdjustments(criteriaResult, baseLabor.rows, input.조정항목);
    criteriaResult = applied.criteriaResult;
    adjustmentNotes = applied.notes;
    ratiosByItem = applied.ratiosByItem;
  }
  const labor = simpleSewageCalc.computeLaborCost(criteriaResult, wageByGrade);
  const statement = environmentCalc.computeStatement(labor.직접인건비, input.rates);
  return { criteriaRows, wageByGrade, criteriaResult, labor, statement, adjustmentNotes, ratiosByItem };
}

exports.calculateSimpleSewageFee = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const input = assertSimpleSewageInput(request.data);
  const { criteriaRows, labor, statement, adjustmentNotes } = await runSimpleSewageCalculation(input);

  const technicalRows = labor.rows
    .map((r, i) => ({
      phase: r.phase, 업무구분: r.업무구분, 단위: r.단위, grades: r.grades, 기간: r.기간, 계: r.계,
      정의: criteriaRows[i] && criteriaRows[i].정의,
      조정됨: !!r.조정됨, 조정사유: r.조정사유,
    }))
    .filter((r) => r.계 > 0 || r.조정됨);

  return { technicalRows, 직접인건비: labor.직접인건비, statement, adjustmentNotes };
});

const SIMPLE_SEWAGE_SECTOR_COL = 5; // 노임단가표 "건설" 열
const SIMPLE_SEWAGE_FACTOR_SHEET = "6.보정계수·환산계수 산출";
const SIMPLE_SEWAGE_INSURANCE_SHEET = "9.엔지니어링공제비";

async function buildSimpleSewageExcel({
  용역명, 발주기관명, 과업대상지, 시설용량표시, 과업기간표시,
  input, criteriaRows, wageByGrade, criteriaResult, labor, statement,
  ratiosByItem = {},
}) {
  const ExcelJS = require("exceljs");

  const factorRows = criteriaRows.map((row, i) => {
    const entry = {
      업무구분: `[${row.phase}] ${row.업무구분}`,
      환산계수: criteriaResult[i].환산계수,
      보정계수: criteriaResult[i].보정계수,
      비고: `환산계수 코드${row.환산계수 || "없음"}`,
    };
    simpleSewageCalc.GRADES.forEach((g) => {
      entry[`기준_${g}`] = row.grades[g] || "";
      entry[`최종_${g}`] = criteriaResult[i].grades[g] || "";
    });
    return entry;
  });

  const 사업조건 = [
    { 항목: "단계", 값: SIMPLE_SEWAGE_STAGE_LABELS[input.variant] },
    { 항목: "시설용량", 값: 시설용량표시 },
    { 항목: "기타 인허가 지원", 값: input.기타인허가지원건수 > 0 ? `${input.기타인허가지원건수}건` : "없음" },
  ];
  const corr = simpleSewageCalc.computeCorrectionFactors(input);
  const 적용계수 = [
    { 항목: "보정계수(공사성격)", 값: corr.공사성격, 설명: input.공사성격 },
    { 항목: "보정계수(시설위치특성)", 값: corr.시설위치특성, 설명: input.시설위치특성 },
    { 항목: "보정계수(처리특성)", 값: corr.처리특성, 설명: input.처리특성 },
  ];
  const 과업별시작행 = excelLib.factorSheetTaskStartRow(사업조건.length, 적용계수.length);

  const laborItems = criteriaRows.map((row, i) => ({
    업무구분: `[${row.phase}] ${row.업무구분}`,
    단위: row.단위,
    기간: labor.rows[i].기간 || 1,
    counts: row.grades,
    환산계수: excelLib.formulaCell(`'${SIMPLE_SEWAGE_FACTOR_SHEET}'!B${과업별시작행 + i}`, factorRows[i].환산계수),
    보정계수: adjustedFactorCell(`'${SIMPLE_SEWAGE_FACTOR_SHEET}'!C${과업별시작행 + i}`, factorRows[i].보정계수, ratiosByItem[row.업무구분]),
    조정됨: ratiosByItem[row.업무구분] != null,
  }));
  const { rows: sewageLaborRows, 직접인건비 } = excelLib.buildLaborRows(laborItems, simpleSewageCalc.GRADES, wageByGrade, SIMPLE_SEWAGE_SECTOR_COL, 3, {}, { splitFactors: true });
  const sewageMoneyCol = excelLib.gradeColLetter(simpleSewageCalc.GRADES.length + 4);
  const laborRange = `${sewageMoneyCol}3:${sewageMoneyCol}${2 + laborItems.length}`;

  const { rates } = statement;
  const byType = Object.fromEntries(statement.rows.map((r) => [r.공종, r.금액]));
  const 직접경비 = rates.직접경비;
  const 제경비 = byType["제경비"];
  const 기술료 = byType["기술료"];
  const 소계 = 직접인건비 + 직접경비 + 제경비 + 기술료;
  const 손해공제비기본값 = byType["손해공제비"];
  const 합계 = 소계 + 손해공제비기본값;
  const 부가세 = byType["부가가치세"];
  const 총용역비 = statement.도급예정액;

  const today = new Date();
  const 연도 = `${today.getFullYear()}년`;
  const 작성연월 = `${today.getFullYear()}년 ${today.getMonth() + 1}월`;

  const wb = new ExcelJS.Workbook();

  excelLib.buildCoverPageSheet(wb.addWorksheet("1.설계표지"), { 연도, 용역명, 발주기관명 });

  excelLib.buildSummarySheet(wb.addWorksheet("2.갑지"), {
    용역명,
    작성연월,
    사업위치: 과업대상지,
    사업개요: [`단계 : ${SIMPLE_SEWAGE_STAGE_LABELS[input.variant]}`, `시설용량 : ${시설용량표시}`],
    사업기간: 과업기간표시,
    총용역비: excelLib.formulaCell("'3.총괄'!K22", 총용역비),
    순용역비: excelLib.formulaCell("'3.총괄'!K18", 합계),
    부가가치세: excelLib.formulaCell("'3.총괄'!K20", 부가세),
    발주기관명,
  });

  excelLib.buildOverallSheet(wb.addWorksheet("3.총괄"), {
    용역명,
    rows: [
      { label: "1. 직접인건비", 노무비: excelLib.formulaCell(`SUM('5.투입인원수 산정'!${laborRange})`, 직접인건비), 합계금액: excelLib.formulaCell("F4", 직접인건비) },
      { label: "2. 직접경비", 경비금액: excelLib.formulaCell("'7.경비'!F6", 직접경비), 합계금액: excelLib.formulaCell("J6", 직접경비) },
      { label: "3. 제경비", 합계금액: excelLib.formulaCell("K4*110/100", 제경비), 비고: `직접인건비×${rates.제경비율}%` },
      { label: "4. 기술료", 합계금액: excelLib.formulaCell("(K4+K8)*20/100", 기술료), 비고: `(직접인건비+제경비)×${rates.기술료율}%` },
      { label: "소   계", 합계금액: excelLib.formulaCell("SUM(K4:K10)", 소계), bold: true },
      { label: "5. 손해배상공제료", 합계금액: excelLib.formulaCell(`'${SIMPLE_SEWAGE_INSURANCE_SHEET}'!B5`, 손해공제비기본값), 비고: "엔지니어링공제조합 견적 반영" },
      { label: "6. 절   사", 합계금액: 0, 비고: "미적용(정책 미정)" },
      { label: "합   계", 합계금액: excelLib.formulaCell("SUM(K12:K16)", 합계), bold: true },
      { label: "7. 부가가치세", 합계금액: excelLib.formulaCell("K18*10/100", 부가세), 비고: `합계×${rates.부가세율}%` },
      { label: "총 용 역 비", 합계금액: excelLib.formulaCell("K18+K20", 총용역비), bold: true },
    ],
  });

  const unitPriceItemDefs = criteriaResult.map((row, i) => ({
    품목명: `[${row.phase}] ${row.업무구분}`,
    기간: labor.rows[i].기간 || 1,
    등급별: simpleSewageCalc.GRADES.filter((g) => row.grades[g] > 0).map((g) => ({
      등급: g,
      인원: excelLib.formulaCell(laborSheetCellRefSplit(simpleSewageCalc.GRADES, g, i), row.grades[g]),
    })),
    조정됨: row.조정됨,
  }));
  excelLib.buildUnitPriceListSheet(wb.addWorksheet("4.일위대가"), {
    items: excelLib.buildUnitPriceItems(unitPriceItemDefs, wageByGrade, SIMPLE_SEWAGE_SECTOR_COL),
  });

  const laborSheet = wb.addWorksheet("5.투입인원수 산정");
  excelLib.buildLaborEstimateSheet(laborSheet, { GRADES: simpleSewageCalc.GRADES, rows: sewageLaborRows, splitFactors: true });
  excelLib.embedReferenceImages(wb, laborSheet, {
    buffers: readCriteriaImages("simpleSewage", "투입인원수_산정기준", input.variant),
    startCol: nextFreeCol(laborSheet), row: 0, width: 420, height: 594,
  });

  const factorSheet = wb.addWorksheet(SIMPLE_SEWAGE_FACTOR_SHEET);
  const factorSheetResult = excelLib.buildFactorSheet(factorSheet, {
    사업조건,
    적용계수,
    과업별적용: {
      columns: [
        { key: "업무구분", type: "name", header: "업 무 구 분" },
        { key: "환산계수", type: "qty", header: "환산계수" },
        { key: "보정계수", type: "qty", header: "보정계수" },
        { key: "비고", type: "note", header: "비 고" },
        ...simpleSewageCalc.GRADES.map((g) => ({ key: `기준_${g}`, type: "qty", header: `${g}\n(기준)` })),
        ...simpleSewageCalc.GRADES.map((g) => ({ key: `최종_${g}`, type: "qty", header: `${g}\n(최종)` })),
      ],
      rows: factorRows,
    },
  });
  if (factorSheetResult.과업별시작행 !== 과업별시작행) {
    throw new Error(`"5.투입인원수 산정"이 참조한 행(${과업별시작행})과 실제 "${SIMPLE_SEWAGE_FACTOR_SHEET}" 레이아웃이 어긋났다.`);
  }
  excelLib.embedReferenceImages(wb, factorSheet, {
    buffers: readCriteriaImages("simpleSewage", "환산계수_보정계수", input.variant),
    startCol: nextFreeCol(factorSheet), row: 0, width: 420, height: 594,
  });

  excelLib.buildListSheet(wb.addWorksheet("7.경비"), {
    title: "단   가   산   출   서",
    columns: [
      { key: "항목", type: "name", header: "항 목" },
      { key: "산출내역", type: "spec", header: "산 출 내 역", width: 32 },
      { key: "수량", type: "qty", header: "수 량" },
      { key: "단위", type: "unit", header: "단 위" },
      { key: "단가", type: "amount", header: "단 가" },
      { key: "금액", type: "amount", header: "금 액" },
    ],
    rows: buildDirectExpenseRows(직접경비, ["제출도서 인쇄비", "홍보비", "현장조사 경비"]),
    totalColumns: ["금액"],
  });

  const wageTable = await environmentCalc.fetchWageTableRows(admin.firestore());
  const wageSheet = wb.addWorksheet("8.노임단가");
  excelLib.buildListSheet(wageSheet, {
    title: "노   임   단   가",
    columns: [
      { key: "직종명", type: "name", header: "직 종 명", width: 14 },
      ...["기계설비", "전기", "정보통신", "건설", "환경", "원자력", "기타"].map((f) => ({ key: f, type: "amount", header: f, width: 12 })),
    ],
    rows: wageTable,
    totalColumns: [],
  });
  // 표(직종명+7개 분야, H열까지) 바로 옆 I열에 붙인다 — 인쇄 영역도 이 이미지까지 포함하도록
  // L열까지 넓혀뒀다(excelReportLibrary.js의 applyCleanPrintFrame, "8.노임단가" 전용 여유 4칸
  // 참고, 2027-01-02 사용자 보고).
  excelLib.embedReferenceImage(wb, wageSheet, { buffer: readWageNoticeImage(), col: 8, row: 0, width: 480, height: 679 });

  excelLib.buildEngineeringInsuranceSheet(wb.addWorksheet(SIMPLE_SEWAGE_INSURANCE_SHEET), { 견적액: 손해공제비기본값 });

  wb.eachSheet((ws) => excelLib.applyCleanPrintFrame(ws));

  return Buffer.from(await wb.xlsx.writeBuffer());
}

// Ⅳ.예정공정표: Ⅲ섹션이 이미 쓰는 4개 중구분(조사/기본계획검토/기본설계/성과품작성)을 그대로 쓴다
// — criteria의 세부 업무구분(1.1~5.5 등)은 이 4그룹과 1:1로 안 맞아서(environment/waterworks류와
// 같은 유형의 판단) Ⅲ의 자체 그룹핑을 우선했다. 가중치는 "기본설계"가 실제 작업량 대부분.
const SIMPLE_SEWAGE_SCHEDULE_CATEGORIES_BY_VARIANT = {
  basic: ["1. 조사", "2. 기본계획 검토", "3. 기본설계", "4. 성과품 작성"],
  basic_detail: ["1. 조사", "2. 기본계획 검토 및 기본설계", "3. 실시설계 및 기술협의", "4. 성과품 작성"],
  detail: ["1. 조사", "2. 기본계획 및 기본설계 검토", "3. 실시설계", "4. 성과품 작성"],
};
const SIMPLE_SEWAGE_SCHEDULE_WEIGHTS_BY_VARIANT = {
  basic: [10, 20, 50, 20],
  basic_detail: [10, 15, 55, 20],
  detail: [10, 20, 50, 20],
};
// 템플릿(simpleSewage/templates/*.hwpx) secPr 기준 usable width = pagePr.width(59530) - margin.left/right(5400×2) = 48730.
const SIMPLE_SEWAGE_USABLE_WIDTH = 48730;
// 2026-12-28 pipecleaning 셸로 서식 통일 — header.xml이 pipecleaning 걸로 완전 교체되면서
// Ⅳ 헤더 문단도 환경/댐과 동일한 id=2/paraPr=36/charPr=36 패턴으로 바뀌었다(3개 variant 전부 동일).
async function buildSimpleSewageDirective({ variant, 용역명, 발주기관명, 과업대상지, 시설용량표시, 과업기간표시, 과업기간일수, input, 추가요구사항, 문단수정 }) {
  const templatePath = path.join(__dirname, "serviceBlueprint", "simpleSewage", "templates", `${variant}.hwpx`);
  const zip = await JSZip.loadAsync(fs.readFileSync(templatePath));
  const sectionNames = Object.keys(zip.files).filter((n) => /^Contents\/section\d+\.xml$/i.test(n));

  const today = new Date().toISOString().slice(0, 10);
  const valueByToken = {
    "용역명": 용역명,
    "날짜": today,
    "발주기관명": 발주기관명,
    "과업대상지": 과업대상지,
    "시설용량": 시설용량표시,
    "공사성격": input.공사성격,
    "시설위치특성": input.시설위치특성,
    "처리특성": input.처리특성,
    "과업기간": 과업기간표시,
  };

  const scheduleCategories = SIMPLE_SEWAGE_SCHEDULE_CATEGORIES_BY_VARIANT[variant];
  let scheduleTableXml = "";
  if (scheduleCategories && Number.isFinite(과업기간일수) && 과업기간일수 > 0) {
    ({ xml: scheduleTableXml } = scheduleTableLib.buildScheduleTableXml({
      categories: scheduleCategories,
      totalDays: 과업기간일수,
      weights: SIMPLE_SEWAGE_SCHEDULE_WEIGHTS_BY_VARIANT[variant],
      usableWidth: SIMPLE_SEWAGE_USABLE_WIDTH,
      // header.xml이 pipecleaning 걸로 완전 교체돼 borderFill도 pipecleaning 기본 체계(4=빈칸/
      // 5=채움색)를 그대로 쓴다(과거 61/62는 옛 header.xml 전용이었음, 더 이상 유효하지 않음).
      emptyBorderFillIDRef: "4",
      filledBorderFillIDRef: "5",
      tblBorderFillIDRef: "4",
    }));
  }

  for (const name of sectionNames) {
    let xml = await zip.file(name).async("string");
    xml = applyParagraphEdits(xml, 문단수정);
    xml = applyGenericExtraClauses(xml, 추가요구사항);
    xml = insertAfterParagraphText(xml, "Ⅳ. 예정공정표", scheduleTableXml, { last: true });
    xml = xml.replace(/\{\{([^}]+)\}\}/g, (m, token) => {
      const value = valueByToken[token.trim()];
      return value != null ? escapeXml(value) : m;
    });
    zip.file(name, xml);
  }

  return zip.generateAsync({ type: "nodebuffer" });
}

exports.generateSimpleSewageDocuments = onCall({ memory: "512MiB", timeoutSeconds: 60 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const data = request.data || {};
  const 용역명 = String(data.용역명 || "").trim();
  const 발주기관명 = String(data.발주기관명 || "").trim();
  const 과업대상지 = String(data.과업대상지 || "").trim();
  const 과업기간일수 = Number(data.과업기간일수);
  if (!용역명 || !발주기관명 || !과업대상지) {
    throw new HttpsError("invalid-argument", "용역명·발주기관명·과업대상지를 모두 입력해주세요.");
  }
  if (!Number.isFinite(과업기간일수) || 과업기간일수 <= 0) {
    throw new HttpsError("invalid-argument", "과업기간(일수)을 올바르게 입력해주세요.");
  }

  const input = assertSimpleSewageInput(data);
  const { criteriaRows, wageByGrade, criteriaResult, labor, statement, ratiosByItem } = await runSimpleSewageCalculation(input);
  await consumeGeneration(uid);

  const 시설용량표시 = simpleSewageCalc.formatCapacity(input.시설용량);
  const 과업기간표시 = environmentCalc.formatPeriod(과업기간일수);

  const 추가요구사항 = sanitizeExtraClauses(data.추가요구사항);
  const 문단수정 = sanitizeParagraphEdits(data.문단수정);
  const [xlsxBuf, hwpxBuf] = await Promise.all([
    buildSimpleSewageExcel({ 용역명, 발주기관명, 과업대상지, 시설용량표시, 과업기간표시, input, criteriaRows, wageByGrade, criteriaResult, labor, statement, ratiosByItem }),
    buildSimpleSewageDirective({ 추가요구사항, 문단수정, variant: input.variant, 용역명, 발주기관명, 과업대상지, 시설용량표시, 과업기간표시, 과업기간일수, input }),
  ]);

  return {
    fileBaseName: 용역명,
    도급예정액: statement.도급예정액,
    statement,
    xlsxBase64: xlsxBuf.toString("base64"),
    hwpxBase64: hwpxBuf.toString("base64"),
  };
});

exports.previewSimpleSewageDirective = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const data = request.data || {};
  const 용역명 = String(data.용역명 || "").trim();
  const 발주기관명 = String(data.발주기관명 || "").trim();
  const 과업대상지 = String(data.과업대상지 || "").trim();
  const 과업기간일수 = Number(data.과업기간일수);
  if (!용역명 || !발주기관명 || !과업대상지) {
    throw new HttpsError("invalid-argument", "용역명·발주기관명·과업대상지를 모두 입력해주세요.");
  }
  if (!Number.isFinite(과업기간일수) || 과업기간일수 <= 0) {
    throw new HttpsError("invalid-argument", "과업기간(일수)을 올바르게 입력해주세요.");
  }

  const input = assertSimpleSewageInput(data);
  const 시설용량표시 = simpleSewageCalc.formatCapacity(input.시설용량);
  const 과업기간표시 = environmentCalc.formatPeriod(과업기간일수);

  const 추가요구사항 = sanitizeExtraClauses(data.추가요구사항);
  const 문단수정 = sanitizeParagraphEdits(data.문단수정);
  const hwpxBuf = await buildSimpleSewageDirective({ 추가요구사항, 문단수정,
    variant: input.variant, 용역명, 발주기관명, 과업대상지, 시설용량표시, 과업기간표시, 과업기간일수, input,
  });
  return { previewText: await extractReadableText(hwpxBuf) };
});

async function prepareSimpleSewageItem(rawInput) {
  const input = assertSimpleSewageInput(rawInput);
  const { criteriaRows, wageByGrade, criteriaResult, labor } = await runSimpleSewageCalculation(input);
  const rows = criteriaRows.map((row, i) => ({
    업무구분: `[${criteriaResult[i].phase}] ${criteriaResult[i].업무구분}`,
    단위: row.단위,
    기간: labor.rows[i].기간 || 1,
    기준grades: row.grades,
    grades: criteriaResult[i].grades,
    적용배율: criteriaResult[i].적용배율,
    환산계수: criteriaResult[i].환산계수,
    보정계수: criteriaResult[i].보정계수,
    비고: `환산계수${row.환산계수 || "없음"}`,
  }));
  const corr = simpleSewageCalc.computeCorrectionFactors(input);
  const unitPriceItemDefs = criteriaResult.map((row, i) => ({
    품목명: `[${row.phase}] ${row.업무구분}`,
    기간: labor.rows[i].기간 || 1,
    등급별: simpleSewageCalc.GRADES.filter((g) => row.grades[g] > 0).map((g) => ({ 등급: g, 인원: row.grades[g] })),
    조정됨: row.조정됨,
  }));
  return {
    key: "simpleSewage", label: "간이공공하수처리시설",
    GRADES: simpleSewageCalc.GRADES, SECTOR_COL: SIMPLE_SEWAGE_SECTOR_COL, wageKeyByGrade: {}, wageByGrade,
    rows,
    사업조건: [
      { 항목: "단계", 값: SIMPLE_SEWAGE_STAGE_LABELS[input.variant] },
      { 항목: "시설용량", 값: simpleSewageCalc.formatCapacity(input.시설용량) },
    ],
    적용계수: [
      { 항목: "보정계수(공사성격)", 값: corr.공사성격 },
      { 항목: "보정계수(시설위치특성)", 값: corr.시설위치특성 },
      { 항목: "보정계수(처리특성)", 값: corr.처리특성 },
    ],
    unitPriceItemDefs,
    직접인건비: labor.직접인건비,
    직접경비: (input.rates && input.rates.직접경비) ?? 5000000,
    설명: "강우 시 공공하수처리시설로 유입되는 하수를 신속히 처리해 방류하는 간이공공하수처리시설을 설계하는 용역",
    referenceImages: { basketFolder: "simpleSewage", variant: input.variant },
  };
}

// ── 상수도관망의 누수탐사 대행비 산정 ────────────────────────────────────────────
// 「상수도관망 관리 표준품셈」(2023.01 공표, 산업통상자원부) 제3장을 그대로 코드로 옮긴 것.
// variant 없음(단일 바구니). 입력 축이 19개(소블록개소수/각종 연장·횟수·건수)로 다른 바구니보다
// 많은데, 품셈 원문 자체가 환산계수 코드를 19개(①~⑲)로 나눠 각자 독립된 수량을 요구하기 때문이다.
function assertLeakDetectionInput(data) {
  const d = data || {};
  const num = (v) => Math.max(0, Number(v) || 0);
  const 소블록개소수 = num(d.소블록개소수);
  if (소블록개소수 <= 0) {
    throw new HttpsError("invalid-argument", "대상 소블록 개소수를 올바르게 입력해주세요.");
  }
  return {
    소블록개소수,
    현황조사연장: num(d.현황조사연장),
    유량측정횟수: num(d.유량측정횟수),
    유량분석횟수: num(d.유량분석횟수),
    수압측정횟수: num(d.수압측정횟수),
    수압분석횟수: num(d.수압분석횟수),
    하수관로연장: num(d.하수관로연장),
    급수전개소수: num(d.급수전개소수),
    관로연장: num(d.관로연장),
    관로조사연장: num(d.관로조사연장),
    관로탐사연장: num(d.관로탐사연장),
    누수확인조사건수: num(d.누수확인조사건수),
    누수복구입회건수: num(d.누수복구입회건수),
    누수민원대응건수: num(d.누수민원대응건수),
    대상구간계량기수: num(d.대상구간계량기수),
    rates: d.rates ? d.rates : {},
    조정항목: sanitizeAdjustments(d.조정항목),
  };
}

async function runLeakDetectionCalculation(input) {
  const db = admin.firestore();
  const [criteriaRows, wageByGrade] = await Promise.all([
    leakDetectionCalc.fetchCriteriaRows(db),
    leakDetectionCalc.fetchWageByGrade(db),
  ]);
  let criteriaResult = leakDetectionCalc.computeCriteriaResult(criteriaRows, input);
  let adjustmentNotes = [];
  let ratiosByItem = {};
  if (input.조정항목 && input.조정항목.length) {
    const baseLabor = leakDetectionCalc.computeLaborCost(criteriaResult, wageByGrade);
    const applied = applyItemAdjustments(criteriaResult, baseLabor.rows, input.조정항목);
    criteriaResult = applied.criteriaResult;
    adjustmentNotes = applied.notes;
    ratiosByItem = applied.ratiosByItem;
  }
  const labor = leakDetectionCalc.computeLaborCost(criteriaResult, wageByGrade);
  const statement = environmentCalc.computeStatement(labor.직접인건비, input.rates);
  return { criteriaRows, wageByGrade, criteriaResult, labor, statement, adjustmentNotes, ratiosByItem };
}

exports.calculateLeakDetectionFee = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const input = assertLeakDetectionInput(request.data);
  const { criteriaRows, labor, statement, adjustmentNotes } = await runLeakDetectionCalculation(input);

  const technicalRows = labor.rows
    .map((r, i) => ({
      phase: r.phase, 업무구분: r.업무구분, 단위: r.단위, grades: r.grades, 기간: r.기간, 계: r.계,
      정의: criteriaRows[i] && criteriaRows[i].정의,
      조정됨: !!r.조정됨, 조정사유: r.조정사유,
    }))
    .filter((r) => r.계 > 0 || r.조정됨);

  return { technicalRows, 직접인건비: labor.직접인건비, statement, adjustmentNotes };
});

const LEAK_DETECTION_SECTOR_COL = 5;
const LEAK_DETECTION_FACTOR_SHEET = "6.보정계수·환산계수 산출";
const LEAK_DETECTION_INSURANCE_SHEET = "9.엔지니어링공제비";

async function buildLeakDetectionExcel({
  용역명, 발주기관명, 과업대상지, 과업기간표시,
  input, criteriaRows, wageByGrade, criteriaResult, labor, statement,
  ratiosByItem = {},
}) {
  const ExcelJS = require("exceljs");

  const factorRows = criteriaRows.map((row, i) => {
    const entry = {
      업무구분: `[${row.phase}] ${row.업무구분}`,
      환산계수: criteriaResult[i].환산계수,
      보정계수: criteriaResult[i].보정계수,
      비고: `환산계수 코드${row.환산계수 || "없음"}`,
    };
    leakDetectionCalc.GRADES.forEach((g) => {
      entry[`기준_${g}`] = row.grades[g] || "";
      entry[`최종_${g}`] = criteriaResult[i].grades[g] || "";
    });
    return entry;
  });

  const corr = leakDetectionCalc.computeCorrectionFactors(input);
  const 사업조건 = [
    { 항목: "대상 소블록 개소수", 값: `${input.소블록개소수}개소` },
    { 항목: "현황조사 연장", 값: `${input.현황조사연장}km` },
    { 항목: "대상구간 계량기 수", 값: `${input.대상구간계량기수}개소` },
    { 항목: "단위연장당 계량기수", 값: corr.단위연장당계량기수 },
  ];
  const 적용계수 = [
    { 항목: "보정계수(복잡도)", 값: corr.복잡도 },
    { 항목: "보정계수(밀집도)", 값: corr.밀집도 },
  ];
  const 과업별시작행 = excelLib.factorSheetTaskStartRow(사업조건.length, 적용계수.length);

  const laborItems = criteriaRows.map((row, i) => ({
    업무구분: `[${row.phase}] ${row.업무구분}`,
    단위: row.단위,
    기간: labor.rows[i].기간 || 1,
    counts: row.grades,
    환산계수: excelLib.formulaCell(`'${LEAK_DETECTION_FACTOR_SHEET}'!B${과업별시작행 + i}`, factorRows[i].환산계수),
    보정계수: adjustedFactorCell(`'${LEAK_DETECTION_FACTOR_SHEET}'!C${과업별시작행 + i}`, factorRows[i].보정계수, ratiosByItem[row.업무구분]),
    조정됨: ratiosByItem[row.업무구분] != null,
  }));
  const { rows: leakLaborRows, 직접인건비 } = excelLib.buildLaborRows(laborItems, leakDetectionCalc.GRADES, wageByGrade, LEAK_DETECTION_SECTOR_COL, 3, {}, { splitFactors: true });
  const leakMoneyCol = excelLib.gradeColLetter(leakDetectionCalc.GRADES.length + 4);
  const laborRange = `${leakMoneyCol}3:${leakMoneyCol}${2 + laborItems.length}`;

  const { rates } = statement;
  const byType = Object.fromEntries(statement.rows.map((r) => [r.공종, r.금액]));
  const 직접경비 = rates.직접경비;
  const 제경비 = byType["제경비"];
  const 기술료 = byType["기술료"];
  const 소계 = 직접인건비 + 직접경비 + 제경비 + 기술료;
  const 손해공제비기본값 = byType["손해공제비"];
  const 합계 = 소계 + 손해공제비기본값;
  const 부가세 = byType["부가가치세"];
  const 총용역비 = statement.도급예정액;

  const today = new Date();
  const 연도 = `${today.getFullYear()}년`;
  const 작성연월 = `${today.getFullYear()}년 ${today.getMonth() + 1}월`;

  const wb = new ExcelJS.Workbook();

  excelLib.buildCoverPageSheet(wb.addWorksheet("1.설계표지"), { 연도, 용역명, 발주기관명 });

  excelLib.buildSummarySheet(wb.addWorksheet("2.갑지"), {
    용역명,
    작성연월,
    사업위치: 과업대상지,
    사업개요: [`대상 소블록 ${input.소블록개소수}개소`],
    사업기간: 과업기간표시,
    총용역비: excelLib.formulaCell("'3.총괄'!K22", 총용역비),
    순용역비: excelLib.formulaCell("'3.총괄'!K18", 합계),
    부가가치세: excelLib.formulaCell("'3.총괄'!K20", 부가세),
    발주기관명,
  });

  excelLib.buildOverallSheet(wb.addWorksheet("3.총괄"), {
    용역명,
    rows: [
      { label: "1. 직접인건비", 노무비: excelLib.formulaCell(`SUM('5.투입인원수 산정'!${laborRange})`, 직접인건비), 합계금액: excelLib.formulaCell("F4", 직접인건비) },
      { label: "2. 직접경비", 경비금액: excelLib.formulaCell("'7.경비'!F6", 직접경비), 합계금액: excelLib.formulaCell("J6", 직접경비) },
      { label: "3. 제경비", 합계금액: excelLib.formulaCell("K4*110/100", 제경비), 비고: `직접인건비×${rates.제경비율}%` },
      { label: "4. 기술료", 합계금액: excelLib.formulaCell("(K4+K8)*20/100", 기술료), 비고: `(직접인건비+제경비)×${rates.기술료율}%` },
      { label: "소   계", 합계금액: excelLib.formulaCell("SUM(K4:K10)", 소계), bold: true },
      { label: "5. 손해배상공제료", 합계금액: excelLib.formulaCell(`'${LEAK_DETECTION_INSURANCE_SHEET}'!B5`, 손해공제비기본값), 비고: "엔지니어링공제조합 견적 반영" },
      { label: "6. 절   사", 합계금액: 0, 비고: "미적용(정책 미정)" },
      { label: "합   계", 합계금액: excelLib.formulaCell("SUM(K12:K16)", 합계), bold: true },
      { label: "7. 부가가치세", 합계금액: excelLib.formulaCell("K18*10/100", 부가세), 비고: `합계×${rates.부가세율}%` },
      { label: "총 용 역 비", 합계금액: excelLib.formulaCell("K18+K20", 총용역비), bold: true },
    ],
  });

  const unitPriceItemDefs = criteriaResult.map((row, i) => ({
    품목명: `[${row.phase}] ${row.업무구분}`,
    기간: labor.rows[i].기간 || 1,
    등급별: leakDetectionCalc.GRADES.filter((g) => row.grades[g] > 0).map((g) => ({
      등급: g,
      인원: excelLib.formulaCell(laborSheetCellRefSplit(leakDetectionCalc.GRADES, g, i), row.grades[g]),
    })),
    조정됨: row.조정됨,
  }));
  excelLib.buildUnitPriceListSheet(wb.addWorksheet("4.일위대가"), {
    items: excelLib.buildUnitPriceItems(unitPriceItemDefs, wageByGrade, LEAK_DETECTION_SECTOR_COL),
  });

  const laborSheet = wb.addWorksheet("5.투입인원수 산정");
  excelLib.buildLaborEstimateSheet(laborSheet, { GRADES: leakDetectionCalc.GRADES, rows: leakLaborRows, splitFactors: true });
  excelLib.embedReferenceImages(wb, laborSheet, {
    buffers: readCriteriaImages("leakDetection", "투입인원수_산정기준"),
    startCol: nextFreeCol(laborSheet), row: 0, width: 420, height: 594,
  });

  const factorSheet = wb.addWorksheet(LEAK_DETECTION_FACTOR_SHEET);
  const factorSheetResult = excelLib.buildFactorSheet(factorSheet, {
    사업조건,
    적용계수,
    과업별적용: {
      columns: [
        { key: "업무구분", type: "name", header: "업 무 구 분" },
        { key: "환산계수", type: "qty", header: "환산계수" },
        { key: "보정계수", type: "qty", header: "보정계수" },
        { key: "비고", type: "note", header: "비 고" },
        ...leakDetectionCalc.GRADES.map((g) => ({ key: `기준_${g}`, type: "qty", header: `${g}\n(기준)` })),
        ...leakDetectionCalc.GRADES.map((g) => ({ key: `최종_${g}`, type: "qty", header: `${g}\n(최종)` })),
      ],
      rows: factorRows,
    },
  });
  if (factorSheetResult.과업별시작행 !== 과업별시작행) {
    throw new Error(`"5.투입인원수 산정"이 참조한 행(${과업별시작행})과 실제 "${LEAK_DETECTION_FACTOR_SHEET}" 레이아웃이 어긋났다.`);
  }
  excelLib.embedReferenceImages(wb, factorSheet, {
    buffers: readCriteriaImages("leakDetection", "환산계수_보정계수"),
    startCol: nextFreeCol(factorSheet), row: 0, width: 420, height: 594,
  });

  excelLib.buildListSheet(wb.addWorksheet("7.경비"), {
    title: "단   가   산   출   서",
    columns: [
      { key: "항목", type: "name", header: "항 목" },
      { key: "산출내역", type: "spec", header: "산 출 내 역", width: 32 },
      { key: "수량", type: "qty", header: "수 량" },
      { key: "단위", type: "unit", header: "단 위" },
      { key: "단가", type: "amount", header: "단 가" },
      { key: "금액", type: "amount", header: "금 액" },
    ],
    rows: buildDirectExpenseRows(직접경비, ["제출도서 인쇄비", "홍보비", "현장조사 경비"]),
    totalColumns: ["금액"],
  });

  const wageTable = await environmentCalc.fetchWageTableRows(admin.firestore());
  const wageSheet = wb.addWorksheet("8.노임단가");
  excelLib.buildListSheet(wageSheet, {
    title: "노   임   단   가",
    columns: [
      { key: "직종명", type: "name", header: "직 종 명", width: 14 },
      ...["기계설비", "전기", "정보통신", "건설", "환경", "원자력", "기타"].map((f) => ({ key: f, type: "amount", header: f, width: 12 })),
    ],
    rows: wageTable,
    totalColumns: [],
  });
  // 표(직종명+7개 분야, H열까지) 바로 옆 I열에 붙인다 — 인쇄 영역도 이 이미지까지 포함하도록
  // L열까지 넓혀뒀다(excelReportLibrary.js의 applyCleanPrintFrame, "8.노임단가" 전용 여유 4칸
  // 참고, 2027-01-02 사용자 보고).
  excelLib.embedReferenceImage(wb, wageSheet, { buffer: readWageNoticeImage(), col: 8, row: 0, width: 480, height: 679 });

  excelLib.buildEngineeringInsuranceSheet(wb.addWorksheet(LEAK_DETECTION_INSURANCE_SHEET), { 견적액: 손해공제비기본값 });

  wb.eachSheet((ws) => excelLib.applyCleanPrintFrame(ws));

  return Buffer.from(await wb.xlsx.writeBuffer());
}

const LEAK_DETECTION_SCHEDULE_CATEGORIES = ["1. 작업준비 및 계획", "2. 유량 및 수압분석", "3. 블록 고립 확인", "4. 누수탐사", "5. 보고서 작성"];
const LEAK_DETECTION_SCHEDULE_WEIGHTS = [10, 25, 20, 35, 10];
const VALVE_INSPECTION_SCHEDULE_CATEGORIES = ["1. 상태점검", "2. 분해점검", "3. 성과품 작성"];
const VALVE_INSPECTION_SCHEDULE_WEIGHTS = [45, 45, 10];
const NETWORK_MAPPING_SCHEDULE_CATEGORIES = ["1. 작업준비 및 계획", "2. 조사 및 탐사", "3. 관망도 작성"];
const NETWORK_MAPPING_SCHEDULE_WEIGHTS = [15, 55, 30];
const BLOCK_SYSTEM_PLANNING_SCHEDULE_CATEGORIES = ["1. 작업준비 및 계획", "2. 블록구축 현장조사", "3. 블록시스템 구축 기본계획 수립"];
const BLOCK_SYSTEM_PLANNING_SCHEDULE_WEIGHTS = [10, 45, 45];
const TREATMENT_FACILITY_SCHEDULE_CATEGORIES_BY_VARIANT = {
  basic: ["1. 조사", "2. 기본계획 검토", "3. 기본설계", "4. 기술협의", "5. 성과품 작성"],
  basic_detail: ["1. 조사", "2. 기본계획 검토", "3. 기본설계", "4. 실시설계", "5. 기술협의", "6. 성과품 작성"],
  detail: ["1. 조사", "2. 기본계획 및 기본설계 검토", "3. 실시설계", "4. 기술협의", "5. 성과품 작성"],
};
const TREATMENT_FACILITY_SCHEDULE_WEIGHTS_BY_VARIANT = {
  basic: [10, 20, 40, 15, 15],
  basic_detail: [8, 15, 25, 30, 12, 10],
  detail: [10, 20, 45, 15, 10],
};
const LEAKFAMILY_USABLE_WIDTH = 43200;
async function buildLeakDetectionDirective({ 용역명, 발주기관명, 과업대상지, 과업기간표시, 과업기간일수, input, 추가요구사항, 문단수정 }) {
  const templatePath = path.join(__dirname, "serviceBlueprint", "leakDetection", "templates", "directive.hwpx");
  const zip = await JSZip.loadAsync(fs.readFileSync(templatePath));
  const sectionNames = Object.keys(zip.files).filter((n) => /^Contents\/section\d+\.xml$/i.test(n));

  const today = new Date().toISOString().slice(0, 10);
  const valueByToken = {
    "용역명": 용역명,
    "날짜": today,
    "발주기관명": 발주기관명,
    "과업대상지": 과업대상지,
    "소블록개소수": String(input.소블록개소수),
    "과업기간": 과업기간표시,
  };

  
  let scheduleTableXml = "";
  if (Number.isFinite(과업기간일수) && 과업기간일수 > 0) {
    ({ xml: scheduleTableXml } = scheduleTableLib.buildScheduleTableXml({
      categories: LEAK_DETECTION_SCHEDULE_CATEGORIES,
      totalDays: 과업기간일수,
      weights: LEAK_DETECTION_SCHEDULE_WEIGHTS,
      usableWidth: LEAKFAMILY_USABLE_WIDTH,
      emptyBorderFillIDRef: "4",
      filledBorderFillIDRef: "5",
      tblBorderFillIDRef: "4",
    }));
  }

  for (const name of sectionNames) {
    let xml = await zip.file(name).async("string");
    xml = applyParagraphEdits(xml, 문단수정);
    xml = applyGenericExtraClauses(xml, 추가요구사항);
    xml = insertAfterParagraphText(xml, "Ⅳ. 예정공정표", scheduleTableXml, { last: true });
    xml = xml.replace(/\{\{([^}]+)\}\}/g, (m, token) => {
      const value = valueByToken[token.trim()];
      return value != null ? escapeXml(value) : m;
    });
    zip.file(name, xml);
  }

  return zip.generateAsync({ type: "nodebuffer" });
}

exports.generateLeakDetectionDocuments = onCall({ memory: "512MiB", timeoutSeconds: 60 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const data = request.data || {};
  const 용역명 = String(data.용역명 || "").trim();
  const 발주기관명 = String(data.발주기관명 || "").trim();
  const 과업대상지 = String(data.과업대상지 || "").trim();
  const 과업기간일수 = Number(data.과업기간일수);
  if (!용역명 || !발주기관명 || !과업대상지) {
    throw new HttpsError("invalid-argument", "용역명·발주기관명·과업대상지를 모두 입력해주세요.");
  }
  if (!Number.isFinite(과업기간일수) || 과업기간일수 <= 0) {
    throw new HttpsError("invalid-argument", "과업기간(일수)을 올바르게 입력해주세요.");
  }

  const input = assertLeakDetectionInput(data);
  const { criteriaRows, wageByGrade, criteriaResult, labor, statement, ratiosByItem } = await runLeakDetectionCalculation(input);
  await consumeGeneration(uid);

  const 과업기간표시 = environmentCalc.formatPeriod(과업기간일수);

  const 추가요구사항 = sanitizeExtraClauses(data.추가요구사항);
  const 문단수정 = sanitizeParagraphEdits(data.문단수정);
  const [xlsxBuf, hwpxBuf] = await Promise.all([
    buildLeakDetectionExcel({ 용역명, 발주기관명, 과업대상지, 과업기간표시, input, criteriaRows, wageByGrade, criteriaResult, labor, statement, ratiosByItem }),
    buildLeakDetectionDirective({ 추가요구사항, 문단수정, 용역명, 발주기관명, 과업대상지, 과업기간표시, 과업기간일수, input }),
  ]);

  return {
    fileBaseName: 용역명,
    도급예정액: statement.도급예정액,
    statement,
    xlsxBase64: xlsxBuf.toString("base64"),
    hwpxBase64: hwpxBuf.toString("base64"),
  };
});

exports.previewLeakDetectionDirective = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const data = request.data || {};
  const 용역명 = String(data.용역명 || "").trim();
  const 발주기관명 = String(data.발주기관명 || "").trim();
  const 과업대상지 = String(data.과업대상지 || "").trim();
  const 과업기간일수 = Number(data.과업기간일수);
  if (!용역명 || !발주기관명 || !과업대상지) {
    throw new HttpsError("invalid-argument", "용역명·발주기관명·과업대상지를 모두 입력해주세요.");
  }
  if (!Number.isFinite(과업기간일수) || 과업기간일수 <= 0) {
    throw new HttpsError("invalid-argument", "과업기간(일수)을 올바르게 입력해주세요.");
  }

  const input = assertLeakDetectionInput(data);
  const 과업기간표시 = environmentCalc.formatPeriod(과업기간일수);

  const 추가요구사항 = sanitizeExtraClauses(data.추가요구사항);
  const 문단수정 = sanitizeParagraphEdits(data.문단수정);
  const hwpxBuf = await buildLeakDetectionDirective({ 추가요구사항, 문단수정, 용역명, 발주기관명, 과업대상지, 과업기간표시, 과업기간일수, input });
  return { previewText: await extractReadableText(hwpxBuf) };
});

async function prepareLeakDetectionItem(rawInput) {
  const input = assertLeakDetectionInput(rawInput);
  const { criteriaRows, wageByGrade, criteriaResult, labor } = await runLeakDetectionCalculation(input);
  const rows = criteriaRows.map((row, i) => ({
    업무구분: `[${criteriaResult[i].phase}] ${criteriaResult[i].업무구분}`,
    단위: row.단위,
    기간: labor.rows[i].기간 || 1,
    기준grades: row.grades,
    grades: criteriaResult[i].grades,
    적용배율: criteriaResult[i].적용배율,
    환산계수: criteriaResult[i].환산계수,
    보정계수: criteriaResult[i].보정계수,
    비고: `환산계수${row.환산계수 || "없음"}`,
  }));
  const corr = leakDetectionCalc.computeCorrectionFactors(input);
  const unitPriceItemDefs = criteriaResult.map((row, i) => ({
    품목명: `[${row.phase}] ${row.업무구분}`,
    기간: labor.rows[i].기간 || 1,
    등급별: leakDetectionCalc.GRADES.filter((g) => row.grades[g] > 0).map((g) => ({ 등급: g, 인원: row.grades[g] })),
    조정됨: row.조정됨,
  }));
  return {
    key: "leakDetection", label: "상수도관망 누수탐사",
    GRADES: leakDetectionCalc.GRADES, SECTOR_COL: LEAK_DETECTION_SECTOR_COL, wageKeyByGrade: {}, wageByGrade,
    rows,
    사업조건: [
      { 항목: "대상 소블록 개소수", 값: `${input.소블록개소수}개소` },
    ],
    적용계수: [
      { 항목: "보정계수(복잡도)", 값: corr.복잡도 },
      { 항목: "보정계수(밀집도)", 값: corr.밀집도 },
    ],
    unitPriceItemDefs,
    직접인건비: labor.직접인건비,
    직접경비: (input.rates && input.rates.직접경비) ?? 5000000,
    설명: "유량 및 수압분석을 통해 유수율과 블록 적정고립 여부를 파악하고 누수량이 많은 블록의 우선순위를 선정해 누수를 탐사하는 용역",
    referenceImages: { basketFolder: "leakDetection", variant: null },
  };
}

// ── 상수도관망시설의 점검·정비 대행비 산정 ───────────────────────────────────────
// 「상수도관망 관리 표준품셈」제4장을 그대로 코드로 옮긴 것. variant 없음. 환산계수 ①~⑳ 전부
// 해당 시설물 개소수(또는 관로연장)를 그대로 쓰는 선형식이라 보정계수가 전혀 없다(원문 자체에
// 보정계수 열 없음). 입력 축이 19개(시설물 종류·관경구간별 개소수)로 전 바구니 중 가장 많다.
const VALVE_INSPECTION_FIELDS = Object.values(valveInspectionCalc.CODE_FIELD);

function assertValveInspectionInput(data) {
  const d = data || {};
  const num = (v) => Math.max(0, Number(v) || 0);
  const input = { rates: d.rates ? d.rates : {}, 조정항목: sanitizeAdjustments(d.조정항목) };
  let hasAny = false;
  VALVE_INSPECTION_FIELDS.forEach((field) => {
    const v = num(d[field]);
    input[field] = v;
    if (v > 0) hasAny = true;
  });
  if (!hasAny) {
    throw new HttpsError("invalid-argument", "점검·정비 대상 시설물(관로 연장 또는 밸브·밸브실 개소수)을 하나 이상 입력해주세요.");
  }
  return input;
}

async function runValveInspectionCalculation(input) {
  const db = admin.firestore();
  const [criteriaRows, wageByGrade] = await Promise.all([
    valveInspectionCalc.fetchCriteriaRows(db),
    valveInspectionCalc.fetchWageByGrade(db),
  ]);
  let criteriaResult = valveInspectionCalc.computeCriteriaResult(criteriaRows, input);
  let adjustmentNotes = [];
  let ratiosByItem = {};
  if (input.조정항목 && input.조정항목.length) {
    const baseLabor = valveInspectionCalc.computeLaborCost(criteriaResult, wageByGrade);
    const applied = applyItemAdjustments(criteriaResult, baseLabor.rows, input.조정항목);
    criteriaResult = applied.criteriaResult;
    adjustmentNotes = applied.notes;
    ratiosByItem = applied.ratiosByItem;
  }
  const labor = valveInspectionCalc.computeLaborCost(criteriaResult, wageByGrade);
  const statement = environmentCalc.computeStatement(labor.직접인건비, input.rates);
  return { criteriaRows, wageByGrade, criteriaResult, labor, statement, adjustmentNotes, ratiosByItem };
}

exports.calculateValveInspectionFee = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const input = assertValveInspectionInput(request.data);
  const { criteriaRows, labor, statement, adjustmentNotes } = await runValveInspectionCalculation(input);

  const technicalRows = labor.rows
    .map((r, i) => ({
      phase: r.phase, 업무구분: r.업무구분, 단위: r.단위, grades: r.grades, 기간: r.기간, 계: r.계,
      정의: criteriaRows[i] && criteriaRows[i].정의,
      조정됨: !!r.조정됨, 조정사유: r.조정사유,
    }))
    .filter((r) => r.계 > 0 || r.조정됨);

  return { technicalRows, 직접인건비: labor.직접인건비, statement, adjustmentNotes };
});

const VALVE_INSPECTION_SECTOR_COL = 5;
const VALVE_INSPECTION_FACTOR_SHEET = "6.보정계수·환산계수 산출";
const VALVE_INSPECTION_INSURANCE_SHEET = "9.엔지니어링공제비";

async function buildValveInspectionExcel({
  용역명, 발주기관명, 과업대상지, 과업기간표시,
  input, criteriaRows, wageByGrade, criteriaResult, labor, statement,
  ratiosByItem = {},
}) {
  const ExcelJS = require("exceljs");

  const factorRows = criteriaRows.map((row, i) => {
    const entry = {
      업무구분: `[${row.phase}] ${row.업무구분}`,
      환산계수: criteriaResult[i].환산계수,
      보정계수: criteriaResult[i].보정계수,
      비고: `환산계수 코드${row.환산계수 || "없음"}`,
    };
    valveInspectionCalc.GRADES.forEach((g) => {
      entry[`기준_${g}`] = row.grades[g] || "";
      entry[`최종_${g}`] = criteriaResult[i].grades[g] || "";
    });
    return entry;
  });

  const 사업조건 = VALVE_INSPECTION_FIELDS
    .filter((f) => input[f] > 0)
    .map((f) => ({ 항목: f, 값: input[f] }));
  const 적용계수 = []; // 이 바구니는 보정계수가 없음(원문에 보정계수 열 자체가 없음)
  const 과업별시작행 = excelLib.factorSheetTaskStartRow(사업조건.length, 적용계수.length);

  const laborItems = criteriaRows.map((row, i) => ({
    업무구분: `[${row.phase}] ${row.업무구분}`,
    단위: row.단위,
    기간: labor.rows[i].기간 || 1,
    counts: row.grades,
    환산계수: excelLib.formulaCell(`'${VALVE_INSPECTION_FACTOR_SHEET}'!B${과업별시작행 + i}`, factorRows[i].환산계수),
    보정계수: adjustedFactorCell(`'${VALVE_INSPECTION_FACTOR_SHEET}'!C${과업별시작행 + i}`, factorRows[i].보정계수, ratiosByItem[row.업무구분]),
    조정됨: ratiosByItem[row.업무구분] != null,
  }));
  const { rows: valveLaborRows, 직접인건비 } = excelLib.buildLaborRows(laborItems, valveInspectionCalc.GRADES, wageByGrade, VALVE_INSPECTION_SECTOR_COL, 3, {}, { splitFactors: true });
  const valveMoneyCol = excelLib.gradeColLetter(valveInspectionCalc.GRADES.length + 4);
  const laborRange = `${valveMoneyCol}3:${valveMoneyCol}${2 + laborItems.length}`;

  const { rates } = statement;
  const byType = Object.fromEntries(statement.rows.map((r) => [r.공종, r.금액]));
  const 직접경비 = rates.직접경비;
  const 제경비 = byType["제경비"];
  const 기술료 = byType["기술료"];
  const 소계 = 직접인건비 + 직접경비 + 제경비 + 기술료;
  const 손해공제비기본값 = byType["손해공제비"];
  const 합계 = 소계 + 손해공제비기본값;
  const 부가세 = byType["부가가치세"];
  const 총용역비 = statement.도급예정액;

  const today = new Date();
  const 연도 = `${today.getFullYear()}년`;
  const 작성연월 = `${today.getFullYear()}년 ${today.getMonth() + 1}월`;

  const wb = new ExcelJS.Workbook();

  excelLib.buildCoverPageSheet(wb.addWorksheet("1.설계표지"), { 연도, 용역명, 발주기관명 });

  excelLib.buildSummarySheet(wb.addWorksheet("2.갑지"), {
    용역명,
    작성연월,
    사업위치: 과업대상지,
    사업개요: ["상수도관망시설 점검·정비(세부내역 7.경비·산출내역서 참조)"],
    사업기간: 과업기간표시,
    총용역비: excelLib.formulaCell("'3.총괄'!K22", 총용역비),
    순용역비: excelLib.formulaCell("'3.총괄'!K18", 합계),
    부가가치세: excelLib.formulaCell("'3.총괄'!K20", 부가세),
    발주기관명,
  });

  excelLib.buildOverallSheet(wb.addWorksheet("3.총괄"), {
    용역명,
    rows: [
      { label: "1. 직접인건비", 노무비: excelLib.formulaCell(`SUM('5.투입인원수 산정'!${laborRange})`, 직접인건비), 합계금액: excelLib.formulaCell("F4", 직접인건비) },
      { label: "2. 직접경비", 경비금액: excelLib.formulaCell("'7.경비'!F6", 직접경비), 합계금액: excelLib.formulaCell("J6", 직접경비) },
      { label: "3. 제경비", 합계금액: excelLib.formulaCell("K4*110/100", 제경비), 비고: `직접인건비×${rates.제경비율}%` },
      { label: "4. 기술료", 합계금액: excelLib.formulaCell("(K4+K8)*20/100", 기술료), 비고: `(직접인건비+제경비)×${rates.기술료율}%` },
      { label: "소   계", 합계금액: excelLib.formulaCell("SUM(K4:K10)", 소계), bold: true },
      { label: "5. 손해배상공제료", 합계금액: excelLib.formulaCell(`'${VALVE_INSPECTION_INSURANCE_SHEET}'!B5`, 손해공제비기본값), 비고: "엔지니어링공제조합 견적 반영" },
      { label: "6. 절   사", 합계금액: 0, 비고: "미적용(정책 미정)" },
      { label: "합   계", 합계금액: excelLib.formulaCell("SUM(K12:K16)", 합계), bold: true },
      { label: "7. 부가가치세", 합계금액: excelLib.formulaCell("K18*10/100", 부가세), 비고: `합계×${rates.부가세율}%` },
      { label: "총 용 역 비", 합계금액: excelLib.formulaCell("K18+K20", 총용역비), bold: true },
    ],
  });

  const unitPriceItemDefs = criteriaResult.map((row, i) => ({
    품목명: `[${row.phase}] ${row.업무구분}`,
    기간: labor.rows[i].기간 || 1,
    등급별: valveInspectionCalc.GRADES.filter((g) => row.grades[g] > 0).map((g) => ({
      등급: g,
      인원: excelLib.formulaCell(laborSheetCellRefSplit(valveInspectionCalc.GRADES, g, i), row.grades[g]),
    })),
    조정됨: row.조정됨,
  }));
  excelLib.buildUnitPriceListSheet(wb.addWorksheet("4.일위대가"), {
    items: excelLib.buildUnitPriceItems(unitPriceItemDefs, wageByGrade, VALVE_INSPECTION_SECTOR_COL),
  });

  const laborSheet = wb.addWorksheet("5.투입인원수 산정");
  excelLib.buildLaborEstimateSheet(laborSheet, { GRADES: valveInspectionCalc.GRADES, rows: valveLaborRows, splitFactors: true });
  excelLib.embedReferenceImages(wb, laborSheet, {
    buffers: readCriteriaImages("valveInspection", "투입인원수_산정기준"),
    startCol: nextFreeCol(laborSheet), row: 0, width: 420, height: 594,
  });

  const factorSheet = wb.addWorksheet(VALVE_INSPECTION_FACTOR_SHEET);
  const factorSheetResult = excelLib.buildFactorSheet(factorSheet, {
    사업조건,
    적용계수,
    과업별적용: {
      columns: [
        { key: "업무구분", type: "name", header: "업 무 구 분" },
        { key: "환산계수", type: "qty", header: "환산계수" },
        { key: "보정계수", type: "qty", header: "보정계수" },
        { key: "비고", type: "note", header: "비 고" },
        ...valveInspectionCalc.GRADES.map((g) => ({ key: `기준_${g}`, type: "qty", header: `${g}\n(기준)` })),
        ...valveInspectionCalc.GRADES.map((g) => ({ key: `최종_${g}`, type: "qty", header: `${g}\n(최종)` })),
      ],
      rows: factorRows,
    },
  });
  if (factorSheetResult.과업별시작행 !== 과업별시작행) {
    throw new Error(`"5.투입인원수 산정"이 참조한 행(${과업별시작행})과 실제 "${VALVE_INSPECTION_FACTOR_SHEET}" 레이아웃이 어긋났다.`);
  }
  excelLib.embedReferenceImages(wb, factorSheet, {
    buffers: readCriteriaImages("valveInspection", "환산계수_보정계수"),
    startCol: nextFreeCol(factorSheet), row: 0, width: 420, height: 594,
  });

  excelLib.buildListSheet(wb.addWorksheet("7.경비"), {
    title: "단   가   산   출   서",
    columns: [
      { key: "항목", type: "name", header: "항 목" },
      { key: "산출내역", type: "spec", header: "산 출 내 역", width: 32 },
      { key: "수량", type: "qty", header: "수 량" },
      { key: "단위", type: "unit", header: "단 위" },
      { key: "단가", type: "amount", header: "단 가" },
      { key: "금액", type: "amount", header: "금 액" },
    ],
    rows: buildDirectExpenseRows(직접경비, ["제출도서 인쇄비", "경상정비·소모성 자재비", "현장조사 경비"]),
    totalColumns: ["금액"],
  });

  const wageTable = await environmentCalc.fetchWageTableRows(admin.firestore());
  const wageSheet = wb.addWorksheet("8.노임단가");
  excelLib.buildListSheet(wageSheet, {
    title: "노   임   단   가",
    columns: [
      { key: "직종명", type: "name", header: "직 종 명", width: 14 },
      ...["기계설비", "전기", "정보통신", "건설", "환경", "원자력", "기타"].map((f) => ({ key: f, type: "amount", header: f, width: 12 })),
    ],
    rows: wageTable,
    totalColumns: [],
  });
  // 표(직종명+7개 분야, H열까지) 바로 옆 I열에 붙인다 — 인쇄 영역도 이 이미지까지 포함하도록
  // L열까지 넓혀뒀다(excelReportLibrary.js의 applyCleanPrintFrame, "8.노임단가" 전용 여유 4칸
  // 참고, 2027-01-02 사용자 보고).
  excelLib.embedReferenceImage(wb, wageSheet, { buffer: readWageNoticeImage(), col: 8, row: 0, width: 480, height: 679 });

  excelLib.buildEngineeringInsuranceSheet(wb.addWorksheet(VALVE_INSPECTION_INSURANCE_SHEET), { 견적액: 손해공제비기본값 });

  wb.eachSheet((ws) => excelLib.applyCleanPrintFrame(ws));

  return Buffer.from(await wb.xlsx.writeBuffer());
}

async function buildValveInspectionDirective({ 용역명, 발주기관명, 과업대상지, 과업기간표시, 과업기간일수, input, 추가요구사항, 문단수정 }) {
  const templatePath = path.join(__dirname, "serviceBlueprint", "valveInspection", "templates", "directive.hwpx");
  const zip = await JSZip.loadAsync(fs.readFileSync(templatePath));
  const sectionNames = Object.keys(zip.files).filter((n) => /^Contents\/section\d+\.xml$/i.test(n));

  const today = new Date().toISOString().slice(0, 10);
  const valueByToken = {
    "용역명": 용역명,
    "날짜": today,
    "발주기관명": 발주기관명,
    "과업대상지": 과업대상지,
    "관로연장": String(input.관로연장 || 0),
    "과업기간": 과업기간표시,
  };

  
  let scheduleTableXml = "";
  if (Number.isFinite(과업기간일수) && 과업기간일수 > 0) {
    ({ xml: scheduleTableXml } = scheduleTableLib.buildScheduleTableXml({
      categories: VALVE_INSPECTION_SCHEDULE_CATEGORIES,
      totalDays: 과업기간일수,
      weights: VALVE_INSPECTION_SCHEDULE_WEIGHTS,
      usableWidth: LEAKFAMILY_USABLE_WIDTH,
      emptyBorderFillIDRef: "4",
      filledBorderFillIDRef: "5",
      tblBorderFillIDRef: "4",
    }));
  }

  for (const name of sectionNames) {
    let xml = await zip.file(name).async("string");
    xml = applyParagraphEdits(xml, 문단수정);
    xml = applyGenericExtraClauses(xml, 추가요구사항);
    xml = insertAfterParagraphText(xml, "Ⅳ. 예정공정표", scheduleTableXml, { last: true });
    xml = xml.replace(/\{\{([^}]+)\}\}/g, (m, token) => {
      const value = valueByToken[token.trim()];
      return value != null ? escapeXml(value) : m;
    });
    zip.file(name, xml);
  }

  return zip.generateAsync({ type: "nodebuffer" });
}

exports.generateValveInspectionDocuments = onCall({ memory: "512MiB", timeoutSeconds: 60 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const data = request.data || {};
  const 용역명 = String(data.용역명 || "").trim();
  const 발주기관명 = String(data.발주기관명 || "").trim();
  const 과업대상지 = String(data.과업대상지 || "").trim();
  const 과업기간일수 = Number(data.과업기간일수);
  if (!용역명 || !발주기관명 || !과업대상지) {
    throw new HttpsError("invalid-argument", "용역명·발주기관명·과업대상지를 모두 입력해주세요.");
  }
  if (!Number.isFinite(과업기간일수) || 과업기간일수 <= 0) {
    throw new HttpsError("invalid-argument", "과업기간(일수)을 올바르게 입력해주세요.");
  }

  const input = assertValveInspectionInput(data);
  const { criteriaRows, wageByGrade, criteriaResult, labor, statement, ratiosByItem } = await runValveInspectionCalculation(input);
  await consumeGeneration(uid);

  const 과업기간표시 = environmentCalc.formatPeriod(과업기간일수);

  const 추가요구사항 = sanitizeExtraClauses(data.추가요구사항);
  const 문단수정 = sanitizeParagraphEdits(data.문단수정);
  const [xlsxBuf, hwpxBuf] = await Promise.all([
    buildValveInspectionExcel({ 용역명, 발주기관명, 과업대상지, 과업기간표시, input, criteriaRows, wageByGrade, criteriaResult, labor, statement, ratiosByItem }),
    buildValveInspectionDirective({ 추가요구사항, 문단수정, 용역명, 발주기관명, 과업대상지, 과업기간표시, 과업기간일수, input }),
  ]);

  return {
    fileBaseName: 용역명,
    도급예정액: statement.도급예정액,
    statement,
    xlsxBase64: xlsxBuf.toString("base64"),
    hwpxBase64: hwpxBuf.toString("base64"),
  };
});

exports.previewValveInspectionDirective = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const data = request.data || {};
  const 용역명 = String(data.용역명 || "").trim();
  const 발주기관명 = String(data.발주기관명 || "").trim();
  const 과업대상지 = String(data.과업대상지 || "").trim();
  const 과업기간일수 = Number(data.과업기간일수);
  if (!용역명 || !발주기관명 || !과업대상지) {
    throw new HttpsError("invalid-argument", "용역명·발주기관명·과업대상지를 모두 입력해주세요.");
  }
  if (!Number.isFinite(과업기간일수) || 과업기간일수 <= 0) {
    throw new HttpsError("invalid-argument", "과업기간(일수)을 올바르게 입력해주세요.");
  }

  const input = assertValveInspectionInput(data);
  const 과업기간표시 = environmentCalc.formatPeriod(과업기간일수);

  const 추가요구사항 = sanitizeExtraClauses(data.추가요구사항);
  const 문단수정 = sanitizeParagraphEdits(data.문단수정);
  const hwpxBuf = await buildValveInspectionDirective({ 추가요구사항, 문단수정, 용역명, 발주기관명, 과업대상지, 과업기간표시, 과업기간일수, input });
  return { previewText: await extractReadableText(hwpxBuf) };
});

async function prepareValveInspectionItem(rawInput) {
  const input = assertValveInspectionInput(rawInput);
  const { criteriaRows, wageByGrade, criteriaResult, labor } = await runValveInspectionCalculation(input);
  const rows = criteriaRows.map((row, i) => ({
    업무구분: `[${criteriaResult[i].phase}] ${criteriaResult[i].업무구분}`,
    단위: row.단위,
    기간: labor.rows[i].기간 || 1,
    기준grades: row.grades,
    grades: criteriaResult[i].grades,
    적용배율: criteriaResult[i].적용배율,
    환산계수: criteriaResult[i].환산계수,
    보정계수: criteriaResult[i].보정계수,
    비고: `환산계수${row.환산계수 || "없음"}`,
  }));
  const unitPriceItemDefs = criteriaResult.map((row, i) => ({
    품목명: `[${row.phase}] ${row.업무구분}`,
    기간: labor.rows[i].기간 || 1,
    등급별: valveInspectionCalc.GRADES.filter((g) => row.grades[g] > 0).map((g) => ({ 등급: g, 인원: row.grades[g] })),
    조정됨: row.조정됨,
  }));
  return {
    key: "valveInspection", label: "상수도관망시설 점검·정비",
    GRADES: valveInspectionCalc.GRADES, SECTOR_COL: VALVE_INSPECTION_SECTOR_COL, wageKeyByGrade: {}, wageByGrade,
    rows,
    사업조건: VALVE_INSPECTION_FIELDS.filter((f) => input[f] > 0).map((f) => ({ 항목: f, 값: input[f] })),
    적용계수: [],
    unitPriceItemDefs,
    직접인건비: labor.직접인건비,
    직접경비: (input.rates && input.rates.직접경비) ?? 3000000,
    설명: "상수관로·밸브실·밸브류·가압시설에 대한 상태점검 및 분해점검으로 수도시설 성능을 유지·관리하는 용역",
    referenceImages: { basketFolder: "valveInspection", variant: null },
  };
}

// ── 상수도관망도 작성 대행비 산정 ───────────────────────────────────────────────
// 「상수도관망 관리 표준품셈」제5장을 그대로 코드로 옮긴 것. variant 없음.
function assertNetworkMappingInput(data) {
  const d = data || {};
  const num = (v) => Math.max(0, Number(v) || 0);
  const 소블록개소수 = num(d.소블록개소수);
  const 관망도작성연장 = num(d.관망도작성연장);
  if (소블록개소수 <= 0 && 관망도작성연장 <= 0) {
    throw new HttpsError("invalid-argument", "대상 소블록 개소수 또는 관망도 작성 연장 중 하나 이상을 올바르게 입력해주세요.");
  }
  return {
    소블록개소수,
    현황조사연장: num(d.현황조사연장),
    대상구간계량기수: num(d.대상구간계량기수),
    관로탐사연장: num(d.관로탐사연장),
    관로조사연장: num(d.관로조사연장),
    급수전개소수: num(d.급수전개소수),
    관망도작성연장,
    전산화관망도보유: !!d.전산화관망도보유,
    rates: d.rates ? d.rates : {},
    조정항목: sanitizeAdjustments(d.조정항목),
  };
}

async function runNetworkMappingCalculation(input) {
  const db = admin.firestore();
  const [criteriaRows, wageByGrade] = await Promise.all([
    networkMappingCalc.fetchCriteriaRows(db),
    networkMappingCalc.fetchWageByGrade(db),
  ]);
  let criteriaResult = networkMappingCalc.computeCriteriaResult(criteriaRows, input);
  let adjustmentNotes = [];
  let ratiosByItem = {};
  if (input.조정항목 && input.조정항목.length) {
    const baseLabor = networkMappingCalc.computeLaborCost(criteriaResult, wageByGrade);
    const applied = applyItemAdjustments(criteriaResult, baseLabor.rows, input.조정항목);
    criteriaResult = applied.criteriaResult;
    adjustmentNotes = applied.notes;
    ratiosByItem = applied.ratiosByItem;
  }
  const labor = networkMappingCalc.computeLaborCost(criteriaResult, wageByGrade);
  const statement = environmentCalc.computeStatement(labor.직접인건비, input.rates);
  return { criteriaRows, wageByGrade, criteriaResult, labor, statement, adjustmentNotes, ratiosByItem };
}

exports.calculateNetworkMappingFee = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const input = assertNetworkMappingInput(request.data);
  const { criteriaRows, labor, statement, adjustmentNotes } = await runNetworkMappingCalculation(input);

  const technicalRows = labor.rows
    .map((r, i) => ({
      phase: r.phase, 업무구분: r.업무구분, 단위: r.단위, grades: r.grades, 기간: r.기간, 계: r.계,
      정의: criteriaRows[i] && criteriaRows[i].정의,
      조정됨: !!r.조정됨, 조정사유: r.조정사유,
    }))
    .filter((r) => r.계 > 0 || r.조정됨);

  return { technicalRows, 직접인건비: labor.직접인건비, statement, adjustmentNotes };
});

const NETWORK_MAPPING_SECTOR_COL = 5;
const NETWORK_MAPPING_FACTOR_SHEET = "6.보정계수·환산계수 산출";
const NETWORK_MAPPING_INSURANCE_SHEET = "9.엔지니어링공제비";

async function buildNetworkMappingExcel({
  용역명, 발주기관명, 과업대상지, 과업기간표시,
  input, criteriaRows, wageByGrade, criteriaResult, labor, statement,
  ratiosByItem = {},
}) {
  const ExcelJS = require("exceljs");

  const factorRows = criteriaRows.map((row, i) => {
    const entry = {
      업무구분: `[${row.phase}] ${row.업무구분}`,
      환산계수: criteriaResult[i].환산계수,
      보정계수: criteriaResult[i].보정계수,
      비고: `환산계수 코드${row.환산계수 || "없음"}`,
    };
    networkMappingCalc.GRADES.forEach((g) => {
      entry[`기준_${g}`] = row.grades[g] || "";
      entry[`최종_${g}`] = criteriaResult[i].grades[g] || "";
    });
    return entry;
  });

  const corr = networkMappingCalc.computeCorrectionFactors(input);
  const 사업조건 = [
    { 항목: "대상 소블록 개소수", 값: `${input.소블록개소수}개소` },
    { 항목: "현황조사 연장", 값: `${input.현황조사연장}km` },
    { 항목: "관망도 작성 연장", 값: `${input.관망도작성연장}km` },
    { 항목: "대상구간 계량기 수", 값: `${input.대상구간계량기수}개소` },
    { 항목: "단위연장당 계량기수", 값: corr.단위연장당계량기수 },
  ];
  const 적용계수 = [
    { 항목: "보정계수(밀집도)", 값: corr.밀집도 },
    { 항목: "보정계수(사업성격)", 값: corr.사업성격, 설명: input.전산화관망도보유 ? "발주청 보유 전산화 관망도 있음" : "없음" },
  ];
  const 과업별시작행 = excelLib.factorSheetTaskStartRow(사업조건.length, 적용계수.length);

  const laborItems = criteriaRows.map((row, i) => ({
    업무구분: `[${row.phase}] ${row.업무구분}`,
    단위: row.단위,
    기간: labor.rows[i].기간 || 1,
    counts: row.grades,
    환산계수: excelLib.formulaCell(`'${NETWORK_MAPPING_FACTOR_SHEET}'!B${과업별시작행 + i}`, factorRows[i].환산계수),
    보정계수: adjustedFactorCell(`'${NETWORK_MAPPING_FACTOR_SHEET}'!C${과업별시작행 + i}`, factorRows[i].보정계수, ratiosByItem[row.업무구분]),
    조정됨: ratiosByItem[row.업무구분] != null,
  }));
  const { rows: mapLaborRows, 직접인건비 } = excelLib.buildLaborRows(laborItems, networkMappingCalc.GRADES, wageByGrade, NETWORK_MAPPING_SECTOR_COL, 3, {}, { splitFactors: true });
  const mapMoneyCol = excelLib.gradeColLetter(networkMappingCalc.GRADES.length + 4);
  const laborRange = `${mapMoneyCol}3:${mapMoneyCol}${2 + laborItems.length}`;

  const { rates } = statement;
  const byType = Object.fromEntries(statement.rows.map((r) => [r.공종, r.금액]));
  const 직접경비 = rates.직접경비;
  const 제경비 = byType["제경비"];
  const 기술료 = byType["기술료"];
  const 소계 = 직접인건비 + 직접경비 + 제경비 + 기술료;
  const 손해공제비기본값 = byType["손해공제비"];
  const 합계 = 소계 + 손해공제비기본값;
  const 부가세 = byType["부가가치세"];
  const 총용역비 = statement.도급예정액;

  const today = new Date();
  const 연도 = `${today.getFullYear()}년`;
  const 작성연월 = `${today.getFullYear()}년 ${today.getMonth() + 1}월`;

  const wb = new ExcelJS.Workbook();

  excelLib.buildCoverPageSheet(wb.addWorksheet("1.설계표지"), { 연도, 용역명, 발주기관명 });

  excelLib.buildSummarySheet(wb.addWorksheet("2.갑지"), {
    용역명,
    작성연월,
    사업위치: 과업대상지,
    사업개요: [`대상 소블록 ${input.소블록개소수}개소`, `관망도 작성 연장 ${input.관망도작성연장}km`],
    사업기간: 과업기간표시,
    총용역비: excelLib.formulaCell("'3.총괄'!K22", 총용역비),
    순용역비: excelLib.formulaCell("'3.총괄'!K18", 합계),
    부가가치세: excelLib.formulaCell("'3.총괄'!K20", 부가세),
    발주기관명,
  });

  excelLib.buildOverallSheet(wb.addWorksheet("3.총괄"), {
    용역명,
    rows: [
      { label: "1. 직접인건비", 노무비: excelLib.formulaCell(`SUM('5.투입인원수 산정'!${laborRange})`, 직접인건비), 합계금액: excelLib.formulaCell("F4", 직접인건비) },
      { label: "2. 직접경비", 경비금액: excelLib.formulaCell("'7.경비'!F6", 직접경비), 합계금액: excelLib.formulaCell("J6", 직접경비) },
      { label: "3. 제경비", 합계금액: excelLib.formulaCell("K4*110/100", 제경비), 비고: `직접인건비×${rates.제경비율}%` },
      { label: "4. 기술료", 합계금액: excelLib.formulaCell("(K4+K8)*20/100", 기술료), 비고: `(직접인건비+제경비)×${rates.기술료율}%` },
      { label: "소   계", 합계금액: excelLib.formulaCell("SUM(K4:K10)", 소계), bold: true },
      { label: "5. 손해배상공제료", 합계금액: excelLib.formulaCell(`'${NETWORK_MAPPING_INSURANCE_SHEET}'!B5`, 손해공제비기본값), 비고: "엔지니어링공제조합 견적 반영" },
      { label: "6. 절   사", 합계금액: 0, 비고: "미적용(정책 미정)" },
      { label: "합   계", 합계금액: excelLib.formulaCell("SUM(K12:K16)", 합계), bold: true },
      { label: "7. 부가가치세", 합계금액: excelLib.formulaCell("K18*10/100", 부가세), 비고: `합계×${rates.부가세율}%` },
      { label: "총 용 역 비", 합계금액: excelLib.formulaCell("K18+K20", 총용역비), bold: true },
    ],
  });

  const unitPriceItemDefs = criteriaResult.map((row, i) => ({
    품목명: `[${row.phase}] ${row.업무구분}`,
    기간: labor.rows[i].기간 || 1,
    등급별: networkMappingCalc.GRADES.filter((g) => row.grades[g] > 0).map((g) => ({
      등급: g,
      인원: excelLib.formulaCell(laborSheetCellRefSplit(networkMappingCalc.GRADES, g, i), row.grades[g]),
    })),
    조정됨: row.조정됨,
  }));
  excelLib.buildUnitPriceListSheet(wb.addWorksheet("4.일위대가"), {
    items: excelLib.buildUnitPriceItems(unitPriceItemDefs, wageByGrade, NETWORK_MAPPING_SECTOR_COL),
  });

  const laborSheet = wb.addWorksheet("5.투입인원수 산정");
  excelLib.buildLaborEstimateSheet(laborSheet, { GRADES: networkMappingCalc.GRADES, rows: mapLaborRows, splitFactors: true });
  excelLib.embedReferenceImages(wb, laborSheet, {
    buffers: readCriteriaImages("networkMapping", "투입인원수_산정기준"),
    startCol: nextFreeCol(laborSheet), row: 0, width: 420, height: 594,
  });

  const factorSheet = wb.addWorksheet(NETWORK_MAPPING_FACTOR_SHEET);
  const factorSheetResult = excelLib.buildFactorSheet(factorSheet, {
    사업조건,
    적용계수,
    과업별적용: {
      columns: [
        { key: "업무구분", type: "name", header: "업 무 구 분" },
        { key: "환산계수", type: "qty", header: "환산계수" },
        { key: "보정계수", type: "qty", header: "보정계수" },
        { key: "비고", type: "note", header: "비 고" },
        ...networkMappingCalc.GRADES.map((g) => ({ key: `기준_${g}`, type: "qty", header: `${g}\n(기준)` })),
        ...networkMappingCalc.GRADES.map((g) => ({ key: `최종_${g}`, type: "qty", header: `${g}\n(최종)` })),
      ],
      rows: factorRows,
    },
  });
  if (factorSheetResult.과업별시작행 !== 과업별시작행) {
    throw new Error(`"5.투입인원수 산정"이 참조한 행(${과업별시작행})과 실제 "${NETWORK_MAPPING_FACTOR_SHEET}" 레이아웃이 어긋났다.`);
  }
  excelLib.embedReferenceImages(wb, factorSheet, {
    buffers: readCriteriaImages("networkMapping", "환산계수_보정계수"),
    startCol: nextFreeCol(factorSheet), row: 0, width: 420, height: 594,
  });

  excelLib.buildListSheet(wb.addWorksheet("7.경비"), {
    title: "단   가   산   출   서",
    columns: [
      { key: "항목", type: "name", header: "항 목" },
      { key: "산출내역", type: "spec", header: "산 출 내 역", width: 32 },
      { key: "수량", type: "qty", header: "수 량" },
      { key: "단위", type: "unit", header: "단 위" },
      { key: "단가", type: "amount", header: "단 가" },
      { key: "금액", type: "amount", header: "금 액" },
    ],
    rows: buildDirectExpenseRows(직접경비, ["제출도서 인쇄비", "홍보비", "현장조사 경비"]),
    totalColumns: ["금액"],
  });

  const wageTable = await environmentCalc.fetchWageTableRows(admin.firestore());
  const wageSheet = wb.addWorksheet("8.노임단가");
  excelLib.buildListSheet(wageSheet, {
    title: "노   임   단   가",
    columns: [
      { key: "직종명", type: "name", header: "직 종 명", width: 14 },
      ...["기계설비", "전기", "정보통신", "건설", "환경", "원자력", "기타"].map((f) => ({ key: f, type: "amount", header: f, width: 12 })),
    ],
    rows: wageTable,
    totalColumns: [],
  });
  // 표(직종명+7개 분야, H열까지) 바로 옆 I열에 붙인다 — 인쇄 영역도 이 이미지까지 포함하도록
  // L열까지 넓혀뒀다(excelReportLibrary.js의 applyCleanPrintFrame, "8.노임단가" 전용 여유 4칸
  // 참고, 2027-01-02 사용자 보고).
  excelLib.embedReferenceImage(wb, wageSheet, { buffer: readWageNoticeImage(), col: 8, row: 0, width: 480, height: 679 });

  excelLib.buildEngineeringInsuranceSheet(wb.addWorksheet(NETWORK_MAPPING_INSURANCE_SHEET), { 견적액: 손해공제비기본값 });

  wb.eachSheet((ws) => excelLib.applyCleanPrintFrame(ws));

  return Buffer.from(await wb.xlsx.writeBuffer());
}

async function buildNetworkMappingDirective({ 용역명, 발주기관명, 과업대상지, 과업기간표시, 과업기간일수, input, 추가요구사항, 문단수정 }) {
  const templatePath = path.join(__dirname, "serviceBlueprint", "networkMapping", "templates", "directive.hwpx");
  const zip = await JSZip.loadAsync(fs.readFileSync(templatePath));
  const sectionNames = Object.keys(zip.files).filter((n) => /^Contents\/section\d+\.xml$/i.test(n));

  const today = new Date().toISOString().slice(0, 10);
  const valueByToken = {
    "용역명": 용역명,
    "날짜": today,
    "발주기관명": 발주기관명,
    "과업대상지": 과업대상지,
    "관망도작성연장": String(input.관망도작성연장),
    "소블록개소수": String(input.소블록개소수),
    "과업기간": 과업기간표시,
  };

  
  let scheduleTableXml = "";
  if (Number.isFinite(과업기간일수) && 과업기간일수 > 0) {
    ({ xml: scheduleTableXml } = scheduleTableLib.buildScheduleTableXml({
      categories: NETWORK_MAPPING_SCHEDULE_CATEGORIES,
      totalDays: 과업기간일수,
      weights: NETWORK_MAPPING_SCHEDULE_WEIGHTS,
      usableWidth: LEAKFAMILY_USABLE_WIDTH,
      emptyBorderFillIDRef: "4",
      filledBorderFillIDRef: "5",
      tblBorderFillIDRef: "4",
    }));
  }

  for (const name of sectionNames) {
    let xml = await zip.file(name).async("string");
    xml = applyParagraphEdits(xml, 문단수정);
    xml = applyGenericExtraClauses(xml, 추가요구사항);
    xml = insertAfterParagraphText(xml, "Ⅳ. 예정공정표", scheduleTableXml, { last: true });
    xml = xml.replace(/\{\{([^}]+)\}\}/g, (m, token) => {
      const value = valueByToken[token.trim()];
      return value != null ? escapeXml(value) : m;
    });
    zip.file(name, xml);
  }

  return zip.generateAsync({ type: "nodebuffer" });
}

exports.generateNetworkMappingDocuments = onCall({ memory: "512MiB", timeoutSeconds: 60 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const data = request.data || {};
  const 용역명 = String(data.용역명 || "").trim();
  const 발주기관명 = String(data.발주기관명 || "").trim();
  const 과업대상지 = String(data.과업대상지 || "").trim();
  const 과업기간일수 = Number(data.과업기간일수);
  if (!용역명 || !발주기관명 || !과업대상지) {
    throw new HttpsError("invalid-argument", "용역명·발주기관명·과업대상지를 모두 입력해주세요.");
  }
  if (!Number.isFinite(과업기간일수) || 과업기간일수 <= 0) {
    throw new HttpsError("invalid-argument", "과업기간(일수)을 올바르게 입력해주세요.");
  }

  const input = assertNetworkMappingInput(data);
  const { criteriaRows, wageByGrade, criteriaResult, labor, statement, ratiosByItem } = await runNetworkMappingCalculation(input);
  await consumeGeneration(uid);

  const 과업기간표시 = environmentCalc.formatPeriod(과업기간일수);

  const 추가요구사항 = sanitizeExtraClauses(data.추가요구사항);
  const 문단수정 = sanitizeParagraphEdits(data.문단수정);
  const [xlsxBuf, hwpxBuf] = await Promise.all([
    buildNetworkMappingExcel({ 용역명, 발주기관명, 과업대상지, 과업기간표시, input, criteriaRows, wageByGrade, criteriaResult, labor, statement, ratiosByItem }),
    buildNetworkMappingDirective({ 추가요구사항, 문단수정, 용역명, 발주기관명, 과업대상지, 과업기간표시, 과업기간일수, input }),
  ]);

  return {
    fileBaseName: 용역명,
    도급예정액: statement.도급예정액,
    statement,
    xlsxBase64: xlsxBuf.toString("base64"),
    hwpxBase64: hwpxBuf.toString("base64"),
  };
});

exports.previewNetworkMappingDirective = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const data = request.data || {};
  const 용역명 = String(data.용역명 || "").trim();
  const 발주기관명 = String(data.발주기관명 || "").trim();
  const 과업대상지 = String(data.과업대상지 || "").trim();
  const 과업기간일수 = Number(data.과업기간일수);
  if (!용역명 || !발주기관명 || !과업대상지) {
    throw new HttpsError("invalid-argument", "용역명·발주기관명·과업대상지를 모두 입력해주세요.");
  }
  if (!Number.isFinite(과업기간일수) || 과업기간일수 <= 0) {
    throw new HttpsError("invalid-argument", "과업기간(일수)을 올바르게 입력해주세요.");
  }

  const input = assertNetworkMappingInput(data);
  const 과업기간표시 = environmentCalc.formatPeriod(과업기간일수);

  const 추가요구사항 = sanitizeExtraClauses(data.추가요구사항);
  const 문단수정 = sanitizeParagraphEdits(data.문단수정);
  const hwpxBuf = await buildNetworkMappingDirective({ 추가요구사항, 문단수정, 용역명, 발주기관명, 과업대상지, 과업기간표시, 과업기간일수, input });
  return { previewText: await extractReadableText(hwpxBuf) };
});

async function prepareNetworkMappingItem(rawInput) {
  const input = assertNetworkMappingInput(rawInput);
  const { criteriaRows, wageByGrade, criteriaResult, labor } = await runNetworkMappingCalculation(input);
  const rows = criteriaRows.map((row, i) => ({
    업무구분: `[${criteriaResult[i].phase}] ${criteriaResult[i].업무구분}`,
    단위: row.단위,
    기간: labor.rows[i].기간 || 1,
    기준grades: row.grades,
    grades: criteriaResult[i].grades,
    적용배율: criteriaResult[i].적용배율,
    환산계수: criteriaResult[i].환산계수,
    보정계수: criteriaResult[i].보정계수,
    비고: `환산계수${row.환산계수 || "없음"}`,
  }));
  const corr = networkMappingCalc.computeCorrectionFactors(input);
  const unitPriceItemDefs = criteriaResult.map((row, i) => ({
    품목명: `[${row.phase}] ${row.업무구분}`,
    기간: labor.rows[i].기간 || 1,
    등급별: networkMappingCalc.GRADES.filter((g) => row.grades[g] > 0).map((g) => ({ 등급: g, 인원: row.grades[g] })),
    조정됨: row.조정됨,
  }));
  return {
    key: "networkMapping", label: "상수도관망도 작성",
    GRADES: networkMappingCalc.GRADES, SECTOR_COL: NETWORK_MAPPING_SECTOR_COL, wageKeyByGrade: {}, wageByGrade,
    rows,
    사업조건: [
      { 항목: "대상 소블록 개소수", 값: `${input.소블록개소수}개소` },
      { 항목: "관망도 작성 연장", 값: `${input.관망도작성연장}km` },
    ],
    적용계수: [
      { 항목: "보정계수(밀집도)", 값: corr.밀집도 },
      { 항목: "보정계수(사업성격)", 값: corr.사업성격 },
    ],
    unitPriceItemDefs,
    직접인건비: labor.직접인건비,
    직접경비: (input.rates && input.rates.직접경비) ?? 3000000,
    설명: "지하에 매설된 상수도관로·밸브시설·계량기 현황을 조사해 CAD·GIS 형태의 관망도와 속성정보 데이터베이스를 작성하는 용역",
    referenceImages: { basketFolder: "networkMapping", variant: null },
  };
}

// ── 블록시스템 구축 기본계획 대행비 산정 ──────────────────────────────────────────
// 「상수도관망 관리 표준품셈」제6장을 그대로 코드로 옮긴 것. variant 없음. 환산계수⑮(소블록
// 개소수^0.7)는 "3.블록시스템 구축 기본계획 수립" 대분류 11개 항목 전부가 공유한다(원문 그대로).
const BLOCK_SYSTEM_PLANNING_SAEOP_SEONGGYEOK = { 구축운영: "구축운영", 구축미운영: "구축미운영", 미구축: "미구축" };

function assertBlockSystemPlanningInput(data) {
  const d = data || {};
  const num = (v) => Math.max(0, Number(v) || 0);
  const 소블록개소수 = num(d.소블록개소수);
  if (소블록개소수 <= 0) {
    throw new HttpsError("invalid-argument", "대상 소블록 개소수를 올바르게 입력해주세요.");
  }
  if (!(d.사업성격 in BLOCK_SYSTEM_PLANNING_SAEOP_SEONGGYEOK)) {
    throw new HttpsError("invalid-argument", "사업성격(블록시스템 구축·운영 현황)을 올바르게 선택해주세요.");
  }
  return {
    소블록개소수,
    현황조사연장: num(d.현황조사연장),
    대상구간계량기수: num(d.대상구간계량기수),
    관로탐사연장: num(d.관로탐사연장),
    관로조사연장: num(d.관로조사연장),
    밸브개소수: num(d.밸브개소수),
    구간개소수: num(d.구간개소수),
    관리블록개소수: num(d.관리블록개소수),
    유량분석횟수: num(d.유량분석횟수),
    유량측정횟수: num(d.유량측정횟수),
    수압측정횟수: num(d.수압측정횟수),
    급수패턴측정개소수: num(d.급수패턴측정개소수),
    급수전개소수: num(d.급수전개소수),
    사업성격: d.사업성격,
    rates: d.rates ? d.rates : {},
    조정항목: sanitizeAdjustments(d.조정항목),
  };
}

async function runBlockSystemPlanningCalculation(input) {
  const db = admin.firestore();
  const [criteriaRows, wageByGrade] = await Promise.all([
    blockSystemPlanningCalc.fetchCriteriaRows(db),
    blockSystemPlanningCalc.fetchWageByGrade(db),
  ]);
  let criteriaResult = blockSystemPlanningCalc.computeCriteriaResult(criteriaRows, input);
  let adjustmentNotes = [];
  let ratiosByItem = {};
  if (input.조정항목 && input.조정항목.length) {
    const baseLabor = blockSystemPlanningCalc.computeLaborCost(criteriaResult, wageByGrade);
    const applied = applyItemAdjustments(criteriaResult, baseLabor.rows, input.조정항목);
    criteriaResult = applied.criteriaResult;
    adjustmentNotes = applied.notes;
    ratiosByItem = applied.ratiosByItem;
  }
  const labor = blockSystemPlanningCalc.computeLaborCost(criteriaResult, wageByGrade);
  const statement = environmentCalc.computeStatement(labor.직접인건비, input.rates);
  return { criteriaRows, wageByGrade, criteriaResult, labor, statement, adjustmentNotes, ratiosByItem };
}

exports.calculateBlockSystemPlanningFee = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const input = assertBlockSystemPlanningInput(request.data);
  const { criteriaRows, labor, statement, adjustmentNotes } = await runBlockSystemPlanningCalculation(input);

  const technicalRows = labor.rows
    .map((r, i) => ({
      phase: r.phase, 업무구분: r.업무구분, 단위: r.단위, grades: r.grades, 기간: r.기간, 계: r.계,
      정의: criteriaRows[i] && criteriaRows[i].정의,
      조정됨: !!r.조정됨, 조정사유: r.조정사유,
    }))
    .filter((r) => r.계 > 0 || r.조정됨);

  return { technicalRows, 직접인건비: labor.직접인건비, statement, adjustmentNotes };
});

const BLOCK_SYSTEM_PLANNING_SECTOR_COL = 5;
const BLOCK_SYSTEM_PLANNING_FACTOR_SHEET = "6.보정계수·환산계수 산출";
const BLOCK_SYSTEM_PLANNING_INSURANCE_SHEET = "9.엔지니어링공제비";

async function buildBlockSystemPlanningExcel({
  용역명, 발주기관명, 과업대상지, 과업기간표시,
  input, criteriaRows, wageByGrade, criteriaResult, labor, statement,
  ratiosByItem = {},
}) {
  const ExcelJS = require("exceljs");

  const factorRows = criteriaRows.map((row, i) => {
    const entry = {
      업무구분: `[${row.phase}] ${row.업무구분}`,
      환산계수: criteriaResult[i].환산계수,
      보정계수: criteriaResult[i].보정계수,
      비고: `환산계수 코드${row.환산계수 || "없음"}`,
    };
    blockSystemPlanningCalc.GRADES.forEach((g) => {
      entry[`기준_${g}`] = row.grades[g] || "";
      entry[`최종_${g}`] = criteriaResult[i].grades[g] || "";
    });
    return entry;
  });

  const corr = blockSystemPlanningCalc.computeCorrectionFactors(input);
  const 사업조건 = [
    { 항목: "대상 소블록 개소수", 값: `${input.소블록개소수}개소` },
    { 항목: "현황조사 연장", 값: `${input.현황조사연장}km` },
    { 항목: "대상구간 계량기 수", 값: `${input.대상구간계량기수}개소` },
    { 항목: "단위연장당 계량기수", 값: corr.단위연장당계량기수 },
  ];
  const 적용계수 = [
    { 항목: "보정계수(복잡도)", 값: corr.복잡도 },
    { 항목: "보정계수(밀집도)", 값: corr.밀집도 },
    { 항목: "보정계수(사업성격)", 값: corr.사업성격, 설명: input.사업성격 },
  ];
  const 과업별시작행 = excelLib.factorSheetTaskStartRow(사업조건.length, 적용계수.length);

  const laborItems = criteriaRows.map((row, i) => ({
    업무구분: `[${row.phase}] ${row.업무구분}`,
    단위: row.단위,
    기간: labor.rows[i].기간 || 1,
    counts: row.grades,
    환산계수: excelLib.formulaCell(`'${BLOCK_SYSTEM_PLANNING_FACTOR_SHEET}'!B${과업별시작행 + i}`, factorRows[i].환산계수),
    보정계수: adjustedFactorCell(`'${BLOCK_SYSTEM_PLANNING_FACTOR_SHEET}'!C${과업별시작행 + i}`, factorRows[i].보정계수, ratiosByItem[row.업무구분]),
    조정됨: ratiosByItem[row.업무구분] != null,
  }));
  const { rows: blockLaborRows, 직접인건비 } = excelLib.buildLaborRows(laborItems, blockSystemPlanningCalc.GRADES, wageByGrade, BLOCK_SYSTEM_PLANNING_SECTOR_COL, 3, {}, { splitFactors: true });
  const blockMoneyCol = excelLib.gradeColLetter(blockSystemPlanningCalc.GRADES.length + 4);
  const laborRange = `${blockMoneyCol}3:${blockMoneyCol}${2 + laborItems.length}`;

  const { rates } = statement;
  const byType = Object.fromEntries(statement.rows.map((r) => [r.공종, r.금액]));
  const 직접경비 = rates.직접경비;
  const 제경비 = byType["제경비"];
  const 기술료 = byType["기술료"];
  const 소계 = 직접인건비 + 직접경비 + 제경비 + 기술료;
  const 손해공제비기본값 = byType["손해공제비"];
  const 합계 = 소계 + 손해공제비기본값;
  const 부가세 = byType["부가가치세"];
  const 총용역비 = statement.도급예정액;

  const today = new Date();
  const 연도 = `${today.getFullYear()}년`;
  const 작성연월 = `${today.getFullYear()}년 ${today.getMonth() + 1}월`;

  const wb = new ExcelJS.Workbook();

  excelLib.buildCoverPageSheet(wb.addWorksheet("1.설계표지"), { 연도, 용역명, 발주기관명 });

  excelLib.buildSummarySheet(wb.addWorksheet("2.갑지"), {
    용역명,
    작성연월,
    사업위치: 과업대상지,
    사업개요: [`대상 소블록 ${input.소블록개소수}개소`],
    사업기간: 과업기간표시,
    총용역비: excelLib.formulaCell("'3.총괄'!K22", 총용역비),
    순용역비: excelLib.formulaCell("'3.총괄'!K18", 합계),
    부가가치세: excelLib.formulaCell("'3.총괄'!K20", 부가세),
    발주기관명,
  });

  excelLib.buildOverallSheet(wb.addWorksheet("3.총괄"), {
    용역명,
    rows: [
      { label: "1. 직접인건비", 노무비: excelLib.formulaCell(`SUM('5.투입인원수 산정'!${laborRange})`, 직접인건비), 합계금액: excelLib.formulaCell("F4", 직접인건비) },
      { label: "2. 직접경비", 경비금액: excelLib.formulaCell("'7.경비'!F6", 직접경비), 합계금액: excelLib.formulaCell("J6", 직접경비) },
      { label: "3. 제경비", 합계금액: excelLib.formulaCell("K4*110/100", 제경비), 비고: `직접인건비×${rates.제경비율}%` },
      { label: "4. 기술료", 합계금액: excelLib.formulaCell("(K4+K8)*20/100", 기술료), 비고: `(직접인건비+제경비)×${rates.기술료율}%` },
      { label: "소   계", 합계금액: excelLib.formulaCell("SUM(K4:K10)", 소계), bold: true },
      { label: "5. 손해배상공제료", 합계금액: excelLib.formulaCell(`'${BLOCK_SYSTEM_PLANNING_INSURANCE_SHEET}'!B5`, 손해공제비기본값), 비고: "엔지니어링공제조합 견적 반영" },
      { label: "6. 절   사", 합계금액: 0, 비고: "미적용(정책 미정)" },
      { label: "합   계", 합계금액: excelLib.formulaCell("SUM(K12:K16)", 합계), bold: true },
      { label: "7. 부가가치세", 합계금액: excelLib.formulaCell("K18*10/100", 부가세), 비고: `합계×${rates.부가세율}%` },
      { label: "총 용 역 비", 합계금액: excelLib.formulaCell("K18+K20", 총용역비), bold: true },
    ],
  });

  const unitPriceItemDefs = criteriaResult.map((row, i) => ({
    품목명: `[${row.phase}] ${row.업무구분}`,
    기간: labor.rows[i].기간 || 1,
    등급별: blockSystemPlanningCalc.GRADES.filter((g) => row.grades[g] > 0).map((g) => ({
      등급: g,
      인원: excelLib.formulaCell(laborSheetCellRefSplit(blockSystemPlanningCalc.GRADES, g, i), row.grades[g]),
    })),
    조정됨: row.조정됨,
  }));
  excelLib.buildUnitPriceListSheet(wb.addWorksheet("4.일위대가"), {
    items: excelLib.buildUnitPriceItems(unitPriceItemDefs, wageByGrade, BLOCK_SYSTEM_PLANNING_SECTOR_COL),
  });

  const laborSheet = wb.addWorksheet("5.투입인원수 산정");
  excelLib.buildLaborEstimateSheet(laborSheet, { GRADES: blockSystemPlanningCalc.GRADES, rows: blockLaborRows, splitFactors: true });
  excelLib.embedReferenceImages(wb, laborSheet, {
    buffers: readCriteriaImages("blockSystemPlanning", "투입인원수_산정기준"),
    startCol: nextFreeCol(laborSheet), row: 0, width: 420, height: 594,
  });

  const factorSheet = wb.addWorksheet(BLOCK_SYSTEM_PLANNING_FACTOR_SHEET);
  const factorSheetResult = excelLib.buildFactorSheet(factorSheet, {
    사업조건,
    적용계수,
    과업별적용: {
      columns: [
        { key: "업무구분", type: "name", header: "업 무 구 분" },
        { key: "환산계수", type: "qty", header: "환산계수" },
        { key: "보정계수", type: "qty", header: "보정계수" },
        { key: "비고", type: "note", header: "비 고" },
        ...blockSystemPlanningCalc.GRADES.map((g) => ({ key: `기준_${g}`, type: "qty", header: `${g}\n(기준)` })),
        ...blockSystemPlanningCalc.GRADES.map((g) => ({ key: `최종_${g}`, type: "qty", header: `${g}\n(최종)` })),
      ],
      rows: factorRows,
    },
  });
  if (factorSheetResult.과업별시작행 !== 과업별시작행) {
    throw new Error(`"5.투입인원수 산정"이 참조한 행(${과업별시작행})과 실제 "${BLOCK_SYSTEM_PLANNING_FACTOR_SHEET}" 레이아웃이 어긋났다.`);
  }
  excelLib.embedReferenceImages(wb, factorSheet, {
    buffers: readCriteriaImages("blockSystemPlanning", "환산계수_보정계수"),
    startCol: nextFreeCol(factorSheet), row: 0, width: 420, height: 594,
  });

  excelLib.buildListSheet(wb.addWorksheet("7.경비"), {
    title: "단   가   산   출   서",
    columns: [
      { key: "항목", type: "name", header: "항 목" },
      { key: "산출내역", type: "spec", header: "산 출 내 역", width: 32 },
      { key: "수량", type: "qty", header: "수 량" },
      { key: "단위", type: "unit", header: "단 위" },
      { key: "단가", type: "amount", header: "단 가" },
      { key: "금액", type: "amount", header: "금 액" },
    ],
    rows: buildDirectExpenseRows(직접경비, ["제출도서 인쇄비", "홍보비", "현장조사 경비"]),
    totalColumns: ["금액"],
  });

  const wageTable = await environmentCalc.fetchWageTableRows(admin.firestore());
  const wageSheet = wb.addWorksheet("8.노임단가");
  excelLib.buildListSheet(wageSheet, {
    title: "노   임   단   가",
    columns: [
      { key: "직종명", type: "name", header: "직 종 명", width: 14 },
      ...["기계설비", "전기", "정보통신", "건설", "환경", "원자력", "기타"].map((f) => ({ key: f, type: "amount", header: f, width: 12 })),
    ],
    rows: wageTable,
    totalColumns: [],
  });
  // 표(직종명+7개 분야, H열까지) 바로 옆 I열에 붙인다 — 인쇄 영역도 이 이미지까지 포함하도록
  // L열까지 넓혀뒀다(excelReportLibrary.js의 applyCleanPrintFrame, "8.노임단가" 전용 여유 4칸
  // 참고, 2027-01-02 사용자 보고).
  excelLib.embedReferenceImage(wb, wageSheet, { buffer: readWageNoticeImage(), col: 8, row: 0, width: 480, height: 679 });

  excelLib.buildEngineeringInsuranceSheet(wb.addWorksheet(BLOCK_SYSTEM_PLANNING_INSURANCE_SHEET), { 견적액: 손해공제비기본값 });

  wb.eachSheet((ws) => excelLib.applyCleanPrintFrame(ws));

  return Buffer.from(await wb.xlsx.writeBuffer());
}

async function buildBlockSystemPlanningDirective({ 용역명, 발주기관명, 과업대상지, 과업기간표시, 과업기간일수, input, 추가요구사항, 문단수정 }) {
  const templatePath = path.join(__dirname, "serviceBlueprint", "blockSystemPlanning", "templates", "directive.hwpx");
  const zip = await JSZip.loadAsync(fs.readFileSync(templatePath));
  const sectionNames = Object.keys(zip.files).filter((n) => /^Contents\/section\d+\.xml$/i.test(n));

  const today = new Date().toISOString().slice(0, 10);
  const valueByToken = {
    "용역명": 용역명,
    "날짜": today,
    "발주기관명": 발주기관명,
    "과업대상지": 과업대상지,
    "소블록개소수": String(input.소블록개소수),
    "과업기간": 과업기간표시,
  };

  
  let scheduleTableXml = "";
  if (Number.isFinite(과업기간일수) && 과업기간일수 > 0) {
    ({ xml: scheduleTableXml } = scheduleTableLib.buildScheduleTableXml({
      categories: BLOCK_SYSTEM_PLANNING_SCHEDULE_CATEGORIES,
      totalDays: 과업기간일수,
      weights: BLOCK_SYSTEM_PLANNING_SCHEDULE_WEIGHTS,
      usableWidth: LEAKFAMILY_USABLE_WIDTH,
      emptyBorderFillIDRef: "4",
      filledBorderFillIDRef: "5",
      tblBorderFillIDRef: "4",
    }));
  }

  for (const name of sectionNames) {
    let xml = await zip.file(name).async("string");
    xml = applyParagraphEdits(xml, 문단수정);
    xml = applyGenericExtraClauses(xml, 추가요구사항);
    xml = insertAfterParagraphText(xml, "Ⅳ. 예정공정표", scheduleTableXml, { last: true });
    xml = xml.replace(/\{\{([^}]+)\}\}/g, (m, token) => {
      const value = valueByToken[token.trim()];
      return value != null ? escapeXml(value) : m;
    });
    zip.file(name, xml);
  }

  return zip.generateAsync({ type: "nodebuffer" });
}

exports.generateBlockSystemPlanningDocuments = onCall({ memory: "512MiB", timeoutSeconds: 60 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const data = request.data || {};
  const 용역명 = String(data.용역명 || "").trim();
  const 발주기관명 = String(data.발주기관명 || "").trim();
  const 과업대상지 = String(data.과업대상지 || "").trim();
  const 과업기간일수 = Number(data.과업기간일수);
  if (!용역명 || !발주기관명 || !과업대상지) {
    throw new HttpsError("invalid-argument", "용역명·발주기관명·과업대상지를 모두 입력해주세요.");
  }
  if (!Number.isFinite(과업기간일수) || 과업기간일수 <= 0) {
    throw new HttpsError("invalid-argument", "과업기간(일수)을 올바르게 입력해주세요.");
  }

  const input = assertBlockSystemPlanningInput(data);
  const { criteriaRows, wageByGrade, criteriaResult, labor, statement, ratiosByItem } = await runBlockSystemPlanningCalculation(input);
  await consumeGeneration(uid);

  const 과업기간표시 = environmentCalc.formatPeriod(과업기간일수);

  const 추가요구사항 = sanitizeExtraClauses(data.추가요구사항);
  const 문단수정 = sanitizeParagraphEdits(data.문단수정);
  const [xlsxBuf, hwpxBuf] = await Promise.all([
    buildBlockSystemPlanningExcel({ 용역명, 발주기관명, 과업대상지, 과업기간표시, input, criteriaRows, wageByGrade, criteriaResult, labor, statement, ratiosByItem }),
    buildBlockSystemPlanningDirective({ 추가요구사항, 문단수정, 용역명, 발주기관명, 과업대상지, 과업기간표시, 과업기간일수, input }),
  ]);

  return {
    fileBaseName: 용역명,
    도급예정액: statement.도급예정액,
    statement,
    xlsxBase64: xlsxBuf.toString("base64"),
    hwpxBase64: hwpxBuf.toString("base64"),
  };
});

exports.previewBlockSystemPlanningDirective = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const data = request.data || {};
  const 용역명 = String(data.용역명 || "").trim();
  const 발주기관명 = String(data.발주기관명 || "").trim();
  const 과업대상지 = String(data.과업대상지 || "").trim();
  const 과업기간일수 = Number(data.과업기간일수);
  if (!용역명 || !발주기관명 || !과업대상지) {
    throw new HttpsError("invalid-argument", "용역명·발주기관명·과업대상지를 모두 입력해주세요.");
  }
  if (!Number.isFinite(과업기간일수) || 과업기간일수 <= 0) {
    throw new HttpsError("invalid-argument", "과업기간(일수)을 올바르게 입력해주세요.");
  }

  const input = assertBlockSystemPlanningInput(data);
  const 과업기간표시 = environmentCalc.formatPeriod(과업기간일수);

  const 추가요구사항 = sanitizeExtraClauses(data.추가요구사항);
  const 문단수정 = sanitizeParagraphEdits(data.문단수정);
  const hwpxBuf = await buildBlockSystemPlanningDirective({ 추가요구사항, 문단수정, 용역명, 발주기관명, 과업대상지, 과업기간표시, 과업기간일수, input });
  return { previewText: await extractReadableText(hwpxBuf) };
});

async function prepareBlockSystemPlanningItem(rawInput) {
  const input = assertBlockSystemPlanningInput(rawInput);
  const { criteriaRows, wageByGrade, criteriaResult, labor } = await runBlockSystemPlanningCalculation(input);
  const rows = criteriaRows.map((row, i) => ({
    업무구분: `[${criteriaResult[i].phase}] ${criteriaResult[i].업무구분}`,
    단위: row.단위,
    기간: labor.rows[i].기간 || 1,
    기준grades: row.grades,
    grades: criteriaResult[i].grades,
    적용배율: criteriaResult[i].적용배율,
    환산계수: criteriaResult[i].환산계수,
    보정계수: criteriaResult[i].보정계수,
    비고: `환산계수${row.환산계수 || "없음"}`,
  }));
  const corr = blockSystemPlanningCalc.computeCorrectionFactors(input);
  const unitPriceItemDefs = criteriaResult.map((row, i) => ({
    품목명: `[${row.phase}] ${row.업무구분}`,
    기간: labor.rows[i].기간 || 1,
    등급별: blockSystemPlanningCalc.GRADES.filter((g) => row.grades[g] > 0).map((g) => ({ 등급: g, 인원: row.grades[g] })),
    조정됨: row.조정됨,
  }));
  return {
    key: "blockSystemPlanning", label: "블록시스템 구축 기본계획",
    GRADES: blockSystemPlanningCalc.GRADES, SECTOR_COL: BLOCK_SYSTEM_PLANNING_SECTOR_COL, wageKeyByGrade: {}, wageByGrade,
    rows,
    사업조건: [{ 항목: "대상 소블록 개소수", 값: `${input.소블록개소수}개소` }],
    적용계수: [
      { 항목: "보정계수(복잡도)", 값: corr.복잡도 },
      { 항목: "보정계수(밀집도)", 값: corr.밀집도 },
      { 항목: "보정계수(사업성격)", 값: corr.사업성격 },
    ],
    unitPriceItemDefs,
    직접인건비: labor.직접인건비,
    직접경비: (input.rates && input.rates.직접경비) ?? 3000000,
    설명: "기존 상수도관망을 대·중·소블록으로 분할해 평상시 운용과 재난·사고 대응이 가능한 체계를 구축하는 기본계획 수립 용역",
    referenceImages: { basketFolder: "blockSystemPlanning", variant: null },
  };
}

// ── 하수처리시설 설계 대행비 산정 ────────────────────────────────────────────
// 「하수도설계 표준품셈」(2022.01 공표, 산업통상자원부) 제2장을 그대로 코드로 옮긴 것.
// simpleSewage와 같은 구조(단계 3개, variant별 criteria 컬렉션)를 그대로 따른다.
const TREATMENT_FACILITY_STAGE_LABELS = {
  basic: "기본설계",
  detail: "실시설계",
  basic_detail: "기본및실시설계",
};
function treatmentFacilityVariant(단계) {
  return Object.keys(TREATMENT_FACILITY_STAGE_LABELS).find((k) => TREATMENT_FACILITY_STAGE_LABELS[k] === 단계);
}

function assertTreatmentFacilityInput(data) {
  const d = data || {};
  const variant = treatmentFacilityVariant(d.단계);
  if (!variant) {
    throw new HttpsError("invalid-argument", `단계를 올바르게 선택해주세요. (${Object.values(TREATMENT_FACILITY_STAGE_LABELS).join("/")})`);
  }
  const num = (v) => Math.max(0, Number(v) || 0);

  const 총시설용량 = num(d.총시설용량);
  if (총시설용량 <= 0) {
    throw new HttpsError("invalid-argument", "총 시설용량(㎥/일)을 올바르게 입력해주세요.");
  }
  const 기술협의횟수 = num(d.기술협의횟수);
  // 인허가지원(환산계수④)은 실시설계류에만 있는 업무라, 기본설계에선 질문 자체가 없다.
  const 인허가지원건수 = variant === "basic" ? 0 : num(d.인허가지원건수);
  const 통합발주처리시설수 = Math.max(1, num(d.통합발주처리시설수) || 1);

  const CV = treatmentFacilityCalc.CORR_VALUES;
  for (const key of Object.keys(CV)) {
    if (!(d[key] in CV[key])) {
      throw new HttpsError("invalid-argument", `${key}을(를) 올바르게 선택해주세요. (${Object.keys(CV[key]).join("/")})`);
    }
  }

  return {
    variant,
    단계: d.단계,
    총시설용량,
    기술협의횟수,
    인허가지원건수,
    통합발주처리시설수,
    공사성격: d.공사성격,
    시설위치특성: d.시설위치특성,
    지역특성: d.지역특성,
    운영특성: d.운영특성,
    처리특성: d.처리특성,
    rates: d.rates ? d.rates : {},
    조정항목: sanitizeAdjustments(d.조정항목),
  };
}

async function runTreatmentFacilityCalculation(input) {
  const db = admin.firestore();
  const [criteriaRows, wageByGrade] = await Promise.all([
    treatmentFacilityCalc.fetchCriteriaRows(db, input.variant),
    treatmentFacilityCalc.fetchWageByGrade(db),
  ]);
  let criteriaResult = treatmentFacilityCalc.computeCriteriaResult(criteriaRows, input.variant, input);
  let adjustmentNotes = [];
  let ratiosByItem = {};
  if (input.조정항목 && input.조정항목.length) {
    const baseLabor = treatmentFacilityCalc.computeLaborCost(criteriaResult, wageByGrade);
    const applied = applyItemAdjustments(criteriaResult, baseLabor.rows, input.조정항목);
    criteriaResult = applied.criteriaResult;
    adjustmentNotes = applied.notes;
    ratiosByItem = applied.ratiosByItem;
  }
  const labor = treatmentFacilityCalc.computeLaborCost(criteriaResult, wageByGrade);
  const statement = environmentCalc.computeStatement(labor.직접인건비, input.rates);
  return { criteriaRows, wageByGrade, criteriaResult, labor, statement, adjustmentNotes, ratiosByItem };
}

exports.calculateTreatmentFacilityFee = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const input = assertTreatmentFacilityInput(request.data);
  const { criteriaRows, labor, statement, adjustmentNotes } = await runTreatmentFacilityCalculation(input);

  const technicalRows = labor.rows
    .map((r, i) => ({
      phase: r.phase, 업무구분: r.업무구분, 단위: r.단위, grades: r.grades, 기간: r.기간, 계: r.계,
      정의: criteriaRows[i] && criteriaRows[i].정의,
      조정됨: !!r.조정됨, 조정사유: r.조정사유,
    }))
    .filter((r) => r.계 > 0 || r.조정됨);

  return { technicalRows, 직접인건비: labor.직접인건비, statement, adjustmentNotes };
});

const TREATMENT_FACILITY_SECTOR_COL = 5; // 노임단가표 "건설" 열
const TREATMENT_FACILITY_FACTOR_SHEET = "6.보정계수·환산계수 산출";
const TREATMENT_FACILITY_INSURANCE_SHEET = "9.엔지니어링공제비";

async function buildTreatmentFacilityExcel({
  용역명, 발주기관명, 과업대상지, 시설용량표시, 과업기간표시,
  input, criteriaRows, wageByGrade, criteriaResult, labor, statement,
  ratiosByItem = {},
}) {
  const ExcelJS = require("exceljs");

  const factorRows = criteriaRows.map((row, i) => {
    const entry = {
      업무구분: `[${row.phase}] ${row.업무구분}`,
      환산계수: criteriaResult[i].환산계수,
      보정계수: criteriaResult[i].보정계수,
      비고: `환산계수 코드${row.환산계수 || "없음"}`,
    };
    treatmentFacilityCalc.GRADES.forEach((g) => {
      entry[`기준_${g}`] = row.grades[g] || "";
      entry[`최종_${g}`] = criteriaResult[i].grades[g] || "";
    });
    return entry;
  });

  const 사업조건 = [
    { 항목: "단계", 값: TREATMENT_FACILITY_STAGE_LABELS[input.variant] },
    { 항목: "총 시설용량", 값: 시설용량표시 },
    { 항목: "기술협의 횟수", 값: `${input.기술협의횟수}회` },
    { 항목: "인허가 지원", 값: input.인허가지원건수 > 0 ? `${input.인허가지원건수}건` : "없음" },
    { 항목: "통합발주 처리시설 수", 값: `${input.통합발주처리시설수}개소` },
  ];
  const corr = treatmentFacilityCalc.computeCorrectionFactors(input);
  const 적용계수 = [
    { 항목: "보정계수(공사성격)", 값: corr.공사성격, 설명: input.공사성격 },
    { 항목: "보정계수(시설위치특성)", 값: corr.시설위치특성, 설명: input.시설위치특성 },
    { 항목: "보정계수(지역특성)", 값: corr.지역특성, 설명: input.지역특성 },
    { 항목: "보정계수(운영특성)", 값: corr.운영특성, 설명: input.운영특성 },
    { 항목: "보정계수(처리특성)", 값: corr.처리특성, 설명: input.처리특성 },
    { 항목: "보정계수(처리시설수)", 값: corr.처리시설수, 설명: `${input.통합발주처리시설수}개소` },
  ];
  const 과업별시작행 = excelLib.factorSheetTaskStartRow(사업조건.length, 적용계수.length);

  const laborItems = criteriaRows.map((row, i) => ({
    업무구분: `[${row.phase}] ${row.업무구분}`,
    단위: row.단위,
    기간: labor.rows[i].기간 || 1,
    counts: row.grades,
    환산계수: excelLib.formulaCell(`'${TREATMENT_FACILITY_FACTOR_SHEET}'!B${과업별시작행 + i}`, factorRows[i].환산계수),
    보정계수: adjustedFactorCell(`'${TREATMENT_FACILITY_FACTOR_SHEET}'!C${과업별시작행 + i}`, factorRows[i].보정계수, ratiosByItem[row.업무구분]),
    조정됨: ratiosByItem[row.업무구분] != null,
  }));
  const { rows: facilityLaborRows, 직접인건비 } = excelLib.buildLaborRows(laborItems, treatmentFacilityCalc.GRADES, wageByGrade, TREATMENT_FACILITY_SECTOR_COL, 3, {}, { splitFactors: true });
  const facilityMoneyCol = excelLib.gradeColLetter(treatmentFacilityCalc.GRADES.length + 4);
  const laborRange = `${facilityMoneyCol}3:${facilityMoneyCol}${2 + laborItems.length}`;

  const { rates } = statement;
  const byType = Object.fromEntries(statement.rows.map((r) => [r.공종, r.금액]));
  const 직접경비 = rates.직접경비;
  const 제경비 = byType["제경비"];
  const 기술료 = byType["기술료"];
  const 소계 = 직접인건비 + 직접경비 + 제경비 + 기술료;
  const 손해공제비기본값 = byType["손해공제비"];
  const 합계 = 소계 + 손해공제비기본값;
  const 부가세 = byType["부가가치세"];
  const 총용역비 = statement.도급예정액;

  const today = new Date();
  const 연도 = `${today.getFullYear()}년`;
  const 작성연월 = `${today.getFullYear()}년 ${today.getMonth() + 1}월`;

  const wb = new ExcelJS.Workbook();

  excelLib.buildCoverPageSheet(wb.addWorksheet("1.설계표지"), { 연도, 용역명, 발주기관명 });

  excelLib.buildSummarySheet(wb.addWorksheet("2.갑지"), {
    용역명,
    작성연월,
    사업위치: 과업대상지,
    사업개요: [`단계 : ${TREATMENT_FACILITY_STAGE_LABELS[input.variant]}`, `총 시설용량 : ${시설용량표시}`],
    사업기간: 과업기간표시,
    총용역비: excelLib.formulaCell("'3.총괄'!K22", 총용역비),
    순용역비: excelLib.formulaCell("'3.총괄'!K18", 합계),
    부가가치세: excelLib.formulaCell("'3.총괄'!K20", 부가세),
    발주기관명,
  });

  excelLib.buildOverallSheet(wb.addWorksheet("3.총괄"), {
    용역명,
    rows: [
      { label: "1. 직접인건비", 노무비: excelLib.formulaCell(`SUM('5.투입인원수 산정'!${laborRange})`, 직접인건비), 합계금액: excelLib.formulaCell("F4", 직접인건비) },
      { label: "2. 직접경비", 경비금액: excelLib.formulaCell("'7.경비'!F6", 직접경비), 합계금액: excelLib.formulaCell("J6", 직접경비) },
      { label: "3. 제경비", 합계금액: excelLib.formulaCell("K4*110/100", 제경비), 비고: `직접인건비×${rates.제경비율}%` },
      { label: "4. 기술료", 합계금액: excelLib.formulaCell("(K4+K8)*20/100", 기술료), 비고: `(직접인건비+제경비)×${rates.기술료율}%` },
      { label: "소   계", 합계금액: excelLib.formulaCell("SUM(K4:K10)", 소계), bold: true },
      { label: "5. 손해배상공제료", 합계금액: excelLib.formulaCell(`'${TREATMENT_FACILITY_INSURANCE_SHEET}'!B5`, 손해공제비기본값), 비고: "엔지니어링공제조합 견적 반영" },
      { label: "6. 절   사", 합계금액: 0, 비고: "미적용(정책 미정)" },
      { label: "합   계", 합계금액: excelLib.formulaCell("SUM(K12:K16)", 합계), bold: true },
      { label: "7. 부가가치세", 합계금액: excelLib.formulaCell("K18*10/100", 부가세), 비고: `합계×${rates.부가세율}%` },
      { label: "총 용 역 비", 합계금액: excelLib.formulaCell("K18+K20", 총용역비), bold: true },
    ],
  });

  const unitPriceItemDefs = criteriaResult.map((row, i) => ({
    품목명: `[${row.phase}] ${row.업무구분}`,
    기간: labor.rows[i].기간 || 1,
    등급별: treatmentFacilityCalc.GRADES.filter((g) => row.grades[g] > 0).map((g) => ({
      등급: g,
      인원: excelLib.formulaCell(laborSheetCellRefSplit(treatmentFacilityCalc.GRADES, g, i), row.grades[g]),
    })),
    조정됨: row.조정됨,
  }));
  excelLib.buildUnitPriceListSheet(wb.addWorksheet("4.일위대가"), {
    items: excelLib.buildUnitPriceItems(unitPriceItemDefs, wageByGrade, TREATMENT_FACILITY_SECTOR_COL),
  });

  const laborSheet = wb.addWorksheet("5.투입인원수 산정");
  excelLib.buildLaborEstimateSheet(laborSheet, { GRADES: treatmentFacilityCalc.GRADES, rows: facilityLaborRows, splitFactors: true });
  excelLib.embedReferenceImages(wb, laborSheet, {
    buffers: readCriteriaImages("treatmentFacility", "투입인원수_산정기준", input.variant),
    startCol: nextFreeCol(laborSheet), row: 0, width: 420, height: 594,
  });

  const factorSheet = wb.addWorksheet(TREATMENT_FACILITY_FACTOR_SHEET);
  const factorSheetResult = excelLib.buildFactorSheet(factorSheet, {
    사업조건,
    적용계수,
    과업별적용: {
      columns: [
        { key: "업무구분", type: "name", header: "업 무 구 분" },
        { key: "환산계수", type: "qty", header: "환산계수" },
        { key: "보정계수", type: "qty", header: "보정계수" },
        { key: "비고", type: "note", header: "비 고" },
        ...treatmentFacilityCalc.GRADES.map((g) => ({ key: `기준_${g}`, type: "qty", header: `${g}\n(기준)` })),
        ...treatmentFacilityCalc.GRADES.map((g) => ({ key: `최종_${g}`, type: "qty", header: `${g}\n(최종)` })),
      ],
      rows: factorRows,
    },
  });
  if (factorSheetResult.과업별시작행 !== 과업별시작행) {
    throw new Error(`"5.투입인원수 산정"이 참조한 행(${과업별시작행})과 실제 "${TREATMENT_FACILITY_FACTOR_SHEET}" 레이아웃이 어긋났다.`);
  }
  excelLib.embedReferenceImages(wb, factorSheet, {
    buffers: readCriteriaImages("treatmentFacility", "환산계수_보정계수", input.variant),
    startCol: nextFreeCol(factorSheet), row: 0, width: 420, height: 594,
  });

  excelLib.buildListSheet(wb.addWorksheet("7.경비"), {
    title: "단   가   산   출   서",
    columns: [
      { key: "항목", type: "name", header: "항 목" },
      { key: "산출내역", type: "spec", header: "산 출 내 역", width: 32 },
      { key: "수량", type: "qty", header: "수 량" },
      { key: "단위", type: "unit", header: "단 위" },
      { key: "단가", type: "amount", header: "단 가" },
      { key: "금액", type: "amount", header: "금 액" },
    ],
    rows: buildDirectExpenseRows(직접경비, ["제출도서 인쇄비", "홍보비", "현장조사 경비"]),
    totalColumns: ["금액"],
  });

  const wageTable = await environmentCalc.fetchWageTableRows(admin.firestore());
  const wageSheet = wb.addWorksheet("8.노임단가");
  excelLib.buildListSheet(wageSheet, {
    title: "노   임   단   가",
    columns: [
      { key: "직종명", type: "name", header: "직 종 명", width: 14 },
      ...["기계설비", "전기", "정보통신", "건설", "환경", "원자력", "기타"].map((f) => ({ key: f, type: "amount", header: f, width: 12 })),
    ],
    rows: wageTable,
    totalColumns: [],
  });
  // 표(직종명+7개 분야, H열까지) 바로 옆 I열에 붙인다 — 인쇄 영역도 이 이미지까지 포함하도록
  // L열까지 넓혀뒀다(excelReportLibrary.js의 applyCleanPrintFrame, "8.노임단가" 전용 여유 4칸
  // 참고, 2027-01-02 사용자 보고).
  excelLib.embedReferenceImage(wb, wageSheet, { buffer: readWageNoticeImage(), col: 8, row: 0, width: 480, height: 679 });

  excelLib.buildEngineeringInsuranceSheet(wb.addWorksheet(TREATMENT_FACILITY_INSURANCE_SHEET), { 견적액: 손해공제비기본값 });

  wb.eachSheet((ws) => excelLib.applyCleanPrintFrame(ws));

  return Buffer.from(await wb.xlsx.writeBuffer());
}

async function buildTreatmentFacilityDirective({ variant, 용역명, 발주기관명, 과업대상지, 시설용량표시, 과업기간표시, 과업기간일수, input, 추가요구사항, 문단수정 }) {
  const templatePath = path.join(__dirname, "serviceBlueprint", "treatmentFacility", "templates", `${variant}.hwpx`);
  const zip = await JSZip.loadAsync(fs.readFileSync(templatePath));
  const sectionNames = Object.keys(zip.files).filter((n) => /^Contents\/section\d+\.xml$/i.test(n));

  const today = new Date().toISOString().slice(0, 10);
  const valueByToken = {
    "용역명": 용역명,
    "날짜": today,
    "발주기관명": 발주기관명,
    "과업대상지": 과업대상지,
    "시설용량": 시설용량표시,
    "공사성격": input.공사성격,
    "시설위치특성": input.시설위치특성,
    "지역특성": input.지역특성,
    "운영특성": input.운영특성,
    "처리특성": input.처리특성,
    "과업기간": 과업기간표시,
  };

  
  let scheduleTableXml = "";
  const tfScheduleCategories = TREATMENT_FACILITY_SCHEDULE_CATEGORIES_BY_VARIANT[variant];
  if (tfScheduleCategories && Number.isFinite(과업기간일수) && 과업기간일수 > 0) {
    ({ xml: scheduleTableXml } = scheduleTableLib.buildScheduleTableXml({
      categories: tfScheduleCategories,
      totalDays: 과업기간일수,
      weights: TREATMENT_FACILITY_SCHEDULE_WEIGHTS_BY_VARIANT[variant],
      usableWidth: LEAKFAMILY_USABLE_WIDTH,
      emptyBorderFillIDRef: "4",
      filledBorderFillIDRef: "5",
      tblBorderFillIDRef: "4",
    }));
  }

  for (const name of sectionNames) {
    let xml = await zip.file(name).async("string");
    xml = applyParagraphEdits(xml, 문단수정);
    xml = applyGenericExtraClauses(xml, 추가요구사항);
    xml = insertAfterParagraphText(xml, "Ⅳ. 예정공정표", scheduleTableXml, { last: true });
    xml = xml.replace(/\{\{([^}]+)\}\}/g, (m, token) => {
      const value = valueByToken[token.trim()];
      return value != null ? escapeXml(value) : m;
    });
    zip.file(name, xml);
  }

  return zip.generateAsync({ type: "nodebuffer" });
}

exports.generateTreatmentFacilityDocuments = onCall({ memory: "512MiB", timeoutSeconds: 60 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const data = request.data || {};
  const 용역명 = String(data.용역명 || "").trim();
  const 발주기관명 = String(data.발주기관명 || "").trim();
  const 과업대상지 = String(data.과업대상지 || "").trim();
  const 과업기간일수 = Number(data.과업기간일수);
  if (!용역명 || !발주기관명 || !과업대상지) {
    throw new HttpsError("invalid-argument", "용역명·발주기관명·과업대상지를 모두 입력해주세요.");
  }
  if (!Number.isFinite(과업기간일수) || 과업기간일수 <= 0) {
    throw new HttpsError("invalid-argument", "과업기간(일수)을 올바르게 입력해주세요.");
  }

  const input = assertTreatmentFacilityInput(data);
  const { criteriaRows, wageByGrade, criteriaResult, labor, statement, ratiosByItem } = await runTreatmentFacilityCalculation(input);
  await consumeGeneration(uid);

  const 시설용량표시 = treatmentFacilityCalc.formatCapacity(input.총시설용량);
  const 과업기간표시 = environmentCalc.formatPeriod(과업기간일수);

  const 추가요구사항 = sanitizeExtraClauses(data.추가요구사항);
  const 문단수정 = sanitizeParagraphEdits(data.문단수정);
  const [xlsxBuf, hwpxBuf] = await Promise.all([
    buildTreatmentFacilityExcel({ 용역명, 발주기관명, 과업대상지, 시설용량표시, 과업기간표시, input, criteriaRows, wageByGrade, criteriaResult, labor, statement, ratiosByItem }),
    buildTreatmentFacilityDirective({ 추가요구사항, 문단수정, variant: input.variant, 용역명, 발주기관명, 과업대상지, 시설용량표시, 과업기간표시, 과업기간일수, input }),
  ]);

  return {
    fileBaseName: 용역명,
    도급예정액: statement.도급예정액,
    statement,
    xlsxBase64: xlsxBuf.toString("base64"),
    hwpxBase64: hwpxBuf.toString("base64"),
  };
});

exports.previewTreatmentFacilityDirective = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const data = request.data || {};
  const 용역명 = String(data.용역명 || "").trim();
  const 발주기관명 = String(data.발주기관명 || "").trim();
  const 과업대상지 = String(data.과업대상지 || "").trim();
  const 과업기간일수 = Number(data.과업기간일수);
  if (!용역명 || !발주기관명 || !과업대상지) {
    throw new HttpsError("invalid-argument", "용역명·발주기관명·과업대상지를 모두 입력해주세요.");
  }
  if (!Number.isFinite(과업기간일수) || 과업기간일수 <= 0) {
    throw new HttpsError("invalid-argument", "과업기간(일수)을 올바르게 입력해주세요.");
  }

  const input = assertTreatmentFacilityInput(data);
  const 시설용량표시 = treatmentFacilityCalc.formatCapacity(input.총시설용량);
  const 과업기간표시 = environmentCalc.formatPeriod(과업기간일수);

  const 추가요구사항 = sanitizeExtraClauses(data.추가요구사항);
  const 문단수정 = sanitizeParagraphEdits(data.문단수정);
  const hwpxBuf = await buildTreatmentFacilityDirective({ 추가요구사항, 문단수정,
    variant: input.variant, 용역명, 발주기관명, 과업대상지, 시설용량표시, 과업기간표시, 과업기간일수, input,
  });
  return { previewText: await extractReadableText(hwpxBuf) };
});

async function prepareTreatmentFacilityItem(rawInput) {
  const input = assertTreatmentFacilityInput(rawInput);
  const { criteriaRows, wageByGrade, criteriaResult, labor } = await runTreatmentFacilityCalculation(input);
  const rows = criteriaRows.map((row, i) => ({
    업무구분: `[${criteriaResult[i].phase}] ${criteriaResult[i].업무구분}`,
    단위: row.단위,
    기간: labor.rows[i].기간 || 1,
    기준grades: row.grades,
    grades: criteriaResult[i].grades,
    적용배율: criteriaResult[i].적용배율,
    환산계수: criteriaResult[i].환산계수,
    보정계수: criteriaResult[i].보정계수,
    비고: `환산계수${row.환산계수 || "없음"}`,
  }));
  const corr = treatmentFacilityCalc.computeCorrectionFactors(input);
  const unitPriceItemDefs = criteriaResult.map((row, i) => ({
    품목명: `[${row.phase}] ${row.업무구분}`,
    기간: labor.rows[i].기간 || 1,
    등급별: treatmentFacilityCalc.GRADES.filter((g) => row.grades[g] > 0).map((g) => ({ 등급: g, 인원: row.grades[g] })),
    조정됨: row.조정됨,
  }));
  return {
    key: "treatmentFacility", label: "하수처리시설 설계",
    GRADES: treatmentFacilityCalc.GRADES, SECTOR_COL: TREATMENT_FACILITY_SECTOR_COL, wageKeyByGrade: {}, wageByGrade,
    rows,
    사업조건: [
      { 항목: "단계", 값: TREATMENT_FACILITY_STAGE_LABELS[input.variant] },
      { 항목: "총 시설용량", 값: treatmentFacilityCalc.formatCapacity(input.총시설용량) },
    ],
    적용계수: [
      { 항목: "보정계수(공사성격)", 값: corr.공사성격 },
      { 항목: "보정계수(시설위치특성)", 값: corr.시설위치특성 },
      { 항목: "보정계수(지역특성)", 값: corr.지역특성 },
      { 항목: "보정계수(운영특성)", 값: corr.운영특성 },
      { 항목: "보정계수(처리특성)", 값: corr.처리특성 },
      { 항목: "보정계수(처리시설수)", 값: corr.처리시설수 },
    ],
    unitPriceItemDefs,
    직접인건비: labor.직접인건비,
    직접경비: (input.rates && input.rates.직접경비) ?? 5000000,
    설명: "하수도법에 따라 하수처리구역 내 하수를 처리하는 하수처리시설을 설계하는 용역",
    referenceImages: { basketFolder: "treatmentFacility", variant: input.variant },
  };
}

// ── 하수관로 설계 대행비 산정 ────────────────────────────────────────────────
// 「하수도설계 표준품셈」(2022.01 공표, 산업통상자원부) 제3장을 그대로 코드로 옮긴 것.
const SEWER_PIPE_STAGE_LABELS = {
  basic: "기본설계",
  detail: "실시설계",
  basic_detail: "기본및실시설계",
};
function sewerPipeVariant(단계) {
  return Object.keys(SEWER_PIPE_STAGE_LABELS).find((k) => SEWER_PIPE_STAGE_LABELS[k] === 단계);
}

function assertSewerPipeInput(data) {
  const d = data || {};
  const variant = sewerPipeVariant(d.단계);
  if (!variant) {
    throw new HttpsError("invalid-argument", `단계를 올바르게 선택해주세요. (${Object.values(SEWER_PIPE_STAGE_LABELS).join("/")})`);
  }
  const num = (v) => Math.max(0, Number(v) || 0);

  const 관로연장 = num(d.관로연장);
  if (관로연장 <= 0) {
    throw new HttpsError("invalid-argument", "관로연장(km)을 올바르게 입력해주세요.");
  }
  const 중계펌프장용량 = num(d.중계펌프장용량);
  const 기술협의횟수 = num(d.기술협의횟수);
  // 인허가지원(환산계수⑤)은 실시설계류에만 있는 업무라, 기본설계에선 질문 자체가 없다.
  const 인허가지원건수 = variant === "basic" ? 0 : num(d.인허가지원건수);

  const CV = sewerPipeCalc.CORR_VALUES;
  for (const key of Object.keys(CV)) {
    if (!(d[key] in CV[key])) {
      throw new HttpsError("invalid-argument", `${key}을(를) 올바르게 선택해주세요. (${Object.keys(CV[key]).join("/")})`);
    }
  }

  return {
    variant,
    단계: d.단계,
    관로연장,
    중계펌프장용량,
    기술협의횟수,
    인허가지원건수,
    관직경: d.관직경,
    배제방식: d.배제방식,
    지역특성: d.지역특성,
    rates: d.rates ? d.rates : {},
    조정항목: sanitizeAdjustments(d.조정항목),
  };
}

async function runSewerPipeCalculation(input) {
  const db = admin.firestore();
  const [criteriaRows, wageByGrade] = await Promise.all([
    sewerPipeCalc.fetchCriteriaRows(db, input.variant),
    sewerPipeCalc.fetchWageByGrade(db),
  ]);
  let criteriaResult = sewerPipeCalc.computeCriteriaResult(criteriaRows, input.variant, input);
  let adjustmentNotes = [];
  let ratiosByItem = {};
  if (input.조정항목 && input.조정항목.length) {
    const baseLabor = sewerPipeCalc.computeLaborCost(criteriaResult, wageByGrade);
    const applied = applyItemAdjustments(criteriaResult, baseLabor.rows, input.조정항목);
    criteriaResult = applied.criteriaResult;
    adjustmentNotes = applied.notes;
    ratiosByItem = applied.ratiosByItem;
  }
  const labor = sewerPipeCalc.computeLaborCost(criteriaResult, wageByGrade);
  const statement = environmentCalc.computeStatement(labor.직접인건비, input.rates);
  return { criteriaRows, wageByGrade, criteriaResult, labor, statement, adjustmentNotes, ratiosByItem };
}

exports.calculateSewerPipeFee = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const input = assertSewerPipeInput(request.data);
  const { criteriaRows, labor, statement, adjustmentNotes } = await runSewerPipeCalculation(input);

  const technicalRows = labor.rows
    .map((r, i) => ({
      phase: r.phase, 업무구분: r.업무구분, 단위: r.단위, grades: r.grades, 기간: r.기간, 계: r.계,
      정의: criteriaRows[i] && criteriaRows[i].정의,
      조정됨: !!r.조정됨, 조정사유: r.조정사유,
    }))
    .filter((r) => r.계 > 0 || r.조정됨);

  return { technicalRows, 직접인건비: labor.직접인건비, statement, adjustmentNotes };
});

const SEWER_PIPE_SECTOR_COL = 5; // 노임단가표 "건설" 열
const SEWER_PIPE_FACTOR_SHEET = "6.보정계수·환산계수 산출";
const SEWER_PIPE_INSURANCE_SHEET = "9.엔지니어링공제비";

async function buildSewerPipeExcel({
  용역명, 발주기관명, 과업대상지, 관로연장표시, 과업기간표시,
  input, criteriaRows, wageByGrade, criteriaResult, labor, statement,
  ratiosByItem = {},
}) {
  const ExcelJS = require("exceljs");

  const factorRows = criteriaRows.map((row, i) => {
    const entry = {
      업무구분: `[${row.phase}] ${row.업무구분}`,
      환산계수: criteriaResult[i].환산계수,
      보정계수: criteriaResult[i].보정계수,
      비고: `환산계수 코드${row.환산계수 || "없음"}`,
    };
    sewerPipeCalc.GRADES.forEach((g) => {
      entry[`기준_${g}`] = row.grades[g] || "";
      entry[`최종_${g}`] = criteriaResult[i].grades[g] || "";
    });
    return entry;
  });

  const 사업조건 = [
    { 항목: "단계", 값: SEWER_PIPE_STAGE_LABELS[input.variant] },
    { 항목: "관로연장", 값: 관로연장표시 },
    { 항목: "중계펌프장 용량", 값: input.중계펌프장용량 > 0 ? `${input.중계펌프장용량.toLocaleString("ko-KR")}㎥/일` : "없음" },
    { 항목: "기술협의 횟수", 값: `${input.기술협의횟수}회` },
    { 항목: "인허가 지원", 값: input.인허가지원건수 > 0 ? `${input.인허가지원건수}건` : "없음" },
  ];
  const corr = sewerPipeCalc.computeCorrectionFactors(input);
  const 적용계수 = [
    { 항목: "보정계수(관직경)", 값: corr.관직경, 설명: input.관직경 },
    { 항목: "보정계수(배제방식)", 값: corr.배제방식, 설명: input.배제방식 },
    { 항목: "보정계수(지역특성)", 값: corr.지역특성, 설명: input.지역특성 },
  ];
  const 과업별시작행 = excelLib.factorSheetTaskStartRow(사업조건.length, 적용계수.length);

  const laborItems = criteriaRows.map((row, i) => ({
    업무구분: `[${row.phase}] ${row.업무구분}`,
    단위: row.단위,
    기간: labor.rows[i].기간 || 1,
    counts: row.grades,
    환산계수: excelLib.formulaCell(`'${SEWER_PIPE_FACTOR_SHEET}'!B${과업별시작행 + i}`, factorRows[i].환산계수),
    보정계수: adjustedFactorCell(`'${SEWER_PIPE_FACTOR_SHEET}'!C${과업별시작행 + i}`, factorRows[i].보정계수, ratiosByItem[row.업무구분]),
    조정됨: ratiosByItem[row.업무구분] != null,
  }));
  const { rows: pipeLaborRows, 직접인건비 } = excelLib.buildLaborRows(laborItems, sewerPipeCalc.GRADES, wageByGrade, SEWER_PIPE_SECTOR_COL, 3, {}, { splitFactors: true });
  const pipeMoneyCol = excelLib.gradeColLetter(sewerPipeCalc.GRADES.length + 4);
  const laborRange = `${pipeMoneyCol}3:${pipeMoneyCol}${2 + laborItems.length}`;

  const { rates } = statement;
  const byType = Object.fromEntries(statement.rows.map((r) => [r.공종, r.금액]));
  const 직접경비 = rates.직접경비;
  const 제경비 = byType["제경비"];
  const 기술료 = byType["기술료"];
  const 소계 = 직접인건비 + 직접경비 + 제경비 + 기술료;
  const 손해공제비기본값 = byType["손해공제비"];
  const 합계 = 소계 + 손해공제비기본값;
  const 부가세 = byType["부가가치세"];
  const 총용역비 = statement.도급예정액;

  const today = new Date();
  const 연도 = `${today.getFullYear()}년`;
  const 작성연월 = `${today.getFullYear()}년 ${today.getMonth() + 1}월`;

  const wb = new ExcelJS.Workbook();

  excelLib.buildCoverPageSheet(wb.addWorksheet("1.설계표지"), { 연도, 용역명, 발주기관명 });

  excelLib.buildSummarySheet(wb.addWorksheet("2.갑지"), {
    용역명,
    작성연월,
    사업위치: 과업대상지,
    사업개요: [`단계 : ${SEWER_PIPE_STAGE_LABELS[input.variant]}`, `관로연장 : ${관로연장표시}`],
    사업기간: 과업기간표시,
    총용역비: excelLib.formulaCell("'3.총괄'!K22", 총용역비),
    순용역비: excelLib.formulaCell("'3.총괄'!K18", 합계),
    부가가치세: excelLib.formulaCell("'3.총괄'!K20", 부가세),
    발주기관명,
  });

  excelLib.buildOverallSheet(wb.addWorksheet("3.총괄"), {
    용역명,
    rows: [
      { label: "1. 직접인건비", 노무비: excelLib.formulaCell(`SUM('5.투입인원수 산정'!${laborRange})`, 직접인건비), 합계금액: excelLib.formulaCell("F4", 직접인건비) },
      { label: "2. 직접경비", 경비금액: excelLib.formulaCell("'7.경비'!F6", 직접경비), 합계금액: excelLib.formulaCell("J6", 직접경비) },
      { label: "3. 제경비", 합계금액: excelLib.formulaCell("K4*110/100", 제경비), 비고: `직접인건비×${rates.제경비율}%` },
      { label: "4. 기술료", 합계금액: excelLib.formulaCell("(K4+K8)*20/100", 기술료), 비고: `(직접인건비+제경비)×${rates.기술료율}%` },
      { label: "소   계", 합계금액: excelLib.formulaCell("SUM(K4:K10)", 소계), bold: true },
      { label: "5. 손해배상공제료", 합계금액: excelLib.formulaCell(`'${SEWER_PIPE_INSURANCE_SHEET}'!B5`, 손해공제비기본값), 비고: "엔지니어링공제조합 견적 반영" },
      { label: "6. 절   사", 합계금액: 0, 비고: "미적용(정책 미정)" },
      { label: "합   계", 합계금액: excelLib.formulaCell("SUM(K12:K16)", 합계), bold: true },
      { label: "7. 부가가치세", 합계금액: excelLib.formulaCell("K18*10/100", 부가세), 비고: `합계×${rates.부가세율}%` },
      { label: "총 용 역 비", 합계금액: excelLib.formulaCell("K18+K20", 총용역비), bold: true },
    ],
  });

  const unitPriceItemDefs = criteriaResult.map((row, i) => ({
    품목명: `[${row.phase}] ${row.업무구분}`,
    기간: labor.rows[i].기간 || 1,
    등급별: sewerPipeCalc.GRADES.filter((g) => row.grades[g] > 0).map((g) => ({
      등급: g,
      인원: excelLib.formulaCell(laborSheetCellRefSplit(sewerPipeCalc.GRADES, g, i), row.grades[g]),
    })),
    조정됨: row.조정됨,
  }));
  excelLib.buildUnitPriceListSheet(wb.addWorksheet("4.일위대가"), {
    items: excelLib.buildUnitPriceItems(unitPriceItemDefs, wageByGrade, SEWER_PIPE_SECTOR_COL),
  });

  const laborSheet = wb.addWorksheet("5.투입인원수 산정");
  excelLib.buildLaborEstimateSheet(laborSheet, { GRADES: sewerPipeCalc.GRADES, rows: pipeLaborRows, splitFactors: true });
  excelLib.embedReferenceImages(wb, laborSheet, {
    buffers: readCriteriaImages("sewerPipe", "투입인원수_산정기준", input.variant),
    startCol: nextFreeCol(laborSheet), row: 0, width: 420, height: 594,
  });

  const factorSheet = wb.addWorksheet(SEWER_PIPE_FACTOR_SHEET);
  const factorSheetResult = excelLib.buildFactorSheet(factorSheet, {
    사업조건,
    적용계수,
    과업별적용: {
      columns: [
        { key: "업무구분", type: "name", header: "업 무 구 분" },
        { key: "환산계수", type: "qty", header: "환산계수" },
        { key: "보정계수", type: "qty", header: "보정계수" },
        { key: "비고", type: "note", header: "비 고" },
        ...sewerPipeCalc.GRADES.map((g) => ({ key: `기준_${g}`, type: "qty", header: `${g}\n(기준)` })),
        ...sewerPipeCalc.GRADES.map((g) => ({ key: `최종_${g}`, type: "qty", header: `${g}\n(최종)` })),
      ],
      rows: factorRows,
    },
  });
  if (factorSheetResult.과업별시작행 !== 과업별시작행) {
    throw new Error(`"5.투입인원수 산정"이 참조한 행(${과업별시작행})과 실제 "${SEWER_PIPE_FACTOR_SHEET}" 레이아웃이 어긋났다.`);
  }
  excelLib.embedReferenceImages(wb, factorSheet, {
    buffers: readCriteriaImages("sewerPipe", "환산계수_보정계수", input.variant),
    startCol: nextFreeCol(factorSheet), row: 0, width: 420, height: 594,
  });

  excelLib.buildListSheet(wb.addWorksheet("7.경비"), {
    title: "단   가   산   출   서",
    columns: [
      { key: "항목", type: "name", header: "항 목" },
      { key: "산출내역", type: "spec", header: "산 출 내 역", width: 32 },
      { key: "수량", type: "qty", header: "수 량" },
      { key: "단위", type: "unit", header: "단 위" },
      { key: "단가", type: "amount", header: "단 가" },
      { key: "금액", type: "amount", header: "금 액" },
    ],
    rows: buildDirectExpenseRows(직접경비, ["제출도서 인쇄비", "홍보비", "현장조사 경비"]),
    totalColumns: ["금액"],
  });

  const wageTable = await environmentCalc.fetchWageTableRows(admin.firestore());
  const wageSheet = wb.addWorksheet("8.노임단가");
  excelLib.buildListSheet(wageSheet, {
    title: "노   임   단   가",
    columns: [
      { key: "직종명", type: "name", header: "직 종 명", width: 14 },
      ...["기계설비", "전기", "정보통신", "건설", "환경", "원자력", "기타"].map((f) => ({ key: f, type: "amount", header: f, width: 12 })),
    ],
    rows: wageTable,
    totalColumns: [],
  });
  // 표(직종명+7개 분야, H열까지) 바로 옆 I열에 붙인다 — 인쇄 영역도 이 이미지까지 포함하도록
  // L열까지 넓혀뒀다(excelReportLibrary.js의 applyCleanPrintFrame, "8.노임단가" 전용 여유 4칸
  // 참고, 2027-01-02 사용자 보고).
  excelLib.embedReferenceImage(wb, wageSheet, { buffer: readWageNoticeImage(), col: 8, row: 0, width: 480, height: 679 });

  excelLib.buildEngineeringInsuranceSheet(wb.addWorksheet(SEWER_PIPE_INSURANCE_SHEET), { 견적액: 손해공제비기본값 });

  wb.eachSheet((ws) => excelLib.applyCleanPrintFrame(ws));

  return Buffer.from(await wb.xlsx.writeBuffer());
}

// Ⅳ.예정공정표: 2026-12-28에 세 변형(basic/basic_detail/detail) 전부 과업지시서 표준
// (스킬 "과업지시서(hwpx) 작성 표준")으로 재작성됐다. 중구분은 각 변형 Ⅲ섹션 자체의
// 중분류(= criteria의 "N.M" 앞자리와 동일)를 그대로 쓴다.
const SEWER_PIPE_SCHEDULE_CATEGORIES_BY_VARIANT = {
  basic: ["1. 조사", "2. 기본계획 검토", "3. 기본설계", "4. 기술협의 및 인허가", "5. 성과품 작성"],
  basic_detail: ["1. 조사", "2. 기본계획 검토", "3. 기본설계", "4. 실시설계", "5. 기술협의 및 인허가", "6. 성과품 작성"],
  detail: ["1. 조사", "2. 기본계획 및 기본설계 검토", "3. 실시설계", "4. 기술협의 및 인허가", "5. 성과품 작성"],
};
const SEWER_PIPE_SCHEDULE_WEIGHTS_BY_VARIANT = {
  basic: [10, 20, 40, 15, 15],
  basic_detail: [10, 15, 20, 30, 10, 15],
  detail: [10, 20, 40, 15, 15],
};
// 템플릿(basic.hwpx 등) secPr 기준 usable width = pagePr.width(61200) - margin.left/right(9000×2) = 43200.
const SEWER_PIPE_USABLE_WIDTH = 43200;
async function buildSewerPipeDirective({ variant, 용역명, 발주기관명, 과업대상지, 관로연장표시, 과업기간표시, 과업기간일수, input, 추가요구사항, 문단수정 }) {
  const templatePath = path.join(__dirname, "serviceBlueprint", "sewerPipe", "templates", `${variant}.hwpx`);
  const zip = await JSZip.loadAsync(fs.readFileSync(templatePath));
  const sectionNames = Object.keys(zip.files).filter((n) => /^Contents\/section\d+\.xml$/i.test(n));

  const today = new Date().toISOString().slice(0, 10);
  const valueByToken = {
    "용역명": 용역명,
    "날짜": today,
    "발주기관명": 발주기관명,
    "과업대상지": 과업대상지,
    "관로연장": 관로연장표시,
    "관직경": input.관직경,
    "배제방식": input.배제방식,
    "지역특성": input.지역특성,
    "과업기간": 과업기간표시,
  };

  const scheduleCategories = SEWER_PIPE_SCHEDULE_CATEGORIES_BY_VARIANT[variant];
  let scheduleTableXml = "";
  if (scheduleCategories && Number.isFinite(과업기간일수) && 과업기간일수 > 0) {
    ({ xml: scheduleTableXml } = scheduleTableLib.buildScheduleTableXml({
      categories: scheduleCategories,
      totalDays: 과업기간일수,
      weights: SEWER_PIPE_SCHEDULE_WEIGHTS_BY_VARIANT[variant],
      usableWidth: SEWER_PIPE_USABLE_WIDTH,
      emptyBorderFillIDRef: "4",
      filledBorderFillIDRef: "5",
      tblBorderFillIDRef: "4",
    }));
  }

  for (const name of sectionNames) {
    let xml = await zip.file(name).async("string");
    xml = applyParagraphEdits(xml, 문단수정);
    xml = applyGenericExtraClauses(xml, 추가요구사항);
    xml = insertAfterParagraphText(xml, "Ⅳ. 예정공정표", scheduleTableXml, { last: true });
    xml = xml.replace(/\{\{([^}]+)\}\}/g, (m, token) => {
      const value = valueByToken[token.trim()];
      return value != null ? escapeXml(value) : m;
    });
    zip.file(name, xml);
  }

  return zip.generateAsync({ type: "nodebuffer" });
}

exports.generateSewerPipeDocuments = onCall({ memory: "512MiB", timeoutSeconds: 60 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const data = request.data || {};
  const 용역명 = String(data.용역명 || "").trim();
  const 발주기관명 = String(data.발주기관명 || "").trim();
  const 과업대상지 = String(data.과업대상지 || "").trim();
  const 과업기간일수 = Number(data.과업기간일수);
  if (!용역명 || !발주기관명 || !과업대상지) {
    throw new HttpsError("invalid-argument", "용역명·발주기관명·과업대상지를 모두 입력해주세요.");
  }
  if (!Number.isFinite(과업기간일수) || 과업기간일수 <= 0) {
    throw new HttpsError("invalid-argument", "과업기간(일수)을 올바르게 입력해주세요.");
  }

  const input = assertSewerPipeInput(data);
  const { criteriaRows, wageByGrade, criteriaResult, labor, statement, ratiosByItem } = await runSewerPipeCalculation(input);
  await consumeGeneration(uid);

  const 관로연장표시 = sewerPipeCalc.formatLength(input.관로연장);
  const 과업기간표시 = environmentCalc.formatPeriod(과업기간일수);

  const 추가요구사항 = sanitizeExtraClauses(data.추가요구사항);
  const 문단수정 = sanitizeParagraphEdits(data.문단수정);
  const [xlsxBuf, hwpxBuf] = await Promise.all([
    buildSewerPipeExcel({ 용역명, 발주기관명, 과업대상지, 관로연장표시, 과업기간표시, input, criteriaRows, wageByGrade, criteriaResult, labor, statement, ratiosByItem }),
    buildSewerPipeDirective({ 추가요구사항, 문단수정, variant: input.variant, 용역명, 발주기관명, 과업대상지, 관로연장표시, 과업기간표시, 과업기간일수, input }),
  ]);

  return {
    fileBaseName: 용역명,
    도급예정액: statement.도급예정액,
    statement,
    xlsxBase64: xlsxBuf.toString("base64"),
    hwpxBase64: hwpxBuf.toString("base64"),
  };
});

exports.previewSewerPipeDirective = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const data = request.data || {};
  const 용역명 = String(data.용역명 || "").trim();
  const 발주기관명 = String(data.발주기관명 || "").trim();
  const 과업대상지 = String(data.과업대상지 || "").trim();
  const 과업기간일수 = Number(data.과업기간일수);
  if (!용역명 || !발주기관명 || !과업대상지) {
    throw new HttpsError("invalid-argument", "용역명·발주기관명·과업대상지를 모두 입력해주세요.");
  }
  if (!Number.isFinite(과업기간일수) || 과업기간일수 <= 0) {
    throw new HttpsError("invalid-argument", "과업기간(일수)을 올바르게 입력해주세요.");
  }

  const input = assertSewerPipeInput(data);
  const 관로연장표시 = sewerPipeCalc.formatLength(input.관로연장);
  const 과업기간표시 = environmentCalc.formatPeriod(과업기간일수);

  const 추가요구사항 = sanitizeExtraClauses(data.추가요구사항);
  const 문단수정 = sanitizeParagraphEdits(data.문단수정);
  const hwpxBuf = await buildSewerPipeDirective({ 추가요구사항, 문단수정,
    variant: input.variant, 용역명, 발주기관명, 과업대상지, 관로연장표시, 과업기간표시, 과업기간일수, input,
  });
  return { previewText: await extractReadableText(hwpxBuf) };
});

async function prepareSewerPipeItem(rawInput) {
  const input = assertSewerPipeInput(rawInput);
  const { criteriaRows, wageByGrade, criteriaResult, labor } = await runSewerPipeCalculation(input);
  const rows = criteriaRows.map((row, i) => ({
    업무구분: `[${criteriaResult[i].phase}] ${criteriaResult[i].업무구분}`,
    단위: row.단위,
    기간: labor.rows[i].기간 || 1,
    기준grades: row.grades,
    grades: criteriaResult[i].grades,
    적용배율: criteriaResult[i].적용배율,
    환산계수: criteriaResult[i].환산계수,
    보정계수: criteriaResult[i].보정계수,
    비고: `환산계수${row.환산계수 || "없음"}`,
  }));
  const corr = sewerPipeCalc.computeCorrectionFactors(input);
  const unitPriceItemDefs = criteriaResult.map((row, i) => ({
    품목명: `[${row.phase}] ${row.업무구분}`,
    기간: labor.rows[i].기간 || 1,
    등급별: sewerPipeCalc.GRADES.filter((g) => row.grades[g] > 0).map((g) => ({ 등급: g, 인원: row.grades[g] })),
    조정됨: row.조정됨,
  }));
  return {
    key: "sewerPipe", label: "하수관로 설계",
    GRADES: sewerPipeCalc.GRADES, SECTOR_COL: SEWER_PIPE_SECTOR_COL, wageKeyByGrade: {}, wageByGrade,
    rows,
    사업조건: [
      { 항목: "단계", 값: SEWER_PIPE_STAGE_LABELS[input.variant] },
      { 항목: "관로연장", 값: sewerPipeCalc.formatLength(input.관로연장) },
    ],
    적용계수: [
      { 항목: "보정계수(관직경)", 값: corr.관직경 },
      { 항목: "보정계수(배제방식)", 값: corr.배제방식 },
      { 항목: "보정계수(지역특성)", 값: corr.지역특성 },
    ],
    unitPriceItemDefs,
    직접인건비: labor.직접인건비,
    직접경비: (input.rates && input.rates.직접경비) ?? 5000000,
    설명: "하수도법에 따라 오수·우수를 수집·이송하는 하수관로를 설계하는 용역",
    referenceImages: { basketFolder: "sewerPipe", variant: input.variant },
  };
}

// ── 복합 용역: 여러 품셈을 하나의 산출내역서·과업지시서로 묶기(최대 3개, 2026-12-10) ──────
// 노임단가(8)·보험료(9) 탭은 완전히 공통이고, 제경비(110%)·기술료(20%)·부가세(10%)율이
// 전 품목 공통이라(computeStatement가 어느 바구니에서나 같은 기본값을 쓴다는 걸 확인함),
// "품목별로 매겨서 더한 값"과 "인건비를 전부 합친 다음 한 번에 매긴 값"이 수학적으로
// 같다 — 그래서 품목별 직접인건비·직접경비만 더하고, 제경비 이후는 전체 금액에 한 번만
// computeStatement를 돌리면 된다. 보험료(손해공제비)는 공제조합 실견적을 받기 전까지
// 총금액(소계) 기준 0.432%를 임시 기본값으로 둔다(기존 단일 품목과 동일한 공제율 — 사용자
// 확정, 2026-12-10).
//
// 각 어댑터(prepare*Item)는 "품목 1개분 데이터"만 돌려주고, 실제 엑셀/과업지시서 조립은
// buildCombinedExcel/buildCombinedDirective 하나가 전담한다 — 품목마다 환산계수 공식은
// 다 다르지만(환경은 가/나/다/라 보정, 교통은 공통 α×β, 도로·사후환경·DFS·상수도는 calc.js가
// 이미 적용배율·비고까지 계산해서 criteriaResult에 들고 있음), 결과로 나오는 rows 모양은
// 항상 같다(업무구분/단위/기간/기준grades/grades/적용배율/비고) — 그래서 조립 코드는 가족별로
// 안 갈라도 된다.
const MAX_COMBINED_ITEMS = 3;

// 복합 용역 예정공정표(Ⅳ)의 공용 4단계 — 품목별 "진짜" 세부 중구분(LEAK_DETECTION_SCHEDULE_
// CATEGORIES 등)은 COMBINED_SCHEDULE_PROFILES(buildCombinedDirective 바로 위, 이 파일 뒤쪽에
// 정의 — 각 바구니 상수들이 먼저 선언돼 있어야 참조 가능해서 위치를 그렇게 잡음)가 우선 적용되고,
// 거기 없는 바구니(variant별 객체/함수라 한 번에 못 끌어오는 것들)만 이 공용 4단계로 대체된다
// (2027-01-02 — 예전엔 전 품목에 이 공용 4단계만 무조건 적용해서 "품목 고유 세부단계가 전혀
// 안 보인다"는 문제가 있었음).
const COMBINED_SCHEDULE_CATEGORIES = ["1. 조사", "2. 계획", "3. 설계", "4. 성과품 작성"];
const COMBINED_SCHEDULE_WEIGHTS = [10, 20, 50, 20];

// 복합 용역 과업지시서(Ⅲ. 세부과업지시서)에서 각 품목의 원래 템플릿 파일 경로를 구한다.
// 템플릿 파일명 규칙이 바구니마다 3가지로 갈린다(directive.hwpx 단일 / {variant}.hwpx /
// directive_{variant}.hwpx) — generate*Documents 쪽 templatePath 선언들과 1:1 대조해 분류함.
const COMBINED_SINGLE_TEMPLATE_FOLDERS = new Set([
  "environment", "traffic", "pipecleaning", "leakDetection", "valveInspection",
  "networkMapping", "blockSystemPlanning", "mountainHazardReview",
  "smartGreenIndustrialComplex", "ruralMaintenance",
]);
const COMBINED_DIRECTIVE_VARIANT_PREFIX_FOLDERS = new Set([
  "ruralRestructuring", "electricalEngineering", "infoCommSupervision",
  "railwayDiagnosisSignal", "railwayDiagnosisPower", "railwayDiagnosisComm",
]);
function resolveItemDirectiveTemplatePath(basketFolder, variant) {
  const dir = path.join(__dirname, "serviceBlueprint", basketFolder, "templates");
  if (COMBINED_SINGLE_TEMPLATE_FOLDERS.has(basketFolder)) return path.join(dir, "directive.hwpx");
  if (COMBINED_DIRECTIVE_VARIANT_PREFIX_FOLDERS.has(basketFolder)) return path.join(dir, `directive_${variant}.hwpx`);
  return path.join(dir, `${variant}.hwpx`);
}

// 품목 자신의 템플릿에서 "Ⅲ. OOO 세부 과업지시서" 본문을 그대로 뽑아온다. 2~70번 전 바구니가
// pipecleaning 셸로 서식 통일된 뒤로는 제목 문구는 바구니마다 달라도 "Ⅲ."/"Ⅳ."로 시작하는 건
// 공통이라, 그 사이 문단들을 전부 긁어온다(목차에도 같은 문구가 나오므로 마지막 occurrence를 씀).
// 못 찾으면(템플릿 구조가 예상과 다른 경우) null — 호출부가 품목 설명 한 줄로 안전하게 대체한다.
async function extractItemDetailSection(templatePath) {
  let zip;
  try {
    zip = await JSZip.loadAsync(fs.readFileSync(templatePath));
  } catch {
    return null;
  }
  const sectionNames = Object.keys(zip.files).filter((n) => /^Contents\/section\d+\.xml$/i.test(n));
  let allXml = "";
  for (const name of sectionNames) allXml += await zip.file(name).async("string");

  const paragraphs = extractEditableParagraphs(allXml, { minLength: 0 });
  const heading = findLastParagraphMatching(paragraphs, /^Ⅲ[.\s]/);
  const next = findLastParagraphMatching(paragraphs, /^Ⅳ[.\s]/);
  if (!heading || !next || next.index <= heading.index) return null;
  const body = paragraphs
    .filter((p) => p.index > heading.index && p.index < next.index)
    .map((p) => p.text)
    .filter(Boolean);
  if (!body.length) return null;
  return { headingText: heading.text, paragraphs: body };
}

// 복합 템플릿(environment/directive.hwpx)의 Ⅲ절 전체를 "Ⅲ-1/Ⅲ-2/Ⅲ-3"로 교체할 본문을 만든다.
// 품목 추출이 실패한 경우(extractItemDetailSection이 null)는 품목의 한 줄 설명으로 안전하게 대체.
// headingStyle/bodyStyle은 buildCombinedDirective가 템플릿 자신의 안정적인 문단(Ⅲ.제목/
// 과업기간 선언)에서 그때그때 읽어온 서식 번호다 — "9"/"8"/"34"/"35" 고정 번호 하드코딩은
// 템플릿이 바뀌면 조용히 다른 서식(엉뚱한 글꼴·크기, 자동 글머리표 붙은 문단)으로 깨진다
// (2027-01-02, 사용자가 복합용역 실사용 중 함초롬돋움 15~20pt로 잘못 나오는 것 발견).
function buildCombinedDetailSectionXml(items, extractedByItem, bodyStyle, headingStyle) {
  return items.map((it, i) => {
    const extracted = extractedByItem[i];
    const headingText = `Ⅲ-${i + 1}. ${it.label} 세부 과업지시서`;
    const heading = hwpxBodyParagraph({ ...headingStyle, text: headingText });
    const bodyTexts = extracted && extracted.paragraphs.length
      ? extracted.paragraphs
      : [`(원문 세부 과업지시서를 자동으로 불러오지 못해 요약만 표시합니다) ${it.설명 || ""}`];
    const body = bodyTexts
      .map((t) => hwpxBodyParagraph({ ...bodyStyle, text: t }))
      .join("");
    return heading + body;
  }).join("");
}

// 복합 템플릿 자체의 Ⅲ절(제목+본문)을 통째로 위 조립 결과로 바꿔치기한다. Ⅲ/Ⅳ 제목을 못 찾으면
// (템플릿이 바뀌어 앵커가 어긋난 경우) 원본을 그대로 둔다 — 잘못된 위치에 꽂는 것보다 안전.
function replaceCombinedDetailSection(xml, bodyXml) {
  const paragraphs = extractEditableParagraphs(xml, { minLength: 0 });
  const heading = findLastParagraphMatching(paragraphs, /^Ⅲ[.\s]/);
  const next = findLastParagraphMatching(paragraphs, /^Ⅳ[.\s]/);
  if (!heading || !next || next.start <= heading.end) return xml;
  const paraPrIDRef = (heading.xml.match(/paraPrIDRef="(\d+)"/) || [, "0"])[1];
  const styleIDRef = (heading.xml.match(/styleIDRef="(\d+)"/) || [, "0"])[1];
  const charPrIDRef = (heading.xml.match(/charPrIDRef="(\d+)"/) || [, "0"])[1];
  const newHeadingXml = hwpxBodyParagraph({ paraPrIDRef, styleIDRef, charPrIDRef, text: "Ⅲ. 세부 과업지시서" });
  return xml.slice(0, heading.start) + newHeadingXml + bodyXml + xml.slice(next.start);
}

// 복합 템플릿 Ⅰ.과업개요의 "나. 사업대상지 면적 : {{면적}}" 문단(환경영향평가 템플릿 고유 문구)
// 바로 뒤에 품목별 개요를 나열한다. 품목마다 이미 계산해둔 "사업조건"(엑셀 2번 탭에도 쓰는 것과
// 같은 데이터)을 그대로 재사용 — 숫자를 다시 뽑거나 AI로 요약하지 않고 기존 값을 나열만 한다.
function buildCombinedOverviewXml(anchorParagraph, items) {
  if (!anchorParagraph || !items || !items.length) return "";
  const CIRCLED = ["①", "②", "③"];
  const paraPrIDRef = (anchorParagraph.xml.match(/paraPrIDRef="(\d+)"/) || [, "0"])[1];
  const styleIDRef = (anchorParagraph.xml.match(/styleIDRef="(\d+)"/) || [, "0"])[1];
  const charPrIDRef = (anchorParagraph.xml.match(/charPrIDRef="(\d+)"/) || [, "0"])[1];
  const heading = hwpxBodyParagraph({ paraPrIDRef, styleIDRef, charPrIDRef, text: "2-1. 과업별 개요" });
  const body = items.map((it, i) => {
    const scale = (it.사업조건 || []).map((c) => `${c.항목}: ${c.값}`).join(", ");
    const prefix = CIRCLED[i] || `${i + 1}.`;
    return hwpxBodyParagraph({ paraPrIDRef, styleIDRef, charPrIDRef, text: `   ${prefix} ${it.label} — ${scale}` });
  }).join("");
  return heading + body;
}

// 품목 자신의 템플릿에서 Ⅰ.과업개요의 "3.과업목적" 원문을 통째로 뽑아온다 — 품목마다 근거 법령·
// 조항·목적 서술이 전부 다르다. "4.과업내용"이 시작되기 직전까지를 구간으로 잡는다(환경 템플릿은
// 헤딩과 본문이 별도 문단이지만, 바구니에 따라 "3. 과업목적 : ~"처럼 한 줄에 붙어있을 수도 있어
// 헤딩 줄 자체의 꼬리 텍스트도 같이 긁어온다). 못 찾으면 null(호출부가 품목 설명으로 대체).
async function extractItemPurposeText(templatePath) {
  let zip;
  try {
    zip = await JSZip.loadAsync(fs.readFileSync(templatePath));
  } catch {
    return null;
  }
  const sectionNames = Object.keys(zip.files).filter((n) => /^Contents\/section\d+\.xml$/i.test(n));
  let allXml = "";
  for (const name of sectionNames) allXml += await zip.file(name).async("string");
  const paragraphs = extractEditableParagraphs(allXml, { minLength: 0 });
  const start = findLastParagraphMatching(paragraphs, /^\s*3\.\s*과업목적/);
  const end = findLastParagraphMatching(paragraphs, /^\s*4\.\s*과업내용/);
  if (!start || !end || end.index <= start.index) return null;
  const body = paragraphs
    .filter((p) => p.index >= start.index && p.index < end.index)
    .map((p) => p.text.replace(/^\s*3\.\s*과업목적\s*[:：]?\s*/, "").trim())
    .filter(Boolean);
  return body.length ? body.join(" ") : null;
}

// 품목별 과업목적 원문을 모아 "본 과업은 「OO법」 제OO조 및 「OO법」 제OO조에 따라 ~"형태로, 근거
// 법령은 전부 보존하면서 목적 서술은 5줄 이내로 압축해 병합한다(사용자 지시, 2027-01-01). 실패하면
// null을 돌려줘서 호출부가 품목별 나열로 대체하게 한다(mergeCombinedGuidelines와 같은 안전장치).
async function mergeCombinedPurpose(items, purposeTextsByItem) {
  const sections = items.map((it, i) => `【${it.label}】\n${purposeTextsByItem[i] || it.설명 || ""}`).join("\n\n");

  try {
    const OpenAI = require("openai");
    const openai = new OpenAI({ apiKey: ONEPORT_API_KEY.value(), baseURL: ONEPORT_BASE_URL });
    const completion = await openai.chat.completions.create({
      model: "claude-haiku-5-5",
      response_format: { type: "json_object" },
      messages: [
        {
          role: "system",
          content:
            "너는 여러 용역을 하나로 묶은 과업지시서의 '과업목적'을 작성하는 공무원 보조 도구다. " +
            "아래는 결합된 품목 각각의 과업목적 원문이다. 규칙: (1) 각 품목 원문에 나오는 근거 법령과 " +
            "조항(예: 「OO법」 제OO조)은 절대 빠뜨리지 말고 전부 모아 '본 과업은 「OO법」 제OO조 및 " +
            "「OO법」 제OO조에 따라'처럼 문장 서두에 적을 것. (2) 그 뒤에 각 품목의 목적을 자연스럽게 " +
            "섞어 서술할 것. (3) 전체 5줄(문장)을 넘기지 말 것. (4) 원문에 없는 내용을 지어내지 말 것. " +
            "(5) 번호·불릿 기호는 붙이지 말 것(문서에 넣을 때 따로 붙인다). " +
            '응답은 반드시 {"lines": ["문장1", "문장2", ...]} 형태의 JSON으로만 답하라(최대 5개).',
        },
        { role: "user", content: sections },
      ],
    });
    const parsed = JSON.parse(completion.choices[0].message.content);
    const merged = Array.isArray(parsed.lines)
      ? parsed.lines.map((v) => String(v).trim()).filter(Boolean).slice(0, 5)
      : [];
    return merged.length ? merged : null;
  } catch {
    return null;
  }
}

function buildCombinedPurposeBodyXml(lines, bodyStyle) {
  return lines
    .map((t) => hwpxBodyParagraph({ ...bodyStyle, text: `  ${t}` }))
    .join("");
}

// Ⅰ.과업개요의 "3.과업목적" 헤딩 바로 다음 문단(들)을 병합된 목적 문장으로 바꿔치운다. 헤딩
// 자체는 그대로 두고(이미 중립 문구) 그 아래 본문만 교체한다. 앵커를 못 찾으면 원본 유지.
function replaceCombinedPurposeSection(xml, bodyXml) {
  const paragraphs = extractEditableParagraphs(xml, { minLength: 0 });
  const start = findLastParagraphMatching(paragraphs, /^\s*3\.\s*과업목적/);
  const end = findLastParagraphMatching(paragraphs, /^\s*4\.\s*과업내용/);
  if (!start || !end || end.index <= start.index || end.start <= start.end) return xml;
  return xml.slice(0, start.end) + bodyXml + xml.slice(end.start);
}

// Ⅰ.과업개요의 "4. 과업내용 : OOO 1식"처럼 헤딩과 내용이 한 줄에 붙어있는 문단을 헤딩만 남기고
// (꼬리의 ": OOO 1식" 삭제) 그 뒤에 품목별 개조식 한 줄 요약을 붙인다. 품목의 기존 "설명" 필드를
// 그대로 재사용하므로 AI 호출이 없고 실패할 일도 없다(사용자 지시, 2027-01-01). 앵커를 못 찾으면
// 원본 유지.
function replaceCombinedContentSection(xml, items) {
  const paragraphs = extractEditableParagraphs(xml, { minLength: 0 });
  const start = findLastParagraphMatching(paragraphs, /^\s*4\.\s*과업내용/);
  if (!start) return xml;
  const paraPrIDRef = (start.xml.match(/paraPrIDRef="(\d+)"/) || [, "0"])[1];
  const styleIDRef = (start.xml.match(/styleIDRef="(\d+)"/) || [, "0"])[1];
  const charPrIDRef = (start.xml.match(/charPrIDRef="(\d+)"/) || [, "0"])[1];
  const numPrefix = (start.text.match(/^\s*(\d+\.\s*과업내용)/) || ["", "4. 과업내용"])[1].trim();
  const headingXml = hwpxBodyParagraph({ paraPrIDRef, styleIDRef, charPrIDRef, text: numPrefix });
  const bodyXml = items
    .map((it) => hwpxBodyParagraph({ paraPrIDRef, styleIDRef, charPrIDRef, text: `   - ${it.label}: ${it.설명 || ""}` }))
    .join("");
  return xml.slice(0, start.start) + headingXml + bodyXml + xml.slice(start.end);
}

// 품목 자신의 템플릿에서 "N. 과업시 일반사항"부터 Ⅱ절이 끝나는 지점(Ⅲ 시작 직전)까지 전부
// 뽑아온다 — 일반지침·세부지침뿐 아니라 보험가입·안전관리·환경관리·민원관리·하도급관리·품질관리·
// 저작권및보안까지 포함(2026-12-31, §54 Ⅱ절 확대 결정). 바구니마다 이 구간의 하위 항목 수·번호가
// 다르지만(예: 전기설비진단은 "세부지침"이 없음) "과업시 일반사항" 헤딩과 "Ⅲ." 헤딩은 모든 바구니에
// 공통이라 그 사이 전체를 통으로 잡으면 항상 맞는다. Ⅱ/Ⅲ 사이로 범위를 제한해 목차 쪽의 동명
// 문구와 섞이지 않게 한다. 못 찾으면 null(호출부가 품목 설명으로 대체).
async function extractItemGeneralGuideline(templatePath) {
  let zip;
  try {
    zip = await JSZip.loadAsync(fs.readFileSync(templatePath));
  } catch {
    return null;
  }
  const sectionNames = Object.keys(zip.files).filter((n) => /^Contents\/section\d+\.xml$/i.test(n));
  let allXml = "";
  for (const name of sectionNames) allXml += await zip.file(name).async("string");
  const paragraphs = extractEditableParagraphs(allXml, { minLength: 0 });
  const secII = findLastParagraphMatching(paragraphs, /^Ⅱ[.\s]/);
  const secIII = findLastParagraphMatching(paragraphs, /^Ⅲ[.\s]/);
  if (!secII || !secIII || secIII.index <= secII.index) return null;
  const start = paragraphs.find((p) => p.index > secII.index && p.index < secIII.index && /과업시\s*일반사항/.test(p.text));
  if (!start) return null;
  const body = paragraphs.filter((p) => p.index > start.index && p.index < secIII.index).map((p) => p.text).filter(Boolean);
  return body.length ? body : null;
}

// 품목마다 겹치는 Ⅱ절 전체(과업시일반사항·일반지침·세부지침·보험가입·안전관리·환경관리·민원관리·
// 하도급관리·품질관리·저작권및보안 — 과업범위는 이미 "4-1."에서 따로 다루니 제외)를 AI로 한 번에
// 병합한다(2026-12-31, §54 Ⅱ절 확대 결정). 핵심은 "설계" 계열 품목끼리는 이 항목들이 거의
// 겹치지만 "진단/조사" 계열 품목(전기설비진단 등)은 활선 근접 감전예방처럼 다른 품목엔 없는 고유
// 안전수칙이 있어서, 겹치는 항목은 합치되 품목 고유 항목은 절대 누락하면 안 된다는 점. 확인 절차
// 없이 바로 반영하되(사용자 지시, 2026-12-30 — "일일히 허락받을 필요 없다"), 실패하면 null을
// 돌려줘서 호출부가 결정론적 나열(병합 없이 품목별로 그대로 이어붙이기)로 대체하게 한다.
async function mergeCombinedGuidelines(items, guidelineTextsByItem) {
  const sections = items.map((it, i) => {
    const texts = guidelineTextsByItem[i];
    const body = (texts && texts.length ? texts : [it.설명 || ""]).join("\n");
    return `【${it.label}】\n${body}`;
  }).join("\n\n");

  try {
    const OpenAI = require("openai");
    const openai = new OpenAI({ apiKey: ONEPORT_API_KEY.value(), baseURL: ONEPORT_BASE_URL });
    const completion = await openai.chat.completions.create({
      model: "claude-haiku-5-5",
      response_format: { type: "json_object" },
      messages: [
        {
          role: "system",
          content:
            "너는 여러 용역을 하나로 묶은 과업지시서를 작성하는 공무원 보조 도구다. 아래는 결합된 " +
            "품목 각각의 '과업시 일반사항부터 저작권 및 보안까지'(일반지침·세부지침·보험가입·" +
            "안전관리·환경관리·민원관리·하도급관리·품질관리 등 포함) 원문이다. 품목마다 겹치는 " +
            "보일러플레이트 문구는 하나로 합치되, 품목별로 실제 내용이 다른 항목(예: 특정 품목에만 " +
            "있는 고유 안전수칙·관리요령)은 절대 누락하지 말고 전부 보존해 빠짐없이 정리하라. " +
            "규칙: (1) 원문에 없는 내용을 지어내지 말 것. (2) 각 줄은 완결된 공문서체 문장으로 끝낼 " +
            "것(번호·불릿 기호는 붙이지 말 것 — 문서에 넣을 때 따로 붙인다). (3) 최대 100줄. " +
            '응답은 반드시 {"items": ["문장1", "문장2", ...]} 형태의 JSON으로만 답하라.',
        },
        { role: "user", content: sections },
      ],
    });
    const parsed = JSON.parse(completion.choices[0].message.content);
    const merged = Array.isArray(parsed.items)
      ? parsed.items.map((v) => String(v).trim()).filter(Boolean).slice(0, 100)
      : [];
    return merged.length ? merged : null;
  } catch {
    return null;
  }
}

// "- 문장" flat bullet 대신 "2-1) 문장" 식으로 번호를 매긴다(2027-01-02, 사용자 지시) —
// 과업범위의 "가,나" 레터링과 같은 통일감을 주면서도, 가~하(14개) 한도에 안 걸리게 이 문서
// 안에 이미 있는 "2-1.과업별 개요"와 같은 번호 체계를 재사용한다. numPrefix는 "N.과업시
// 일반사항" 헤딩이 실제로 몇 번인지(셸마다 다름)를 그대로 따른다.
function buildCombinedGuidelineBodyXml(lines, bodyStyle, numPrefix) {
  const body = lines
    .map((t, i) => hwpxBodyParagraph({ ...bodyStyle, text: `   ${numPrefix}-${i + 1}) ${t}` }))
    .join("");
  return body;
}

// 공통 틀(environment) 자신의 Ⅱ절 안 "N. 과업시 일반사항"부터 Ⅱ절 끝(Ⅲ 시작 직전)까지 구간을
// 통째로 병합 결과로 바꿔치기한다(2026-12-31, §54 Ⅱ절 확대 결정 — extractItemGeneralGuideline과
// 같은 범위). 앵커를 못 찾으면(템플릿이 바뀐 경우) 원본을 그대로 둔다. 헤딩 제목은 "결합 용역"
// 같은 티를 내지 않고 그냥 "N. 일반사항"으로 둬서 보통 과업지시서처럼 보이게 한다(사용자 지시,
// 2026-12-31).
function replaceCombinedGuidelineSection(xml, bodyXml) {
  const paragraphs = extractEditableParagraphs(xml, { minLength: 0 });
  const secII = findLastParagraphMatching(paragraphs, /^Ⅱ[.\s]/);
  const secIII = findLastParagraphMatching(paragraphs, /^Ⅲ[.\s]/);
  if (!secII || !secIII || secIII.index <= secII.index) return xml;
  const start = paragraphs.find((p) => p.index > secII.index && p.index < secIII.index && /과업시\s*일반사항/.test(p.text));
  if (!start) return xml;
  const endPos = secIII.start;
  if (endPos <= start.end) return xml;
  const paraPrIDRef = (start.xml.match(/paraPrIDRef="(\d+)"/) || [, "0"])[1];
  const styleIDRef = (start.xml.match(/styleIDRef="(\d+)"/) || [, "0"])[1];
  const charPrIDRef = (start.xml.match(/charPrIDRef="(\d+)"/) || [, "0"])[1];
  const numPrefix = (start.text.match(/^(\d+\.\s*)/) || ["", ""])[1];
  const newHeadingXml = hwpxBodyParagraph({ paraPrIDRef, styleIDRef, charPrIDRef, text: `${numPrefix}일반사항` });
  return xml.slice(0, start.start) + newHeadingXml + bodyXml + xml.slice(endPos);
}

async function prepareEnvironmentItem(rawInput) {
  const input = assertEnvInput(rawInput);
  const { criteriaRows, wageByGrade, criteriaResult, labor } = await runEnvironmentCalculation(input);
  const factor가 = input.corrections.가 === "1등급권역및별도관리지역" ? 1.2 : 1.0;
  const factor나 = input.corrections.나 ? 2.0 : 1.0;
  const factor다 = input.corrections.다 ? 1.15 : 1.0;
  const factor라 = input.corrections.라 ? 1.4 : 1.0;
  const rows = criteriaRows.map((row, i) => {
    let multiplier = criteriaResult[i].α1;
    const notes = [];
    if (row.보정가) { multiplier *= factor가; notes.push(`가×${factor가}`); }
    if (row.보정나) { multiplier *= factor나; notes.push(`나×${factor나}`); }
    if (row.보정다) { multiplier *= factor다; notes.push(`다×${factor다}`); }
    if (row.보정라) { multiplier *= factor라; notes.push(`라×${factor라}`); }
    return {
      업무구분: row.업무구분,
      단위: row.단위 || "",
      기간: labor.rows[i].기간 || 1,
      기준grades: row.grades,
      grades: criteriaResult[i].grades,
      적용배율: Math.round(multiplier * 1e6) / 1e6,
      환산계수: criteriaResult[i].환산계수,
      보정계수: criteriaResult[i].보정계수,
      비고: notes.join(" + ") || "보정 없음",
    };
  });
  const unitPriceItemDefs = criteriaResult.map((row, i) => ({
    품목명: row.업무구분,
    기간: labor.rows[i].기간 || 1,
    등급별: environmentCalc.GRADES.filter((g) => row.grades[g] > 0).map((g) => ({ 등급: g, 인원: row.grades[g] })),
  }));
  return {
    key: "environment", label: "소규모 환경영향평가",
    GRADES: environmentCalc.GRADES, SECTOR_COL: 6, wageKeyByGrade: {}, wageByGrade,
    rows,
    사업조건: [
      { 항목: "사업면적", 값: environmentCalc.formatArea(input.area) },
      { 항목: "등급권역(가)", 값: input.corrections.가 },
      { 항목: "나 대상여부", 값: input.corrections.나 ? "대상" : "미대상" },
      { 항목: "다 대상여부", 값: input.corrections.다 ? "대상" : "미대상" },
      { 항목: "라 대상여부", 값: input.corrections.라 ? "대상" : "미대상" },
    ],
    적용계수: [
      { 항목: "보정가 배율", 값: factor가, 설명: `등급권역: ${input.corrections.가}` },
      { 항목: "보정나 배율", 값: factor나 },
      { 항목: "보정다 배율", 값: factor다 },
      { 항목: "보정라 배율", 값: factor라 },
    ],
    unitPriceItemDefs,
    직접인건비: labor.직접인건비,
    직접경비: (input.rates && input.rates.직접경비) ?? 5000000,
    설명: "일정 규모 이상의 개발사업이 주변 환경에 미치는 영향을 평가하는 용역",
    referenceImages: { basketFolder: "environment", variant: null },
  };
}

async function prepareTrafficItem(rawInput) {
  const input = assertTrafficInput(rawInput);
  const { criteriaRows, wageByGrade, criteriaResult, labor, alphaBeta } = await runTrafficCalculation(input);
  const rows = criteriaRows.map((row, i) => {
    const included = criteriaResult[i].포함;
    const multiplier = included ? alphaBeta : 0;
    return {
      업무구분: `${row.업무구분} - ${row.세부항목}`,
      단위: "",
      기간: labor.rows[i].기간 || 1,
      기준grades: row.grades,
      grades: criteriaResult[i].grades,
      적용배율: Math.round(multiplier * 1e6) / 1e6,
      비고: included ? `공통배율 α×β=${alphaBeta}` : "선택 항목 — 미포함",
    };
  });
  const unitPriceItemDefs = criteriaResult.map((row, i) => ({
    품목명: `${row.업무구분} - ${row.세부항목}`,
    기간: labor.rows[i].기간 || 1,
    등급별: trafficCalc.GRADES.filter((g) => row.grades[g] > 0).map((g) => ({ 등급: g, 인원: row.grades[g] })),
  }));
  return {
    key: "traffic", label: "교통영향평가",
    GRADES: trafficCalc.GRADES, SECTOR_COL: 5,
    wageKeyByGrade: { 보조: trafficCalc.BOJO_WAGE_PROXY_GRADE }, wageByGrade,
    rows,
    사업조건: [
      { 항목: "용도", 값: input.건축물용도 },
      { 항목: "사업규모(연면적)", 값: environmentCalc.formatArea(input.사업면적) },
      { 항목: "지역구분", 값: input.region },
      { 항목: "약식 교통영향평가 여부", 값: input.약식 ? "약식" : "정식" },
    ],
    적용계수: [{ 항목: "공통배율 α×β", 값: alphaBeta, 설명: "모든 과업에 동일 적용" }],
    unitPriceItemDefs,
    직접인건비: labor.직접인건비,
    직접경비: (input.rates && input.rates.직접경비) ?? 5000000,
    설명: "개발사업·건축물이 주변 교통에 미치는 영향을 분석하는 용역",
    referenceImages: { basketFolder: "traffic", variant: null },
  };
}

async function preparePipeCleaningItem(rawInput) {
  const input = assertPipeCleaningInput(rawInput);
  const { criteriaRows, wageByGrade, criteriaResult, labor } = await runPipeCleaningCalculation(input);
  const RULE_LABEL = { 1: "규칙1(L/300)", 2: "규칙2((L/300)^0.7)" };
  const D = pipeCleaningCalc.diameterFactor(input.관경);
  const methodFactor = pipeCleaningCalc.METHOD_FACTOR[input.적용공법];
  const rows = criteriaRows.map((row, i) => {
    const notes = [`환산계수 ${RULE_LABEL[row.환산계수] || row.환산계수}`];
    let multiplier = criteriaResult[i].α;
    if (row.보정관경) { multiplier *= D; notes.push(`관경보정×${D}`); }
    const methodApplies =
      (input.적용공법 === "플러싱" && row.보정플러싱) ||
      (input.적용공법 === "피그및맥동류세척" && row.보정피그맥동류) ||
      (input.적용공법 === "기타공법" && row.보정기타공법);
    if (methodApplies) { multiplier *= methodFactor; notes.push(`공법보정×${methodFactor}`); }
    return {
      업무구분: `${row.업무구분} - ${row.세부항목}`,
      단위: row.단위,
      기간: labor.rows[i].기간 || 1,
      기준grades: row.grades,
      grades: criteriaResult[i].grades,
      적용배율: Math.round(multiplier * 1e6) / 1e6,
      환산계수: criteriaResult[i].환산계수,
      보정계수: criteriaResult[i].보정계수,
      비고: notes.join(" + "),
    };
  });
  const unitPriceItemDefs = criteriaResult.map((row, i) => ({
    품목명: `${row.업무구분} ${row.세부항목}`,
    기간: labor.rows[i].기간 || 1,
    등급별: pipeCleaningCalc.GRADES.filter((g) => row.grades[g] > 0).map((g) => ({ 등급: g, 인원: row.grades[g] })),
    조정됨: row.조정됨,
  }));
  return {
    key: "pipecleaning", label: "상수도관망 세척",
    GRADES: pipeCleaningCalc.GRADES, SECTOR_COL: 5, wageKeyByGrade: {}, wageByGrade,
    rows,
    사업조건: [
      { 항목: "세척연장", 값: pipeCleaningCalc.formatLength(input.세척연장) },
      { 항목: "관경", 값: `${input.관경}mm` },
      { 항목: "적용공법", 값: input.적용공법 },
    ],
    적용계수: [
      { 항목: "관경보정계수 D", 값: D },
      { 항목: `공법보정계수(${input.적용공법})`, 값: methodFactor },
    ],
    unitPriceItemDefs,
    직접인건비: labor.직접인건비,
    직접경비: (input.rates && input.rates.직접경비) ?? 5000000,
    설명: "노후 상수도관 내부를 세척해 수질을 개선하는 용역",
    referenceImages: { basketFolder: "pipecleaning", variant: null },
  };
}

async function preparePostEiaItem(rawInput) {
  const input = assertPostEiaInput(rawInput);
  const { criteriaRows, wageByGrade, criteriaResult, labor, threshold } = await runPostEiaCalculation(input);
  const rows = criteriaRows.map((row, i) => ({
    업무구분: criteriaResult[i].업무구분,
    단위: row.단위,
    기간: labor.rows[i].기간 || 1,
    기준grades: row.grades,
    grades: criteriaResult[i].grades,
    적용배율: criteriaResult[i].적용배율,
    환산계수: criteriaResult[i].환산계수,
    보정계수: criteriaResult[i].보정계수,
    비고: criteriaResult[i].비고,
  }));
  const 규모표시 = postEiaCalc.formatScale(input.variant, input.scale);
  const unitPriceItemDefs = criteriaResult.map((row, i) => ({
    품목명: row.업무구분,
    기간: labor.rows[i].기간 || 1,
    등급별: postEiaCalc.GRADES.filter((g) => row.grades[g] > 0).map((g) => ({ 등급: g, 인원: row.grades[g] })),
    조정됨: row.조정됨,
  }));
  return {
    key: "post_eia", label: "사후환경영향조사",
    GRADES: postEiaCalc.GRADES, SECTOR_COL: 5, wageKeyByGrade: {}, wageByGrade,
    rows,
    사업조건: [
      { 항목: "사업유형", 값: input.사업유형 },
      { 항목: "진행단계", 값: input.진행단계 },
      { 항목: "업종코드(부록Ⅱ)", 값: `${input.업종코드} (${threshold.example})` },
      { 항목: input.사업유형 === "면사업" ? "대상면적" : "노선연장(신설+0.4×확장)", 값: 규모표시 },
    ],
    적용계수: [
      { 항목: "조사기간(Dy, 년)", 값: input.조사기간 },
      { 항목: "조사횟수(Nap, 회/년)", 값: input.조사횟수 },
      { 항목: "생태ㆍ자연도 등급 배수", 값: input.등급 === "1등급" ? 1.2 : 1.0, 설명: input.등급 },
    ],
    unitPriceItemDefs,
    직접인건비: labor.직접인건비,
    직접경비: (input.rates && input.rates.직접경비) ?? 5000000,
    설명: "환경영향평가를 받은 사업을 착공·준공 이후 추적 조사하는 용역",
    referenceImages: { basketFolder: "postEnvironmentalMonitoring", variant: input.variant },
  };
}

async function prepareDfsItem(rawInput) {
  const input = assertDfsInput(rawInput);
  const { criteriaRows, wageByGrade, criteriaResult, labor, facilityType } = await runDfsCalculation(input);
  const rows = criteriaRows.map((row, i) => ({
    업무구분: criteriaResult[i].업무구분,
    단위: row.단위,
    기간: labor.rows[i].기간 || 1,
    기준grades: row.grades,
    grades: criteriaResult[i].grades,
    적용배율: criteriaResult[i].적용배율,
    환산계수: criteriaResult[i].환산계수,
    보정계수: criteriaResult[i].보정계수,
    비고: criteriaResult[i].비고,
  }));
  const unitPriceItemDefs = criteriaResult.map((row, i) => ({
    품목명: row.업무구분,
    기간: labor.rows[i].기간 || 1,
    등급별: dfsCalc.GRADES.filter((g) => row.grades[g] > 0).map((g) => ({ 등급: g, 인원: row.grades[g] })),
    조정됨: row.조정됨,
  }));
  return {
    key: "design_safety_review", label: "설계의 안전성 검토",
    GRADES: dfsCalc.GRADES, SECTOR_COL: 5, wageKeyByGrade: {}, wageByGrade,
    rows,
    사업조건: [
      { 항목: "분야", 값: input.분야 },
      { 항목: "공사비", 값: dfsCalc.formatConstructionCost(input.공사비) },
      { 항목: "시설물의 종류", 값: `${facilityType.label} (${facilityType.난이도})` },
      { 항목: "교육 및 협의 횟수", 값: `${input.교육협의횟수}회` },
    ],
    적용계수: [{ 항목: "시설물유형 배수(㉮)", 값: facilityType.배수, 설명: facilityType.난이도 }],
    unitPriceItemDefs,
    직접인건비: labor.직접인건비,
    직접경비: (input.rates && input.rates.직접경비) ?? 5000000,
    설명: "건설공사 설계 단계에서 안전성(DFS)을 검토하는 용역",
    referenceImages: { basketFolder: "designSafetyReview", variant: input.variant },
  };
}

async function prepareWaterworksItem(rawInput) {
  const input = assertWaterworksInput(rawInput);
  const { criteriaRows, wageByGrade, criteriaResult, labor } = await runWaterworksCalculation(input);
  const rows = criteriaRows.map((row, i) => ({
    업무구분: `[${criteriaResult[i].phase}] ${criteriaResult[i].업무구분}`,
    단위: row.단위,
    기간: labor.rows[i].기간 || 1,
    기준grades: row.grades,
    grades: criteriaResult[i].grades,
    적용배율: criteriaResult[i].적용배율,
    환산계수: criteriaResult[i].환산계수,
    보정계수: criteriaResult[i].보정계수,
    비고: `환산계수${row.환산계수 || "없음"}`,
  }));
  const corr = waterworksCalc.computeCorrectionFactors(input);
  const unitPriceItemDefs = criteriaResult.map((row, i) => ({
    품목명: `[${row.phase}] ${row.업무구분}`,
    기간: labor.rows[i].기간 || 1,
    등급별: waterworksCalc.GRADES.filter((g) => row.grades[g] > 0).map((g) => ({ 등급: g, 인원: row.grades[g] })),
    조정됨: row.조정됨,
  }));
  return {
    key: "waterworks", label: "상수도",
    GRADES: waterworksCalc.GRADES, SECTOR_COL: 5, wageKeyByGrade: {}, wageByGrade,
    rows,
    사업조건: [
      { 항목: "단계", 값: WATERWORKS_STAGE_LABELS[input.variant] },
      { 항목: "시설용량", 값: waterworksCalc.formatCapacity(waterworksCalc.deriveCapacity(input)) },
      { 항목: "관로연장", 값: waterworksCalc.formatLength(input.관로연장) },
      { 항목: "공사종류", 값: input.공사종류 },
    ],
    적용계수: [
      { 항목: "보정계수(공사성격)", 값: corr.공사성격 },
      { 항목: "보정계수(지역특성)", 값: corr.지역특성 },
      { 항목: "보정계수(관경)", 값: corr.관경 },
      { 항목: "보정계수(수종)", 값: corr.수종 },
      { 항목: "보정계수(공사종류)", 값: corr.공사종류 },
    ],
    unitPriceItemDefs,
    직접인건비: labor.직접인건비,
    직접경비: (input.rates && input.rates.직접경비) ?? 5000000,
    설명: "정수장·배수지·가압장·관로 등 상수도 시설을 설계하는 용역",
    referenceImages: { basketFolder: "waterworks", variant: input.variant },
  };
}

async function prepareRoadItem(rawInput) {
  const input = assertRoadInput(rawInput);
  const { criteriaRows, wageByGrade, criteriaResult, labor } = await runRoadCalculation(input);
  const rows = criteriaRows.map((row, i) => ({
    업무구분: criteriaResult[i].세부항목 ? `[${row.phase}] ${criteriaResult[i].업무구분} - ${criteriaResult[i].세부항목}` : `[${row.phase}] ${criteriaResult[i].업무구분}`,
    단위: row.단위,
    기간: labor.rows[i].기간 || 1,
    기준grades: row.grades,
    grades: criteriaResult[i].grades,
    적용배율: criteriaResult[i].적용배율,
    환산계수: criteriaResult[i].환산계수,
    보정계수: criteriaResult[i].보정계수,
    비고: criteriaResult[i].비고 || `환산계수 ${row.환산계수 || "없음"}`,
  }));
  const corr = roadCalc.computeCorrectionFactors(input.variant, input);
  const unitPriceItemDefs = criteriaResult.map((row, i) => ({
    품목명: row.세부항목 ? `[${row.phase}] ${row.업무구분} ${row.세부항목}` : `[${row.phase}] ${row.업무구분}`,
    기간: labor.rows[i].기간 || 1,
    등급별: roadCalc.GRADES.filter((g) => row.grades[g] > 0).map((g) => ({ 등급: g, 인원: row.grades[g] })),
    조정됨: row.조정됨,
  }));
  return {
    key: "road", label: "도로",
    GRADES: roadCalc.GRADES, SECTOR_COL: 5, wageKeyByGrade: {}, wageByGrade,
    rows,
    사업조건: [
      { 항목: "단계", 값: ROAD_STAGE_LABELS[input.variant] },
      { 항목: "노선연장", 값: roadCalc.formatLength(input.노선연장) },
      { 항목: "도로등급", 값: input.도로등급 },
      { 항목: "차로수", 값: input.차로수 },
    ],
    적용계수: Object.keys(corr).map((key) => ({ 항목: `보정계수(${key})`, 값: corr[key] })),
    unitPriceItemDefs,
    직접인건비: labor.직접인건비,
    직접경비: (input.rates && input.rates.직접경비) ?? 5000000,
    설명: "도로를 새로 내거나 확장하는 공사의 설계 용역",
    referenceImages: { basketFolder: "road", variant: input.variant },
  };
}

async function prepareRailwayItem(rawInput) {
  const input = assertRailwayInput(rawInput);
  const { criteriaRows, wageByGrade, criteriaResult, labor } = await runRailwayCalculation(input);
  const rows = criteriaRows.map((row, i) => ({
    업무구분: criteriaResult[i].세부항목 ? `[${row.phase}] ${criteriaResult[i].업무구분} - ${criteriaResult[i].세부항목}` : `[${row.phase}] ${criteriaResult[i].업무구분}`,
    단위: row.단위,
    기간: labor.rows[i].기간 || 1,
    기준grades: row.grades,
    grades: criteriaResult[i].grades,
    적용배율: criteriaResult[i].적용배율,
    환산계수: criteriaResult[i].환산계수,
    보정계수: criteriaResult[i].보정계수,
    비고: criteriaResult[i].비고 || `환산계수 ${row.환산계수 || "없음"}`,
  }));
  const corr = railwayCalc.computeCorrectionFactors(input.variant, input);
  const unitPriceItemDefs = criteriaResult.map((row, i) => ({
    품목명: row.세부항목 ? `[${row.phase}] ${row.업무구분} ${row.세부항목}` : `[${row.phase}] ${row.업무구분}`,
    기간: labor.rows[i].기간 || 1,
    등급별: railwayCalc.GRADES.filter((g) => row.grades[g] > 0).map((g) => ({ 등급: g, 인원: row.grades[g] })),
    조정됨: row.조정됨,
  }));
  return {
    key: "railway", label: "철도(노반)",
    GRADES: railwayCalc.GRADES, SECTOR_COL: 5, wageKeyByGrade: {}, wageByGrade,
    rows,
    사업조건: [
      { 항목: "단계", 값: RAILWAY_STAGE_LABELS[input.variant] },
      { 항목: "노선연장", 값: railwayCalc.formatLength(input.노선연장) },
      { 항목: "철도유형", 값: input.철도유형 },
    ],
    적용계수: Object.keys(corr).map((key) => ({ 항목: `보정계수(${key})`, 값: corr[key] })),
    unitPriceItemDefs,
    직접인건비: labor.직접인건비,
    직접경비: (input.rates && input.rates.직접경비) ?? 5000000,
    설명: "철도 노반(선로 아래 토목구조물)을 신설하거나 개량하는 설계 용역",
    referenceImages: { basketFolder: "railway", variant: input.variant },
  };
}

async function prepareRailwayTrackItem(rawInput) {
  const input = assertRailwayTrackInput(rawInput);
  const { criteriaRows, wageByGrade, criteriaResult, labor } = await runRailwayTrackCalculation(input);
  const rows = criteriaRows.map((row, i) => ({
    업무구분: criteriaResult[i].세부항목 ? `[${row.phase}] ${criteriaResult[i].업무구분} - ${criteriaResult[i].세부항목}` : `[${row.phase}] ${criteriaResult[i].업무구분}`,
    단위: row.단위,
    기간: labor.rows[i].기간 || 1,
    기준grades: row.grades,
    grades: criteriaResult[i].grades,
    적용배율: criteriaResult[i].적용배율,
    환산계수: criteriaResult[i].환산계수,
    보정계수: criteriaResult[i].보정계수,
    비고: criteriaResult[i].비고 || `환산계수 ${row.환산계수 || "없음"}`,
  }));
  const corr = railwayTrackCalc.computeCorrectionFactors(input.variant, input);
  const unitPriceItemDefs = criteriaResult.map((row, i) => ({
    품목명: row.세부항목 ? `[${row.phase}] ${row.업무구분} ${row.세부항목}` : `[${row.phase}] ${row.업무구분}`,
    기간: labor.rows[i].기간 || 1,
    등급별: railwayTrackCalc.GRADES.filter((g) => row.grades[g] > 0).map((g) => ({ 등급: g, 인원: row.grades[g] })),
    조정됨: row.조정됨,
  }));
  return {
    key: "railwayTrack", label: "철도궤도",
    GRADES: railwayTrackCalc.GRADES, SECTOR_COL: 5, wageKeyByGrade: {}, wageByGrade,
    rows,
    사업조건: [
      { 항목: "단계", 값: RAILWAYTRACK_STAGE_LABELS[input.variant] },
      { 항목: "노선연장", 값: railwayTrackCalc.formatLength(input.노선연장) },
      { 항목: "철도유형", 값: input.철도유형 },
    ],
    적용계수: Object.keys(corr).map((key) => ({ 항목: `보정계수(${key})`, 값: corr[key] })),
    unitPriceItemDefs,
    직접인건비: labor.직접인건비,
    직접경비: (input.rates && input.rates.직접경비) ?? 5000000,
    설명: "철도 궤도(레일·침목 등 선로구조물)를 신설하거나 개량하는 설계 용역",
    referenceImages: { basketFolder: "railwayTrack", variant: input.variant },
  };
}

async function preparePortItem(rawInput) {
  const input = assertPortInput(rawInput);
  const { criteriaRows, wageByGrade, criteriaResult, labor } = await runPortCalculation(input);
  const resultByKey = {};
  criteriaResult.forEach((r) => { resultByKey[`${r.업무구분}|${r.세부항목 || ""}`] = r; });
  const laborByKey = {};
  labor.rows.forEach((r) => { laborByKey[`${r.업무구분}|${r.세부항목 || ""}`] = r; });

  const rows = criteriaRows.map((row) => {
    const key = `${row.업무구분}|${row.세부항목 || ""}`;
    const r = resultByKey[key];
    const l = laborByKey[key];
    return {
      업무구분: row.세부항목 ? `[${row.phase}] ${row.업무구분} - ${row.세부항목}` : `[${row.phase}] ${row.업무구분}`,
      단위: row.단위,
      기간: (l && l.기간) || 1,
      기준grades: row.grades,
      grades: r ? r.grades : Object.fromEntries(portCalc.GRADES.map((g) => [g, 0])),
      적용배율: r ? r.적용배율 : 0,
      환산계수: r ? r.환산계수 : 0,
      보정계수: r ? r.보정계수 : 0,
      비고: r ? r.비고 : "해당 업무를 수행하지 않아 미적용",
    };
  });
  const corr = portCalc.computeCorrectionFactors(input.variant, input);
  const unitPriceItemDefs = criteriaRows.map((row) => {
    const key = `${row.업무구분}|${row.세부항목 || ""}`;
    const r = resultByKey[key];
    const l = laborByKey[key];
    return {
      품목명: row.세부항목 ? `[${row.phase}] ${row.업무구분} ${row.세부항목}` : `[${row.phase}] ${row.업무구분}`,
      기간: (l && l.기간) || 1,
      등급별: r ? portCalc.GRADES.filter((g) => r.grades[g] > 0).map((g) => ({ 등급: g, 인원: r.grades[g] })) : [],
      조정됨: r && r.조정됨,
    };
  });
  return {
    key: "port", label: "항만",
    GRADES: portCalc.GRADES, SECTOR_COL: 5, wageKeyByGrade: {}, wageByGrade,
    rows,
    사업조건: [
      { 항목: "단계", 값: PORT_STAGE_LABELS[input.variant] },
      { 항목: "과업대상면적", 값: portCalc.formatArea(input.과업대상면적) },
      { 항목: "항만유형", 값: input.항만유형 },
    ],
    적용계수: Object.keys(corr).map((key) => ({ 항목: `보정계수(${key})`, 값: corr[key] })),
    unitPriceItemDefs,
    직접인건비: labor.직접인건비,
    직접경비: (input.rates && input.rates.직접경비) ?? 5000000,
    설명: "방파제·접안시설·호안 등 항만시설을 신설하거나 개량하는 설계 용역",
    referenceImages: { basketFolder: "port", variant: input.variant },
  };
}

async function prepareRiverItem(rawInput) {
  const input = assertRiverInput(rawInput);
  const { criteriaRows, wageByGrade, criteriaResult, labor } = await runRiverCalculation(input);
  const rows = criteriaRows.map((row, i) => ({
    업무구분: criteriaResult[i].세부항목 ? `[${row.phase}] ${criteriaResult[i].업무구분} - ${criteriaResult[i].세부항목}` : `[${row.phase}] ${criteriaResult[i].업무구분}`,
    단위: row.단위,
    기간: labor.rows[i].기간 || 1,
    기준grades: row.grades,
    grades: criteriaResult[i].grades,
    적용배율: criteriaResult[i].적용배율,
    환산계수: criteriaResult[i].환산계수,
    보정계수: criteriaResult[i].보정계수,
    비고: criteriaResult[i].비고 || `환산계수 ${row.환산계수 || "없음"}`,
  }));
  const corr = riverCalc.computeCorrectionFactors(input.variant, input);
  const unitPriceItemDefs = criteriaResult.map((row, i) => ({
    품목명: row.세부항목 ? `[${row.phase}] ${row.업무구분} ${row.세부항목}` : `[${row.phase}] ${row.업무구분}`,
    기간: labor.rows[i].기간 || 1,
    등급별: riverCalc.GRADES.filter((g) => row.grades[g] > 0).map((g) => ({ 등급: g, 인원: row.grades[g] })),
    조정됨: row.조정됨,
  }));
  return {
    key: "river", label: "하천",
    GRADES: riverCalc.GRADES, SECTOR_COL: 5, wageKeyByGrade: {}, wageByGrade,
    rows,
    사업조건: [
      { 항목: "유형", 값: RIVER_TYPE_LABELS[input.variant] },
      { 항목: "하천등급", 값: input.하천등급 },
      { 항목: input.variant === "channel" ? "축제(축보)연장" : "하천연장", 값: riverLengthLabel(input) },
    ],
    적용계수: Object.keys(corr).map((key) => ({ 항목: `보정계수(${key})`, 값: corr[key] })),
    unitPriceItemDefs,
    직접인건비: labor.직접인건비,
    직접경비: (input.rates && input.rates.직접경비) ?? 5000000,
    설명: "하천 제방·호안을 축조하거나(하천개수) 생태·친수 기능을 복원하는(생태하천) 설계 용역",
    referenceImages: { basketFolder: "river", variant: input.variant },
  };
}

async function prepareDamItem(rawInput) {
  const input = assertDamInput(rawInput);
  const { criteriaRows, wageByGrade, criteriaResult, labor } = await runDamCalculation(input);
  const rows = criteriaRows.map((row, i) => ({
    업무구분: criteriaResult[i].세부항목 ? `[${row.phase}] ${criteriaResult[i].업무구분} - ${criteriaResult[i].세부항목}` : `[${row.phase}] ${criteriaResult[i].업무구분}`,
    단위: row.단위,
    기간: labor.rows[i].기간 || 1,
    기준grades: row.grades,
    grades: criteriaResult[i].grades,
    적용배율: criteriaResult[i].적용배율,
    환산계수: criteriaResult[i].환산계수,
    보정계수: criteriaResult[i].보정계수,
    비고: criteriaResult[i].비고 || `환산계수 ${row.환산계수 || "없음"}`,
  }));
  const corr = damCalc.computeCorrectionFactors(input);
  const unitPriceItemDefs = criteriaResult.map((row, i) => ({
    품목명: row.세부항목 ? `[${row.phase}] ${row.업무구분} ${row.세부항목}` : `[${row.phase}] ${row.업무구분}`,
    기간: labor.rows[i].기간 || 1,
    등급별: damCalc.GRADES.filter((g) => row.grades[g] > 0).map((g) => ({ 등급: g, 인원: row.grades[g] })),
    조정됨: row.조정됨,
  }));
  return {
    key: "dam", label: "댐",
    GRADES: damCalc.GRADES, SECTOR_COL: 5, wageKeyByGrade: {}, wageByGrade,
    rows,
    사업조건: [
      { 항목: "단계", 값: DAM_STAGE_LABELS[input.variant] },
      { 항목: "댐형식", 값: input.댐형식 },
      { 항목: "댐높이", 값: damCalc.formatHeight(input.댐높이) },
      { 항목: "저수용량", 값: `${input.저수용량}천만톤` },
    ],
    적용계수: Object.keys(corr).map((key) => ({ 항목: `보정계수(${key})`, 값: corr[key] })),
    unitPriceItemDefs,
    직접인건비: labor.직접인건비,
    직접경비: (input.rates && input.rates.직접경비) ?? 5000000,
    설명: "댐을 신설하거나 재개발하는 설계 용역(이수·치수·발전 목적)",
    referenceImages: { basketFolder: "dam", variant: input.variant },
  };
}

async function prepareLandscapeItem(rawInput) {
  const input = assertLandscapeInput(rawInput);
  const { criteriaRows, wageByGrade, criteriaResult, labor } = await runLandscapeCalculation(input);
  const rows = criteriaRows.map((row, i) => ({
    업무구분: criteriaResult[i].업무구분,
    단위: row.단위,
    기간: labor.rows[i].기간 || 1,
    기준grades: row.grades,
    grades: criteriaResult[i].grades,
    적용배율: criteriaResult[i].적용배율,
    환산계수: criteriaResult[i].환산계수,
    보정계수: criteriaResult[i].보정계수,
    비고: criteriaResult[i].비고,
  }));
  const unitPriceItemDefs = criteriaResult.map((row, i) => ({
    품목명: row.업무구분,
    기간: labor.rows[i].기간 || 1,
    등급별: landscapeCalc.GRADES.filter((g) => row.grades[g] > 0).map((g) => ({ 등급: g, 인원: row.grades[g] })),
    조정됨: row.조정됨,
  }));
  const 사업조건 = input.variant === "bf"
    ? [
        { 항목: "단계", 값: LANDSCAPE_STAGE_LABELS[input.variant] },
        { 항목: "공원유형", 값: input.공원유형 },
        { 항목: "시설면적", 값: landscapeCalc.formatArea(input.시설면적) },
      ]
    : [
        { 항목: "단계", 값: LANDSCAPE_STAGE_LABELS[input.variant] },
        { 항목: "대상 면적", 값: landscapeCalc.formatArea(input.면적) },
        { 항목: "대상지 성격", 값: input.성격 },
        { 항목: "업무난이도", 값: input.난이도 },
      ];
  const 적용계수 = input.variant === "bf"
    ? [{ 항목: "보정계수(업무난이도×시설면적)", 값: landscapeCalc.computeBfCorrectionFactor(input) }]
    : [{ 항목: "보정계수(성격×난이도)", 값: landscapeCalc.computeCorrectionFactor(input) }];
  return {
    key: "landscape", label: "조경설계",
    GRADES: landscapeCalc.GRADES, SECTOR_COL: 5, wageKeyByGrade: {}, wageByGrade,
    rows,
    사업조건,
    적용계수,
    unitPriceItemDefs,
    직접인건비: labor.직접인건비,
    직접경비: (input.rates && input.rates.직접경비) ?? 5000000,
    설명: "도시공원·녹지 등 조경 시설을 설계하거나 BF(Barrier Free) 예비인증을 받는 용역",
    referenceImages: { basketFolder: "landscape", variant: input.variant },
  };
}

// ════════════════════════════════════════════════════════════════════════
// 산지관리(재해위험성 검토) — mountainHazardReview
// ════════════════════════════════════════════════════════════════════════

function assertMountainHazardReviewInput(data) {
  const d = data || {};
  const num = (v) => Math.max(0, Number(v) || 0);
  const input = {
    기초조사개소수: num(d.기초조사개소수),
    실태조사개소수: num(d.실태조사개소수),
    사면안정해석개소수: num(d.사면안정해석개소수),
    토석류시뮬레이션개소수: num(d.토석류시뮬레이션개소수),
    rates: d.rates ? d.rates : {},
    조정항목: sanitizeAdjustments(d.조정항목),
  };
  if (input.기초조사개소수 <= 0) {
    throw new HttpsError("invalid-argument", "기초조사가 필요한 재해위험조사표준지 개소수를 입력해주세요.");
  }
  return input;
}

async function runMountainHazardReviewCalculation(input) {
  const db = admin.firestore();
  const [rawCriteriaRows, wageByGrade] = await Promise.all([
    mountainHazardReviewCalc.fetchCriteriaRows(db),
    mountainHazardReviewCalc.fetchWageByGrade(db),
  ]);
  // filterApplicableRows는 여기서 딱 한 번만 호출한다 — 이 결과(criteriaRows)를 아래 전부(계산·
  // 엑셀·정의 매칭)가 끝까지 재사용해야 "labor.rows[i] ↔ criteriaRows[i]" 자리 번호가 안 어긋난다.
  const criteriaRows = mountainHazardReviewCalc.filterApplicableRows(rawCriteriaRows, input);
  let criteriaResult = mountainHazardReviewCalc.computeCriteriaResult(criteriaRows, input);
  let adjustmentNotes = [];
  let ratiosByItem = {};
  if (input.조정항목 && input.조정항목.length) {
    const baseLabor = mountainHazardReviewCalc.computeLaborCost(criteriaResult, wageByGrade);
    const applied = applyItemAdjustments(criteriaResult, baseLabor.rows, input.조정항목);
    criteriaResult = applied.criteriaResult;
    adjustmentNotes = applied.notes;
    ratiosByItem = applied.ratiosByItem;
  }
  const labor = mountainHazardReviewCalc.computeLaborCost(criteriaResult, wageByGrade);
  const statement = environmentCalc.computeStatement(labor.직접인건비, input.rates);
  return { criteriaRows, wageByGrade, criteriaResult, labor, statement, adjustmentNotes, ratiosByItem };
}

exports.calculateMountainHazardReviewFee = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const input = assertMountainHazardReviewInput(request.data);
  const { criteriaRows, labor, statement, adjustmentNotes } = await runMountainHazardReviewCalculation(input);

  const technicalRows = labor.rows
    .map((r, i) => ({
      업무구분: r.업무구분, 세부항목: r.세부항목, 단위: r.단위, grades: r.grades, 기간: r.기간, 계: r.계,
      정의: criteriaRows[i] && criteriaRows[i].정의,
      조정됨: !!r.조정됨, 조정사유: r.조정사유,
    }))
    .filter((r) => r.계 > 0 || r.조정됨);

  return { technicalRows, 직접인건비: labor.직접인건비, statement, adjustmentNotes };
});

const MOUNTAIN_HAZARD_REVIEW_SECTOR_COL = 8; // 노임단가표 "기타"(농림분야 포함) 열
const MOUNTAIN_HAZARD_REVIEW_FACTOR_SHEET = "6.보정계수·환산계수 산출";
const MOUNTAIN_HAZARD_REVIEW_INSURANCE_SHEET = "9.엔지니어링공제비";

async function buildMountainHazardReviewExcel({
  용역명, 발주기관명, 과업대상지, 과업기간표시,
  input, criteriaRows, wageByGrade, criteriaResult, labor, statement,
  ratiosByItem = {},
}) {
  const ExcelJS = require("exceljs");

  const corr = mountainHazardReviewCalc.surveyLevelCorrection(input);
  // 환산계수/보정계수를 "적용배율" 하나로 뭉뚱그리지 않고 칸을 분리해서 보여준다
  // (2026-12-27) — criteriaResult가 이미 두 값을 따로 들고 있어서 그대로 꺼내 쓴다.
  const factorRows = criteriaRows.map((row, i) => {
    const notes = [`환산계수 코드${row.환산계수 || "없음"}`];
    if (row.보정조사수준) notes.push(`조사수준 보정×${corr}`);
    const entry = {
      업무구분: `${row.업무구분} - ${row.세부항목}`,
      환산계수: criteriaResult[i].환산계수,
      보정계수: criteriaResult[i].보정계수,
      비고: notes.join(" + "),
    };
    mountainHazardReviewCalc.GRADES.forEach((g) => {
      entry[`기준_${g}`] = row.grades[g] || "";
      entry[`최종_${g}`] = criteriaResult[i].grades[g] || "";
    });
    return entry;
  });

  const 사업조건 = [
    { 항목: "기초조사 개소수", 값: input.기초조사개소수 },
    { 항목: "실태조사 개소수", 값: input.실태조사개소수 },
    { 항목: "사면안정해석 개소수", 값: input.사면안정해석개소수 },
    { 항목: "토석류시뮬레이션 개소수", 값: input.토석류시뮬레이션개소수 },
  ].filter((r) => r.값 > 0);
  const 적용계수 = [
    { 항목: "조사수준 보정계수", 값: corr, 설명: "실태조사 수행여부 × 사면안정해석·토석류시뮬레이션 동시실시 여부" },
  ];
  const 과업별시작행 = excelLib.factorSheetTaskStartRow(사업조건.length, 적용계수.length);

  const laborItems = criteriaRows.map((row, i) => ({
    업무구분: `${row.업무구분} - ${row.세부항목}`,
    단위: row.단위,
    기간: labor.rows[i].기간 || 1,
    counts: row.grades,
    환산계수: excelLib.formulaCell(`'${MOUNTAIN_HAZARD_REVIEW_FACTOR_SHEET}'!B${과업별시작행 + i}`, factorRows[i].환산계수),
    보정계수: adjustedFactorCell(`'${MOUNTAIN_HAZARD_REVIEW_FACTOR_SHEET}'!C${과업별시작행 + i}`, factorRows[i].보정계수, ratiosByItem[row.업무구분]),
    조정됨: ratiosByItem[row.업무구분] != null,
  }));
  const { rows: mhrLaborRows, 직접인건비 } = excelLib.buildLaborRows(laborItems, mountainHazardReviewCalc.GRADES, wageByGrade, MOUNTAIN_HAZARD_REVIEW_SECTOR_COL, 3, {}, { splitFactors: true });
  const mhrMoneyCol = excelLib.gradeColLetter(mountainHazardReviewCalc.GRADES.length + 4);
  const laborRange = `${mhrMoneyCol}3:${mhrMoneyCol}${2 + laborItems.length}`;

  const { rates } = statement;
  const byType = Object.fromEntries(statement.rows.map((r) => [r.공종, r.금액]));
  const 직접경비 = rates.직접경비;
  const 제경비 = byType["제경비"];
  const 기술료 = byType["기술료"];
  const 소계 = 직접인건비 + 직접경비 + 제경비 + 기술료;
  const 손해공제비기본값 = byType["손해공제비"];
  const 합계 = 소계 + 손해공제비기본값;
  const 부가세 = byType["부가가치세"];
  const 총용역비 = statement.도급예정액;

  const today = new Date();
  const 연도 = `${today.getFullYear()}년`;
  const 작성연월 = `${today.getFullYear()}년 ${today.getMonth() + 1}월`;

  const wb = new ExcelJS.Workbook();

  excelLib.buildCoverPageSheet(wb.addWorksheet("1.설계표지"), { 연도, 용역명, 발주기관명 });

  excelLib.buildSummarySheet(wb.addWorksheet("2.갑지"), {
    용역명,
    작성연월,
    사업위치: 과업대상지,
    사업개요: ["산지전용에 따른 재해위험성 검토의견서 작성(세부내역 7.경비·산출내역서 참조)"],
    사업기간: 과업기간표시,
    총용역비: excelLib.formulaCell("'3.총괄'!K22", 총용역비),
    순용역비: excelLib.formulaCell("'3.총괄'!K18", 합계),
    부가가치세: excelLib.formulaCell("'3.총괄'!K20", 부가세),
    발주기관명,
  });

  excelLib.buildOverallSheet(wb.addWorksheet("3.총괄"), {
    용역명,
    rows: [
      { label: "1. 직접인건비", 노무비: excelLib.formulaCell(`SUM('5.투입인원수 산정'!${laborRange})`, 직접인건비), 합계금액: excelLib.formulaCell("F4", 직접인건비) },
      { label: "2. 직접경비", 경비금액: excelLib.formulaCell("'7.경비'!F6", 직접경비), 합계금액: excelLib.formulaCell("J6", 직접경비) },
      { label: "3. 제경비", 합계금액: excelLib.formulaCell("K4*110/100", 제경비), 비고: `직접인건비×${rates.제경비율}%` },
      { label: "4. 기술료", 합계금액: excelLib.formulaCell("(K4+K8)*20/100", 기술료), 비고: `(직접인건비+제경비)×${rates.기술료율}%` },
      { label: "소   계", 합계금액: excelLib.formulaCell("SUM(K4:K10)", 소계), bold: true },
      { label: "5. 손해배상공제료", 합계금액: excelLib.formulaCell(`'${MOUNTAIN_HAZARD_REVIEW_INSURANCE_SHEET}'!B5`, 손해공제비기본값), 비고: "엔지니어링공제조합 견적 반영" },
      { label: "6. 절   사", 합계금액: 0, 비고: "미적용(정책 미정)" },
      { label: "합   계", 합계금액: excelLib.formulaCell("SUM(K12:K16)", 합계), bold: true },
      { label: "7. 부가가치세", 합계금액: excelLib.formulaCell("K18*10/100", 부가세), 비고: `합계×${rates.부가세율}%` },
      { label: "총 용 역 비", 합계금액: excelLib.formulaCell("K18+K20", 총용역비), bold: true },
    ],
  });

  const unitPriceItemDefs = criteriaResult.map((row, i) => ({
    품목명: `${row.업무구분} ${row.세부항목}`,
    기간: labor.rows[i].기간 || 1,
    등급별: mountainHazardReviewCalc.GRADES.filter((g) => row.grades[g] > 0).map((g) => ({
      등급: g,
      인원: excelLib.formulaCell(laborSheetCellRefSplit(mountainHazardReviewCalc.GRADES, g, i), row.grades[g]),
    })),
    조정됨: row.조정됨,
  }));
  excelLib.buildUnitPriceListSheet(wb.addWorksheet("4.일위대가"), {
    items: excelLib.buildUnitPriceItems(unitPriceItemDefs, wageByGrade, MOUNTAIN_HAZARD_REVIEW_SECTOR_COL),
  });

  const laborSheet = wb.addWorksheet("5.투입인원수 산정");
  excelLib.buildLaborEstimateSheet(laborSheet, { GRADES: mountainHazardReviewCalc.GRADES, rows: mhrLaborRows, splitFactors: true });
  excelLib.embedReferenceImages(wb, laborSheet, {
    buffers: readCriteriaImages("mountainHazardReview", "투입인원수_산정기준"),
    startCol: nextFreeCol(laborSheet), row: 0, width: 420, height: 594,
  });

  const factorSheet = wb.addWorksheet(MOUNTAIN_HAZARD_REVIEW_FACTOR_SHEET);
  const factorSheetResult = excelLib.buildFactorSheet(factorSheet, {
    사업조건,
    적용계수,
    과업별적용: {
      columns: [
        { key: "업무구분", type: "name", header: "업 무 구 분" },
        { key: "환산계수", type: "qty", header: "환산계수" },
        { key: "보정계수", type: "qty", header: "보정계수" },
        { key: "비고", type: "note", header: "비 고" },
        ...mountainHazardReviewCalc.GRADES.map((g) => ({ key: `기준_${g}`, type: "qty", header: `${g}\n(기준)` })),
        ...mountainHazardReviewCalc.GRADES.map((g) => ({ key: `최종_${g}`, type: "qty", header: `${g}\n(최종)` })),
      ],
      rows: factorRows,
    },
  });
  if (factorSheetResult.과업별시작행 !== 과업별시작행) {
    throw new Error(`"5.투입인원수 산정"이 참조한 행(${과업별시작행})과 실제 "${MOUNTAIN_HAZARD_REVIEW_FACTOR_SHEET}" 레이아웃이 어긋났다.`);
  }
  excelLib.embedReferenceImages(wb, factorSheet, {
    buffers: readCriteriaImages("mountainHazardReview", "환산계수_보정계수"),
    startCol: nextFreeCol(factorSheet), row: 0, width: 420, height: 594,
  });

  excelLib.buildListSheet(wb.addWorksheet("7.경비"), {
    title: "단   가   산   출   서",
    columns: [
      { key: "항목", type: "name", header: "항 목" },
      { key: "산출내역", type: "spec", header: "산 출 내 역", width: 32 },
      { key: "수량", type: "qty", header: "수 량" },
      { key: "단위", type: "unit", header: "단 위" },
      { key: "단가", type: "amount", header: "단 가" },
      { key: "금액", type: "amount", header: "금 액" },
    ],
    rows: buildDirectExpenseRows(직접경비, ["제출도서 인쇄비", "현장조사 경비", "시료분석비"]),
    totalColumns: ["금액"],
  });

  const wageTable = await environmentCalc.fetchWageTableRows(admin.firestore());
  const wageSheet = wb.addWorksheet("8.노임단가");
  excelLib.buildListSheet(wageSheet, {
    title: "노   임   단   가",
    columns: [
      { key: "직종명", type: "name", header: "직 종 명", width: 14 },
      ...["기계설비", "전기", "정보통신", "건설", "환경", "원자력", "기타"].map((f) => ({ key: f, type: "amount", header: f, width: 12 })),
    ],
    rows: wageTable,
    totalColumns: [],
  });
  // 표(직종명+7개 분야, H열까지) 바로 옆 I열에 붙인다 — 인쇄 영역도 이 이미지까지 포함하도록
  // L열까지 넓혀뒀다(excelReportLibrary.js의 applyCleanPrintFrame, "8.노임단가" 전용 여유 4칸
  // 참고, 2027-01-02 사용자 보고).
  excelLib.embedReferenceImage(wb, wageSheet, { buffer: readWageNoticeImage(), col: 8, row: 0, width: 480, height: 679 });

  excelLib.buildEngineeringInsuranceSheet(wb.addWorksheet(MOUNTAIN_HAZARD_REVIEW_INSURANCE_SHEET), { 견적액: 손해공제비기본값 });

  wb.eachSheet((ws) => excelLib.applyCleanPrintFrame(ws));

  return Buffer.from(await wb.xlsx.writeBuffer());
}

const MOUNTAIN_HAZARD_REVIEW_SCHEDULE_CATEGORIES = [
  "1. 재해위험조사 표준지 설계", "2. 재해위험조사 표준지 기초조사", "3. 재해위험조사 표준지 실태조사", "4. 재해위험성 검토의견서 작성",
];
const MOUNTAIN_HAZARD_REVIEW_SCHEDULE_WEIGHTS = [20, 20, 40, 20];

async function buildMountainHazardReviewDirective({ 용역명, 발주기관명, 과업대상지, 과업기간표시, 과업기간일수, input, 추가요구사항, 문단수정 }) {
  const templatePath = path.join(__dirname, "serviceBlueprint", "mountainHazardReview", "templates", "directive.hwpx");
  const zip = await JSZip.loadAsync(fs.readFileSync(templatePath));
  const sectionNames = Object.keys(zip.files).filter((n) => /^Contents\/section\d+\.xml$/i.test(n));

  const today = new Date().toISOString().slice(0, 10);
  const valueByToken = {
    "용역명": 용역명,
    "날짜": today,
    "발주기관명": 발주기관명,
    "과업대상지": 과업대상지,
    "과업기간": 과업기간표시,
  };

  let scheduleTableXml = "";
  if (Number.isFinite(과업기간일수) && 과업기간일수 > 0) {
    ({ xml: scheduleTableXml } = scheduleTableLib.buildScheduleTableXml({
      categories: MOUNTAIN_HAZARD_REVIEW_SCHEDULE_CATEGORIES,
      totalDays: 과업기간일수,
      weights: MOUNTAIN_HAZARD_REVIEW_SCHEDULE_WEIGHTS,
      usableWidth: LEAKFAMILY_USABLE_WIDTH,
      emptyBorderFillIDRef: "4",
      filledBorderFillIDRef: "5",
      tblBorderFillIDRef: "4",
    }));
  }

  for (const name of sectionNames) {
    let xml = await zip.file(name).async("string");
    xml = applyParagraphEdits(xml, 문단수정);
    xml = applyGenericExtraClauses(xml, 추가요구사항);
    xml = insertAfterParagraphText(xml, "Ⅳ. 예정공정표", scheduleTableXml, { last: true });
    xml = xml.replace(/\{\{([^}]+)\}\}/g, (m, token) => {
      const value = valueByToken[token.trim()];
      return value != null ? escapeXml(value) : m;
    });
    zip.file(name, xml);
  }

  return zip.generateAsync({ type: "nodebuffer" });
}

exports.generateMountainHazardReviewDocuments = onCall({ memory: "512MiB", timeoutSeconds: 60 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const data = request.data || {};
  const 용역명 = String(data.용역명 || "").trim();
  const 발주기관명 = String(data.발주기관명 || "").trim();
  const 과업대상지 = String(data.과업대상지 || "").trim();
  const 과업기간일수 = Number(data.과업기간일수);
  if (!용역명 || !발주기관명 || !과업대상지) {
    throw new HttpsError("invalid-argument", "용역명·발주기관명·과업대상지를 모두 입력해주세요.");
  }
  if (!Number.isFinite(과업기간일수) || 과업기간일수 <= 0) {
    throw new HttpsError("invalid-argument", "과업기간(일수)을 올바르게 입력해주세요.");
  }

  const input = assertMountainHazardReviewInput(data);
  const { criteriaRows, wageByGrade, criteriaResult, labor, statement, ratiosByItem } = await runMountainHazardReviewCalculation(input);
  await consumeGeneration(uid);

  const 과업기간표시 = environmentCalc.formatPeriod(과업기간일수);

  const 추가요구사항 = sanitizeExtraClauses(data.추가요구사항);
  const 문단수정 = sanitizeParagraphEdits(data.문단수정);
  const [xlsxBuf, hwpxBuf] = await Promise.all([
    buildMountainHazardReviewExcel({ 용역명, 발주기관명, 과업대상지, 과업기간표시, input, criteriaRows, wageByGrade, criteriaResult, labor, statement, ratiosByItem }),
    buildMountainHazardReviewDirective({ 추가요구사항, 문단수정, 용역명, 발주기관명, 과업대상지, 과업기간표시, 과업기간일수, input }),
  ]);

  return {
    fileBaseName: 용역명,
    도급예정액: statement.도급예정액,
    statement,
    xlsxBase64: xlsxBuf.toString("base64"),
    hwpxBase64: hwpxBuf.toString("base64"),
  };
});

exports.previewMountainHazardReviewDirective = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const data = request.data || {};
  const 용역명 = String(data.용역명 || "").trim();
  const 발주기관명 = String(data.발주기관명 || "").trim();
  const 과업대상지 = String(data.과업대상지 || "").trim();
  const 과업기간일수 = Number(data.과업기간일수);
  if (!용역명 || !발주기관명 || !과업대상지) {
    throw new HttpsError("invalid-argument", "용역명·발주기관명·과업대상지를 모두 입력해주세요.");
  }
  if (!Number.isFinite(과업기간일수) || 과업기간일수 <= 0) {
    throw new HttpsError("invalid-argument", "과업기간(일수)을 올바르게 입력해주세요.");
  }

  const input = assertMountainHazardReviewInput(data);
  const 과업기간표시 = environmentCalc.formatPeriod(과업기간일수);

  const 추가요구사항 = sanitizeExtraClauses(data.추가요구사항);
  const 문단수정 = sanitizeParagraphEdits(data.문단수정);
  const hwpxBuf = await buildMountainHazardReviewDirective({ 추가요구사항, 문단수정, 용역명, 발주기관명, 과업대상지, 과업기간표시, 과업기간일수, input });
  return { previewText: await extractReadableText(hwpxBuf) };
});

async function prepareMountainHazardReviewItem(rawInput) {
  const input = assertMountainHazardReviewInput(rawInput);
  const { criteriaRows, wageByGrade, criteriaResult, labor } = await runMountainHazardReviewCalculation(input);
  const rows = criteriaRows.map((row, i) => ({
    업무구분: `${row.업무구분} - ${row.세부항목}`,
    단위: row.단위,
    기간: labor.rows[i].기간 || 1,
    기준grades: row.grades,
    grades: criteriaResult[i].grades,
    적용배율: criteriaResult[i].적용배율,
    환산계수: criteriaResult[i].환산계수,
    보정계수: criteriaResult[i].보정계수,
    비고: `환산계수${row.환산계수 || "없음"}`,
  }));
  const unitPriceItemDefs = criteriaResult.map((row, i) => ({
    품목명: `${row.업무구분} ${row.세부항목}`,
    기간: labor.rows[i].기간 || 1,
    등급별: mountainHazardReviewCalc.GRADES.filter((g) => row.grades[g] > 0).map((g) => ({ 등급: g, 인원: row.grades[g] })),
    조정됨: row.조정됨,
  }));
  return {
    key: "mountainHazardReview", label: "산지관리(재해위험성 검토)",
    GRADES: mountainHazardReviewCalc.GRADES, SECTOR_COL: MOUNTAIN_HAZARD_REVIEW_SECTOR_COL, wageKeyByGrade: {}, wageByGrade,
    rows,
    사업조건: [
      { 항목: "기초조사 개소수", 값: input.기초조사개소수 },
      { 항목: "실태조사 개소수", 값: input.실태조사개소수 },
      { 항목: "사면안정해석 개소수", 값: input.사면안정해석개소수 },
      { 항목: "토석류시뮬레이션 개소수", 값: input.토석류시뮬레이션개소수 },
    ].filter((r) => r.값 > 0),
    적용계수: [{ 항목: "조사수준 보정계수", 값: mountainHazardReviewCalc.surveyLevelCorrection(input) }],
    unitPriceItemDefs,
    직접인건비: labor.직접인건비,
    직접경비: (input.rates && input.rates.직접경비) ?? 3000000,
    설명: "산지전용허가(660㎡~5천㎡ 미만) 또는 산지태양광 설치 시 제출하는 재해위험성 검토의견서 작성 용역",
    referenceImages: { basketFolder: "mountainHazardReview", variant: null },
  };
}
// ════════════════════════════════════════════════════════════════════════
// 스마트그린산업단지 기본계획 — smartGreenIndustrialComplex
// ════════════════════════════════════════════════════════════════════════
function assertSmartGreenIndustrialComplexInput(data) {
  const d = data || {};
  const num = (v) => Math.max(0, Number(v) || 0);
  const input = {
    계획면적: num(d.계획면적),
    rates: d.rates ? d.rates : {},
  };
  if (input.계획면적 <= 0) {
    throw new HttpsError("invalid-argument", "계획 면적(㎡)을 입력해주세요.");
  }
  return input;
}

async function runSmartGreenIndustrialComplexCalculation(input) {
  const db = admin.firestore();
  const [criteriaRows, wageByGrade] = await Promise.all([
    smartGreenIndustrialComplexCalc.fetchCriteriaRows(db),
    smartGreenIndustrialComplexCalc.fetchWageByGrade(db),
  ]);
  const criteriaResult = smartGreenIndustrialComplexCalc.computeCriteriaResult(criteriaRows, input);
  const labor = smartGreenIndustrialComplexCalc.computeLaborCost(criteriaResult, wageByGrade);
  const statement = environmentCalc.computeStatement(labor.직접인건비, input.rates);
  return { criteriaRows, wageByGrade, criteriaResult, labor, statement };
}

exports.calculateSmartGreenIndustrialComplexFee = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const input = assertSmartGreenIndustrialComplexInput(request.data);
  const { criteriaRows, labor, statement } = await runSmartGreenIndustrialComplexCalculation(input);

  const technicalRows = labor.rows
    .map((r, i) => ({
      업무구분: r.업무구분, 세부항목: r.세부항목, 단위: r.단위, grades: r.grades, 기간: r.기간, 계: r.계,
      정의: criteriaRows[i] && criteriaRows[i].정의,
    }))
    .filter((r) => r.계 > 0);

  return { technicalRows, 직접인건비: labor.직접인건비, statement };
});

const SMART_GREEN_INDUSTRIAL_COMPLEX_SECTOR_COL = 5; // 노임단가표 "건설" 열 — smartGreenIndustrialComplexCalc.WAGE_FIELD와 일치
const SMART_GREEN_INDUSTRIAL_COMPLEX_FACTOR_SHEET = "6.보정계수·환산계수 산출";
const SMART_GREEN_INDUSTRIAL_COMPLEX_INSURANCE_SHEET = "9.엔지니어링공제비";

async function buildSmartGreenIndustrialComplexExcel({
  용역명, 발주기관명, 과업대상지, 과업기간표시,
  input, criteriaRows, wageByGrade, criteriaResult, labor, statement,
}) {
  const ExcelJS = require("exceljs");

  const factorRows = criteriaRows.map((row, i) => {
    const entry = {
      업무구분: `${row.업무구분} - ${row.세부항목}`,
      환산계수: criteriaResult[i].환산계수,
      보정계수: criteriaResult[i].보정계수,
      비고: `환산계수 ${row.환산계수 || "없음"}`,
    };
    smartGreenIndustrialComplexCalc.GRADES.forEach((g) => {
      entry[`기준_${g}`] = row.grades[g] || "";
      entry[`최종_${g}`] = criteriaResult[i].grades[g] || "";
    });
    return entry;
  });

  const 사업조건 = [
    { 항목: "계획 면적", 값: `${input.계획면적.toLocaleString("ko-KR")}㎡` },
  ];
  const 적용계수 = [];
  const 과업별시작행 = excelLib.factorSheetTaskStartRow(사업조건.length, 적용계수.length);

  const laborItems = criteriaRows.map((row, i) => ({
    업무구분: `${row.업무구분} - ${row.세부항목}`,
    단위: row.단위,
    기간: labor.rows[i].기간 || 1,
    counts: row.grades,
    환산계수: excelLib.formulaCell(`'${SMART_GREEN_INDUSTRIAL_COMPLEX_FACTOR_SHEET}'!B${과업별시작행 + i}`, factorRows[i].환산계수),
    보정계수: excelLib.formulaCell(`'${SMART_GREEN_INDUSTRIAL_COMPLEX_FACTOR_SHEET}'!C${과업별시작행 + i}`, factorRows[i].보정계수),
  }));
  const { rows: sgicLaborRows, 직접인건비 } = excelLib.buildLaborRows(laborItems, smartGreenIndustrialComplexCalc.GRADES, wageByGrade, SMART_GREEN_INDUSTRIAL_COMPLEX_SECTOR_COL, 3, {}, { splitFactors: true });
  const sgicMoneyCol = excelLib.gradeColLetter(smartGreenIndustrialComplexCalc.GRADES.length + 4);
  const laborRange = `${sgicMoneyCol}3:${sgicMoneyCol}${2 + laborItems.length}`;

  const { rates } = statement;
  const byType = Object.fromEntries(statement.rows.map((r) => [r.공종, r.금액]));
  const 직접경비 = rates.직접경비;
  const 제경비 = byType["제경비"];
  const 기술료 = byType["기술료"];
  const 소계 = 직접인건비 + 직접경비 + 제경비 + 기술료;
  const 손해공제비기본값 = byType["손해공제비"];
  const 합계 = 소계 + 손해공제비기본값;
  const 부가세 = byType["부가가치세"];
  const 총용역비 = statement.도급예정액;

  const today = new Date();
  const 연도 = `${today.getFullYear()}년`;
  const 작성연월 = `${today.getFullYear()}년 ${today.getMonth() + 1}월`;

  const wb = new ExcelJS.Workbook();

  excelLib.buildCoverPageSheet(wb.addWorksheet("1.설계표지"), { 연도, 용역명, 발주기관명 });

  excelLib.buildSummarySheet(wb.addWorksheet("2.갑지"), {
    용역명,
    작성연월,
    사업위치: 과업대상지,
    사업개요: ["스마트그린산업단지 기본계획 수립(세부내역 7.경비·산출내역서 참조)"],
    사업기간: 과업기간표시,
    총용역비: excelLib.formulaCell("'3.총괄'!K22", 총용역비),
    순용역비: excelLib.formulaCell("'3.총괄'!K18", 합계),
    부가가치세: excelLib.formulaCell("'3.총괄'!K20", 부가세),
    발주기관명,
  });

  excelLib.buildOverallSheet(wb.addWorksheet("3.총괄"), {
    용역명,
    rows: [
      { label: "1. 직접인건비", 노무비: excelLib.formulaCell(`SUM('5.투입인원수 산정'!${laborRange})`, 직접인건비), 합계금액: excelLib.formulaCell("F4", 직접인건비) },
      { label: "2. 직접경비", 경비금액: excelLib.formulaCell("'7.경비'!F6", 직접경비), 합계금액: excelLib.formulaCell("J6", 직접경비) },
      { label: "3. 제경비", 합계금액: excelLib.formulaCell("K4*110/100", 제경비), 비고: `직접인건비×${rates.제경비율}%` },
      { label: "4. 기술료", 합계금액: excelLib.formulaCell("(K4+K8)*20/100", 기술료), 비고: `(직접인건비+제경비)×${rates.기술료율}%` },
      { label: "소   계", 합계금액: excelLib.formulaCell("SUM(K4:K10)", 소계), bold: true },
      { label: "5. 손해배상공제료", 합계금액: excelLib.formulaCell(`'${SMART_GREEN_INDUSTRIAL_COMPLEX_INSURANCE_SHEET}'!B5`, 손해공제비기본값), 비고: "엔지니어링공제조합 견적 반영" },
      { label: "6. 절   사", 합계금액: 0, 비고: "미적용(정책 미정)" },
      { label: "합   계", 합계금액: excelLib.formulaCell("SUM(K12:K16)", 합계), bold: true },
      { label: "7. 부가가치세", 합계금액: excelLib.formulaCell("K18*10/100", 부가세), 비고: `합계×${rates.부가세율}%` },
      { label: "총 용 역 비", 합계금액: excelLib.formulaCell("K18+K20", 총용역비), bold: true },
    ],
  });

  const unitPriceItemDefs = criteriaResult.map((row, i) => ({
    품목명: `${row.업무구분} ${row.세부항목}`,
    기간: labor.rows[i].기간 || 1,
    등급별: smartGreenIndustrialComplexCalc.GRADES.filter((g) => row.grades[g] > 0).map((g) => ({
      등급: g,
      인원: excelLib.formulaCell(laborSheetCellRefSplit(smartGreenIndustrialComplexCalc.GRADES, g, i), row.grades[g]),
    })),
  }));
  excelLib.buildUnitPriceListSheet(wb.addWorksheet("4.일위대가"), {
    items: excelLib.buildUnitPriceItems(unitPriceItemDefs, wageByGrade, SMART_GREEN_INDUSTRIAL_COMPLEX_SECTOR_COL),
  });

  const laborSheet = wb.addWorksheet("5.투입인원수 산정");
  excelLib.buildLaborEstimateSheet(laborSheet, { GRADES: smartGreenIndustrialComplexCalc.GRADES, rows: sgicLaborRows, splitFactors: true });
  excelLib.embedReferenceImages(wb, laborSheet, {
    buffers: readCriteriaImages("smartGreenIndustrialComplex", "투입인원수_산정기준"),
    startCol: nextFreeCol(laborSheet), row: 0, width: 420, height: 594,
  });

  const factorSheet = wb.addWorksheet(SMART_GREEN_INDUSTRIAL_COMPLEX_FACTOR_SHEET);
  const factorSheetResult = excelLib.buildFactorSheet(factorSheet, {
    사업조건,
    적용계수,
    과업별적용: {
      columns: [
        { key: "업무구분", type: "name", header: "업 무 구 분" },
        { key: "환산계수", type: "qty", header: "환산계수" },
        { key: "보정계수", type: "qty", header: "보정계수" },
        { key: "비고", type: "note", header: "비 고" },
        ...smartGreenIndustrialComplexCalc.GRADES.map((g) => ({ key: `기준_${g}`, type: "qty", header: `${g}\n(기준)` })),
        ...smartGreenIndustrialComplexCalc.GRADES.map((g) => ({ key: `최종_${g}`, type: "qty", header: `${g}\n(최종)` })),
      ],
      rows: factorRows,
    },
  });
  if (factorSheetResult.과업별시작행 !== 과업별시작행) {
    throw new Error(`"5.투입인원수 산정"이 참조한 행(${과업별시작행})과 실제 "${SMART_GREEN_INDUSTRIAL_COMPLEX_FACTOR_SHEET}" 레이아웃이 어긋났다.`);
  }
  excelLib.embedReferenceImages(wb, factorSheet, {
    buffers: readCriteriaImages("smartGreenIndustrialComplex", "환산계수_보정계수"),
    startCol: nextFreeCol(factorSheet), row: 0, width: 420, height: 594,
  });

  excelLib.buildListSheet(wb.addWorksheet("7.경비"), {
    title: "단   가   산   출   서",
    columns: [
      { key: "항목", type: "name", header: "항 목" },
      { key: "산출내역", type: "spec", header: "산 출 내 역", width: 32 },
      { key: "수량", type: "qty", header: "수 량" },
      { key: "단위", type: "unit", header: "단 위" },
      { key: "단가", type: "amount", header: "단 가" },
      { key: "금액", type: "amount", header: "금 액" },
    ],
    rows: buildDirectExpenseRows(직접경비, ["제출도서 인쇄비", "위원회 자문·심의 운영비", "현장조사 경비"]),
    totalColumns: ["금액"],
  });

  const wageTable = await environmentCalc.fetchWageTableRows(admin.firestore());
  const wageSheet = wb.addWorksheet("8.노임단가");
  excelLib.buildListSheet(wageSheet, {
    title: "노   임   단   가",
    columns: [
      { key: "직종명", type: "name", header: "직 종 명", width: 14 },
      ...["기계설비", "전기", "정보통신", "건설", "환경", "원자력", "기타"].map((f) => ({ key: f, type: "amount", header: f, width: 12 })),
    ],
    rows: wageTable,
    totalColumns: [],
  });
  // 표(직종명+7개 분야, H열까지) 바로 옆 I열에 붙인다 — 인쇄 영역도 이 이미지까지 포함하도록
  // L열까지 넓혀뒀다(excelReportLibrary.js의 applyCleanPrintFrame, "8.노임단가" 전용 여유 4칸
  // 참고, 2027-01-02 사용자 보고).
  excelLib.embedReferenceImage(wb, wageSheet, { buffer: readWageNoticeImage(), col: 8, row: 0, width: 480, height: 679 });

  excelLib.buildEngineeringInsuranceSheet(wb.addWorksheet(SMART_GREEN_INDUSTRIAL_COMPLEX_INSURANCE_SHEET), { 견적액: 손해공제비기본값 });

  wb.eachSheet((ws) => excelLib.applyCleanPrintFrame(ws));

  return Buffer.from(await wb.xlsx.writeBuffer());
}

const SMART_GREEN_INDUSTRIAL_COMPLEX_SCHEDULE_CATEGORIES = [
  "1. 조사 및 분석", "2. 기본구상", "3. 부문별 계획", "4. 이행계획", "5. 성과품 작성", "6. 기술협의",
];
const SMART_GREEN_INDUSTRIAL_COMPLEX_SCHEDULE_WEIGHTS = [10, 20, 30, 25, 10, 5];

async function buildSmartGreenIndustrialComplexDirective({ 용역명, 발주기관명, 과업대상지, 과업기간표시, 과업기간일수, input, 추가요구사항, 문단수정 }) {
  const templatePath = path.join(__dirname, "serviceBlueprint", "smartGreenIndustrialComplex", "templates", "directive.hwpx");
  const zip = await JSZip.loadAsync(fs.readFileSync(templatePath));
  const sectionNames = Object.keys(zip.files).filter((n) => /^Contents\/section\d+\.xml$/i.test(n));

  const today = new Date().toISOString().slice(0, 10);
  const valueByToken = {
    "용역명": 용역명,
    "날짜": today,
    "발주기관명": 발주기관명,
    "과업대상지": 과업대상지,
    "과업기간": 과업기간표시,
  };

  let scheduleTableXml = "";
  if (Number.isFinite(과업기간일수) && 과업기간일수 > 0) {
    ({ xml: scheduleTableXml } = scheduleTableLib.buildScheduleTableXml({
      categories: SMART_GREEN_INDUSTRIAL_COMPLEX_SCHEDULE_CATEGORIES,
      totalDays: 과업기간일수,
      weights: SMART_GREEN_INDUSTRIAL_COMPLEX_SCHEDULE_WEIGHTS,
      usableWidth: LEAKFAMILY_USABLE_WIDTH,
      emptyBorderFillIDRef: "4",
      filledBorderFillIDRef: "5",
      tblBorderFillIDRef: "4",
    }));
  }

  for (const name of sectionNames) {
    let xml = await zip.file(name).async("string");
    xml = applyParagraphEdits(xml, 문단수정);
    xml = applyGenericExtraClauses(xml, 추가요구사항);
    xml = insertAfterParagraphText(xml, "Ⅳ. 예정공정표", scheduleTableXml, { last: true });
    xml = xml.replace(/\{\{([^}]+)\}\}/g, (m, token) => {
      const value = valueByToken[token.trim()];
      return value != null ? escapeXml(value) : m;
    });
    zip.file(name, xml);
  }

  return zip.generateAsync({ type: "nodebuffer" });
}

exports.generateSmartGreenIndustrialComplexDocuments = onCall({ memory: "512MiB", timeoutSeconds: 60 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const data = request.data || {};
  const 용역명 = String(data.용역명 || "").trim();
  const 발주기관명 = String(data.발주기관명 || "").trim();
  const 과업대상지 = String(data.과업대상지 || "").trim();
  const 과업기간일수 = Number(data.과업기간일수);
  if (!용역명 || !발주기관명 || !과업대상지) {
    throw new HttpsError("invalid-argument", "용역명·발주기관명·과업대상지를 모두 입력해주세요.");
  }
  if (!Number.isFinite(과업기간일수) || 과업기간일수 <= 0) {
    throw new HttpsError("invalid-argument", "과업기간(일수)을 올바르게 입력해주세요.");
  }

  const input = assertSmartGreenIndustrialComplexInput(data);
  const { criteriaRows, wageByGrade, criteriaResult, labor, statement } = await runSmartGreenIndustrialComplexCalculation(input);
  await consumeGeneration(uid);

  const 과업기간표시 = environmentCalc.formatPeriod(과업기간일수);

  const 추가요구사항 = sanitizeExtraClauses(data.추가요구사항);
  const 문단수정 = sanitizeParagraphEdits(data.문단수정);
  const [xlsxBuf, hwpxBuf] = await Promise.all([
    buildSmartGreenIndustrialComplexExcel({ 용역명, 발주기관명, 과업대상지, 과업기간표시, input, criteriaRows, wageByGrade, criteriaResult, labor, statement }),
    buildSmartGreenIndustrialComplexDirective({ 추가요구사항, 문단수정, 용역명, 발주기관명, 과업대상지, 과업기간표시, 과업기간일수, input }),
  ]);

  return {
    fileBaseName: 용역명,
    도급예정액: statement.도급예정액,
    statement,
    xlsxBase64: xlsxBuf.toString("base64"),
    hwpxBase64: hwpxBuf.toString("base64"),
  };
});

exports.previewSmartGreenIndustrialComplexDirective = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const data = request.data || {};
  const 용역명 = String(data.용역명 || "").trim();
  const 발주기관명 = String(data.발주기관명 || "").trim();
  const 과업대상지 = String(data.과업대상지 || "").trim();
  const 과업기간일수 = Number(data.과업기간일수);
  if (!용역명 || !발주기관명 || !과업대상지) {
    throw new HttpsError("invalid-argument", "용역명·발주기관명·과업대상지를 모두 입력해주세요.");
  }
  if (!Number.isFinite(과업기간일수) || 과업기간일수 <= 0) {
    throw new HttpsError("invalid-argument", "과업기간(일수)을 올바르게 입력해주세요.");
  }

  const input = assertSmartGreenIndustrialComplexInput(data);
  const 과업기간표시 = environmentCalc.formatPeriod(과업기간일수);

  const 추가요구사항 = sanitizeExtraClauses(data.추가요구사항);
  const 문단수정 = sanitizeParagraphEdits(data.문단수정);
  const hwpxBuf = await buildSmartGreenIndustrialComplexDirective({ 추가요구사항, 문단수정, 용역명, 발주기관명, 과업대상지, 과업기간표시, 과업기간일수, input });
  return { previewText: await extractReadableText(hwpxBuf) };
});

async function prepareSmartGreenIndustrialComplexItem(rawInput) {
  const input = assertSmartGreenIndustrialComplexInput(rawInput);
  const { criteriaRows, wageByGrade, criteriaResult, labor } = await runSmartGreenIndustrialComplexCalculation(input);
  const rows = criteriaRows.map((row, i) => ({
    업무구분: `${row.업무구분} - ${row.세부항목}`,
    단위: row.단위,
    기간: labor.rows[i].기간 || 1,
    기준grades: row.grades,
    grades: criteriaResult[i].grades,
    적용배율: criteriaResult[i].적용배율,
    환산계수: criteriaResult[i].환산계수,
    보정계수: criteriaResult[i].보정계수,
    비고: `환산계수${row.환산계수 || "없음"}`,
  }));
  const unitPriceItemDefs = criteriaResult.map((row, i) => ({
    품목명: `${row.업무구분} ${row.세부항목}`,
    기간: labor.rows[i].기간 || 1,
    등급별: smartGreenIndustrialComplexCalc.GRADES.filter((g) => row.grades[g] > 0).map((g) => ({ 등급: g, 인원: row.grades[g] })),
  }));
  return {
    key: "smartGreenIndustrialComplex", label: "스마트그린산업단지 기본계획",
    GRADES: smartGreenIndustrialComplexCalc.GRADES, SECTOR_COL: SMART_GREEN_INDUSTRIAL_COMPLEX_SECTOR_COL, wageKeyByGrade: {}, wageByGrade,
    rows,
    사업조건: [
      { 항목: "계획 면적", 값: `${input.계획면적.toLocaleString("ko-KR")}㎡` },
    ],
    적용계수: [],
    unitPriceItemDefs,
    직접인건비: labor.직접인건비,
    직접경비: (input.rates && input.rates.직접경비) ?? 3000000,
    설명: "산업단지 지정ㆍ개발계획 수립 단계에서 디지털화ㆍ에너지자립화ㆍ친환경화 3대 전략과제를 반영한 스마트그린산업단지 기본계획 수립 용역",
    referenceImages: { basketFolder: "smartGreenIndustrialComplex", variant: null },
  };
}
// ════════════════════════════════════════════════════════════════════════
// 농촌공간정비사업 — ruralMaintenance
// ════════════════════════════════════════════════════════════════════════

function assertRuralMaintenanceInput(data) {
  const d = data || {};
  const num = (v) => Math.max(0, Number(v) || 0);
  const input = {
    정비지구면적: num(d.정비지구면적),
    이전지구면적: num(d.이전지구면적),
    기술협의횟수: num(d.기술협의횟수),
    정비대상시설수: num(d.정비대상시설수),
    마을수: num(d.마을수),
    인구수: num(d.인구수),
    rates: d.rates ? d.rates : {},
    조정항목: sanitizeAdjustments(d.조정항목),
  };
  if (input.정비지구면적 <= 0) {
    throw new HttpsError("invalid-argument", "정비지구 면적(㎡)을 입력해주세요.");
  }
  return input;
}

async function runRuralMaintenanceCalculation(input) {
  const db = admin.firestore();
  const [rawCriteriaRows, wageByGrade] = await Promise.all([
    ruralMaintenanceCalc.fetchCriteriaRows(db),
    ruralMaintenanceCalc.fetchWageByGrade(db),
  ]);
  // "이전지구" 조건부 품목(10개) 필터링은 여기 한 곳에서만 한다 — criteriaRows를 이후 전부가
  // 그대로 재사용해야 자리 번호가 안 어긋난다(2026-12-25, 바구니빌더 테스트 중 확정한 규칙).
  const criteriaRows = ruralMaintenanceCalc.filterApplicableRows(rawCriteriaRows, input);
  let criteriaResult = ruralMaintenanceCalc.computeCriteriaResult(criteriaRows, input);
  let adjustmentNotes = [];
  let ratiosByItem = {};
  if (input.조정항목 && input.조정항목.length) {
    const baseLabor = ruralMaintenanceCalc.computeLaborCost(criteriaResult, wageByGrade);
    const applied = applyItemAdjustments(criteriaResult, baseLabor.rows, input.조정항목);
    criteriaResult = applied.criteriaResult;
    adjustmentNotes = applied.notes;
    ratiosByItem = applied.ratiosByItem;
  }
  const labor = ruralMaintenanceCalc.computeLaborCost(criteriaResult, wageByGrade);
  const statement = environmentCalc.computeStatement(labor.직접인건비, input.rates);
  return { criteriaRows, wageByGrade, criteriaResult, labor, statement, adjustmentNotes, ratiosByItem };
}

exports.calculateRuralMaintenanceFee = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const input = assertRuralMaintenanceInput(request.data);
  const { criteriaRows, labor, statement, adjustmentNotes } = await runRuralMaintenanceCalculation(input);

  const technicalRows = labor.rows
    .map((r, i) => ({
      업무구분: r.업무구분, 세부항목: r.세부항목, 단위: r.단위, grades: r.grades, 기간: r.기간, 계: r.계,
      정의: criteriaRows[i] && criteriaRows[i].정의,
      조정됨: !!r.조정됨, 조정사유: r.조정사유,
    }))
    .filter((r) => r.계 > 0 || r.조정됨);

  return { technicalRows, 직접인건비: labor.직접인건비, statement, adjustmentNotes };
});

const RURAL_MAINTENANCE_SECTOR_COL = 8; // 노임단가표 "기타"(농림분야 포함) 열
const RURAL_MAINTENANCE_FACTOR_SHEET = "6.보정계수·환산계수 산출";
const RURAL_MAINTENANCE_INSURANCE_SHEET = "9.엔지니어링공제비";

async function buildRuralMaintenanceExcel({
  용역명, 발주기관명, 과업대상지, 과업기간표시,
  input, criteriaRows, wageByGrade, criteriaResult, labor, statement,
  ratiosByItem = {},
}) {
  const ExcelJS = require("exceljs");

  const corr = ruralMaintenanceCalc.computeCorrectionFactors(input);
  const factorRows = criteriaRows.map((row, i) => {
    const notes = [`환산계수 ${row.환산계수 || "없음"}`];
    if (row.보정시설수) notes.push(`시설수 보정×${corr.보정시설수}`);
    if (row.보정마을수) notes.push(`마을수 보정×${corr.보정마을수}`);
    if (row.보정인구수) notes.push(`인구수 보정×${corr.보정인구수}`);
    const entry = {
      업무구분: `${row.업무구분} - ${row.세부항목}`,
      환산계수: criteriaResult[i].환산계수,
      보정계수: criteriaResult[i].보정계수,
      비고: notes.join(" + "),
    };
    ruralMaintenanceCalc.GRADES.forEach((g) => {
      entry[`기준_${g}`] = row.grades[g] || "";
      entry[`최종_${g}`] = criteriaResult[i].grades[g] || "";
    });
    return entry;
  });

  const 사업조건 = [
    { 항목: "정비지구 면적", 값: `${input.정비지구면적.toLocaleString("ko-KR")}㎡` },
    input.이전지구면적 > 0 ? { 항목: "이전지구 면적", 값: `${input.이전지구면적.toLocaleString("ko-KR")}㎡` } : null,
    { 항목: "기술협의 횟수", 값: `${input.기술협의횟수}회` },
    { 항목: "정비대상 시설수", 값: `${input.정비대상시설수}개` },
    { 항목: "마을수", 값: `${input.마을수}개` },
    { 항목: "인구수", 값: `${input.인구수}명` },
  ].filter(Boolean);
  const 적용계수 = [
    { 항목: "보정계수(정비대상시설수)", 값: corr.보정시설수 },
    { 항목: "보정계수(마을수)", 값: corr.보정마을수 },
    { 항목: "보정계수(인구수)", 값: corr.보정인구수 },
  ];
  const 과업별시작행 = excelLib.factorSheetTaskStartRow(사업조건.length, 적용계수.length);

  const laborItems = criteriaRows.map((row, i) => ({
    업무구분: `${row.업무구분} - ${row.세부항목}`,
    단위: row.단위,
    기간: labor.rows[i].기간 || 1,
    counts: row.grades,
    환산계수: excelLib.formulaCell(`'${RURAL_MAINTENANCE_FACTOR_SHEET}'!B${과업별시작행 + i}`, factorRows[i].환산계수),
    보정계수: adjustedFactorCell(`'${RURAL_MAINTENANCE_FACTOR_SHEET}'!C${과업별시작행 + i}`, factorRows[i].보정계수, ratiosByItem[row.업무구분]),
    조정됨: ratiosByItem[row.업무구분] != null,
  }));
  const { rows: rmLaborRows, 직접인건비 } = excelLib.buildLaborRows(laborItems, ruralMaintenanceCalc.GRADES, wageByGrade, RURAL_MAINTENANCE_SECTOR_COL, 3, {}, { splitFactors: true });
  const rmMoneyCol = excelLib.gradeColLetter(ruralMaintenanceCalc.GRADES.length + 4);
  const laborRange = `${rmMoneyCol}3:${rmMoneyCol}${2 + laborItems.length}`;

  const { rates } = statement;
  const byType = Object.fromEntries(statement.rows.map((r) => [r.공종, r.금액]));
  const 직접경비 = rates.직접경비;
  const 제경비 = byType["제경비"];
  const 기술료 = byType["기술료"];
  const 소계 = 직접인건비 + 직접경비 + 제경비 + 기술료;
  const 손해공제비기본값 = byType["손해공제비"];
  const 합계 = 소계 + 손해공제비기본값;
  const 부가세 = byType["부가가치세"];
  const 총용역비 = statement.도급예정액;

  const today = new Date();
  const 연도 = `${today.getFullYear()}년`;
  const 작성연월 = `${today.getFullYear()}년 ${today.getMonth() + 1}월`;

  const wb = new ExcelJS.Workbook();

  excelLib.buildCoverPageSheet(wb.addWorksheet("1.설계표지"), { 연도, 용역명, 발주기관명 });

  excelLib.buildSummarySheet(wb.addWorksheet("2.갑지"), {
    용역명,
    작성연월,
    사업위치: 과업대상지,
    사업개요: ["농촌공간정비사업 기본계획 수립(세부내역 7.경비·산출내역서 참조)"],
    사업기간: 과업기간표시,
    총용역비: excelLib.formulaCell("'3.총괄'!K22", 총용역비),
    순용역비: excelLib.formulaCell("'3.총괄'!K18", 합계),
    부가가치세: excelLib.formulaCell("'3.총괄'!K20", 부가세),
    발주기관명,
  });

  excelLib.buildOverallSheet(wb.addWorksheet("3.총괄"), {
    용역명,
    rows: [
      { label: "1. 직접인건비", 노무비: excelLib.formulaCell(`SUM('5.투입인원수 산정'!${laborRange})`, 직접인건비), 합계금액: excelLib.formulaCell("F4", 직접인건비) },
      { label: "2. 직접경비", 경비금액: excelLib.formulaCell("'7.경비'!F6", 직접경비), 합계금액: excelLib.formulaCell("J6", 직접경비) },
      { label: "3. 제경비", 합계금액: excelLib.formulaCell("K4*110/100", 제경비), 비고: `직접인건비×${rates.제경비율}%` },
      { label: "4. 기술료", 합계금액: excelLib.formulaCell("(K4+K8)*20/100", 기술료), 비고: `(직접인건비+제경비)×${rates.기술료율}%` },
      { label: "소   계", 합계금액: excelLib.formulaCell("SUM(K4:K10)", 소계), bold: true },
      { label: "5. 손해배상공제료", 합계금액: excelLib.formulaCell(`'${RURAL_MAINTENANCE_INSURANCE_SHEET}'!B5`, 손해공제비기본값), 비고: "엔지니어링공제조합 견적 반영" },
      { label: "6. 절   사", 합계금액: 0, 비고: "미적용(정책 미정)" },
      { label: "합   계", 합계금액: excelLib.formulaCell("SUM(K12:K16)", 합계), bold: true },
      { label: "7. 부가가치세", 합계금액: excelLib.formulaCell("K18*10/100", 부가세), 비고: `합계×${rates.부가세율}%` },
      { label: "총 용 역 비", 합계금액: excelLib.formulaCell("K18+K20", 총용역비), bold: true },
    ],
  });

  const unitPriceItemDefs = criteriaResult.map((row, i) => ({
    품목명: `${row.업무구분} ${row.세부항목}`,
    기간: labor.rows[i].기간 || 1,
    등급별: ruralMaintenanceCalc.GRADES.filter((g) => row.grades[g] > 0).map((g) => ({
      등급: g,
      인원: excelLib.formulaCell(laborSheetCellRefSplit(ruralMaintenanceCalc.GRADES, g, i), row.grades[g]),
    })),
    조정됨: row.조정됨,
  }));
  excelLib.buildUnitPriceListSheet(wb.addWorksheet("4.일위대가"), {
    items: excelLib.buildUnitPriceItems(unitPriceItemDefs, wageByGrade, RURAL_MAINTENANCE_SECTOR_COL),
  });

  const laborSheet = wb.addWorksheet("5.투입인원수 산정");
  excelLib.buildLaborEstimateSheet(laborSheet, { GRADES: ruralMaintenanceCalc.GRADES, rows: rmLaborRows, splitFactors: true });
  excelLib.embedReferenceImages(wb, laborSheet, {
    buffers: readCriteriaImages("ruralMaintenance", "투입인원수_산정기준"),
    startCol: nextFreeCol(laborSheet), row: 0, width: 420, height: 594,
  });

  const factorSheet = wb.addWorksheet(RURAL_MAINTENANCE_FACTOR_SHEET);
  const factorSheetResult = excelLib.buildFactorSheet(factorSheet, {
    사업조건,
    적용계수,
    과업별적용: {
      columns: [
        { key: "업무구분", type: "name", header: "업 무 구 분" },
        { key: "환산계수", type: "qty", header: "환산계수" },
        { key: "보정계수", type: "qty", header: "보정계수" },
        { key: "비고", type: "note", header: "비 고" },
        ...ruralMaintenanceCalc.GRADES.map((g) => ({ key: `기준_${g}`, type: "qty", header: `${g}\n(기준)` })),
        ...ruralMaintenanceCalc.GRADES.map((g) => ({ key: `최종_${g}`, type: "qty", header: `${g}\n(최종)` })),
      ],
      rows: factorRows,
    },
  });
  if (factorSheetResult.과업별시작행 !== 과업별시작행) {
    throw new Error(`"5.투입인원수 산정"이 참조한 행(${과업별시작행})과 실제 "${RURAL_MAINTENANCE_FACTOR_SHEET}" 레이아웃이 어긋났다.`);
  }
  excelLib.embedReferenceImages(wb, factorSheet, {
    buffers: readCriteriaImages("ruralMaintenance", "환산계수_보정계수"),
    startCol: nextFreeCol(factorSheet), row: 0, width: 420, height: 594,
  });

  excelLib.buildListSheet(wb.addWorksheet("7.경비"), {
    title: "단   가   산   출   서",
    columns: [
      { key: "항목", type: "name", header: "항 목" },
      { key: "산출내역", type: "spec", header: "산 출 내 역", width: 32 },
      { key: "수량", type: "qty", header: "수 량" },
      { key: "단위", type: "unit", header: "단 위" },
      { key: "단가", type: "amount", header: "단 가" },
      { key: "금액", type: "amount", header: "금 액" },
    ],
    rows: buildDirectExpenseRows(직접경비, ["제출도서 인쇄비", "주민설명회 운영비", "현장조사 경비"]),
    totalColumns: ["금액"],
  });

  const wageTable = await environmentCalc.fetchWageTableRows(admin.firestore());
  const wageSheet = wb.addWorksheet("8.노임단가");
  excelLib.buildListSheet(wageSheet, {
    title: "노   임   단   가",
    columns: [
      { key: "직종명", type: "name", header: "직 종 명", width: 14 },
      ...["기계설비", "전기", "정보통신", "건설", "환경", "원자력", "기타"].map((f) => ({ key: f, type: "amount", header: f, width: 12 })),
    ],
    rows: wageTable,
    totalColumns: [],
  });
  // 표(직종명+7개 분야, H열까지) 바로 옆 I열에 붙인다 — 인쇄 영역도 이 이미지까지 포함하도록
  // L열까지 넓혀뒀다(excelReportLibrary.js의 applyCleanPrintFrame, "8.노임단가" 전용 여유 4칸
  // 참고, 2027-01-02 사용자 보고).
  excelLib.embedReferenceImage(wb, wageSheet, { buffer: readWageNoticeImage(), col: 8, row: 0, width: 480, height: 679 });

  excelLib.buildEngineeringInsuranceSheet(wb.addWorksheet(RURAL_MAINTENANCE_INSURANCE_SHEET), { 견적액: 손해공제비기본값 });

  wb.eachSheet((ws) => excelLib.applyCleanPrintFrame(ws));

  return Buffer.from(await wb.xlsx.writeBuffer());
}

const RURAL_MAINTENANCE_SCHEDULE_CATEGORIES = [
  "1. 대상지 현황 및 여건 분석", "2. 사업 기본방향", "3. 사업 추진 계획", "4. 투자계획", "5. 성과품 작성", "6. 기술협의",
];
const RURAL_MAINTENANCE_SCHEDULE_WEIGHTS = [15, 15, 30, 15, 15, 10];

async function buildRuralMaintenanceDirective({ 용역명, 발주기관명, 과업대상지, 과업기간표시, 과업기간일수, input, 추가요구사항, 문단수정 }) {
  const templatePath = path.join(__dirname, "serviceBlueprint", "ruralMaintenance", "templates", "directive.hwpx");
  const zip = await JSZip.loadAsync(fs.readFileSync(templatePath));
  const sectionNames = Object.keys(zip.files).filter((n) => /^Contents\/section\d+\.xml$/i.test(n));

  const today = new Date().toISOString().slice(0, 10);
  const valueByToken = {
    "용역명": 용역명,
    "날짜": today,
    "발주기관명": 발주기관명,
    "과업대상지": 과업대상지,
    "과업기간": 과업기간표시,
  };

  let scheduleTableXml = "";
  if (Number.isFinite(과업기간일수) && 과업기간일수 > 0) {
    ({ xml: scheduleTableXml } = scheduleTableLib.buildScheduleTableXml({
      categories: RURAL_MAINTENANCE_SCHEDULE_CATEGORIES,
      totalDays: 과업기간일수,
      weights: RURAL_MAINTENANCE_SCHEDULE_WEIGHTS,
      usableWidth: LEAKFAMILY_USABLE_WIDTH,
      emptyBorderFillIDRef: "4",
      filledBorderFillIDRef: "5",
      tblBorderFillIDRef: "4",
    }));
  }

  for (const name of sectionNames) {
    let xml = await zip.file(name).async("string");
    xml = applyParagraphEdits(xml, 문단수정);
    xml = applyGenericExtraClauses(xml, 추가요구사항);
    xml = insertAfterParagraphText(xml, "Ⅳ. 예정공정표", scheduleTableXml, { last: true });
    xml = xml.replace(/\{\{([^}]+)\}\}/g, (m, token) => {
      const value = valueByToken[token.trim()];
      return value != null ? escapeXml(value) : m;
    });
    zip.file(name, xml);
  }

  return zip.generateAsync({ type: "nodebuffer" });
}

exports.generateRuralMaintenanceDocuments = onCall({ memory: "512MiB", timeoutSeconds: 60 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const data = request.data || {};
  const 용역명 = String(data.용역명 || "").trim();
  const 발주기관명 = String(data.발주기관명 || "").trim();
  const 과업대상지 = String(data.과업대상지 || "").trim();
  const 과업기간일수 = Number(data.과업기간일수);
  if (!용역명 || !발주기관명 || !과업대상지) {
    throw new HttpsError("invalid-argument", "용역명·발주기관명·과업대상지를 모두 입력해주세요.");
  }
  if (!Number.isFinite(과업기간일수) || 과업기간일수 <= 0) {
    throw new HttpsError("invalid-argument", "과업기간(일수)을 올바르게 입력해주세요.");
  }

  const input = assertRuralMaintenanceInput(data);
  const { criteriaRows, wageByGrade, criteriaResult, labor, statement, ratiosByItem } = await runRuralMaintenanceCalculation(input);
  await consumeGeneration(uid);

  const 과업기간표시 = environmentCalc.formatPeriod(과업기간일수);

  const 추가요구사항 = sanitizeExtraClauses(data.추가요구사항);
  const 문단수정 = sanitizeParagraphEdits(data.문단수정);
  const [xlsxBuf, hwpxBuf] = await Promise.all([
    buildRuralMaintenanceExcel({ 용역명, 발주기관명, 과업대상지, 과업기간표시, input, criteriaRows, wageByGrade, criteriaResult, labor, statement, ratiosByItem }),
    buildRuralMaintenanceDirective({ 추가요구사항, 문단수정, 용역명, 발주기관명, 과업대상지, 과업기간표시, 과업기간일수, input }),
  ]);

  return {
    fileBaseName: 용역명,
    도급예정액: statement.도급예정액,
    statement,
    xlsxBase64: xlsxBuf.toString("base64"),
    hwpxBase64: hwpxBuf.toString("base64"),
  };
});

exports.previewRuralMaintenanceDirective = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const data = request.data || {};
  const 용역명 = String(data.용역명 || "").trim();
  const 발주기관명 = String(data.발주기관명 || "").trim();
  const 과업대상지 = String(data.과업대상지 || "").trim();
  const 과업기간일수 = Number(data.과업기간일수);
  if (!용역명 || !발주기관명 || !과업대상지) {
    throw new HttpsError("invalid-argument", "용역명·발주기관명·과업대상지를 모두 입력해주세요.");
  }
  if (!Number.isFinite(과업기간일수) || 과업기간일수 <= 0) {
    throw new HttpsError("invalid-argument", "과업기간(일수)을 올바르게 입력해주세요.");
  }

  const input = assertRuralMaintenanceInput(data);
  const 과업기간표시 = environmentCalc.formatPeriod(과업기간일수);

  const 추가요구사항 = sanitizeExtraClauses(data.추가요구사항);
  const 문단수정 = sanitizeParagraphEdits(data.문단수정);
  const hwpxBuf = await buildRuralMaintenanceDirective({ 추가요구사항, 문단수정, 용역명, 발주기관명, 과업대상지, 과업기간표시, 과업기간일수, input });
  return { previewText: await extractReadableText(hwpxBuf) };
});

async function prepareRuralMaintenanceItem(rawInput) {
  const input = assertRuralMaintenanceInput(rawInput);
  const { criteriaRows, wageByGrade, criteriaResult, labor } = await runRuralMaintenanceCalculation(input);
  const corr = ruralMaintenanceCalc.computeCorrectionFactors(input);
  const rows = criteriaRows.map((row, i) => ({
    업무구분: `${row.업무구분} - ${row.세부항목}`,
    단위: row.단위,
    기간: labor.rows[i].기간 || 1,
    기준grades: row.grades,
    grades: criteriaResult[i].grades,
    적용배율: criteriaResult[i].적용배율,
    환산계수: criteriaResult[i].환산계수,
    보정계수: criteriaResult[i].보정계수,
    비고: `환산계수${row.환산계수 || "없음"}`,
  }));
  const unitPriceItemDefs = criteriaResult.map((row, i) => ({
    품목명: `${row.업무구분} ${row.세부항목}`,
    기간: labor.rows[i].기간 || 1,
    등급별: ruralMaintenanceCalc.GRADES.filter((g) => row.grades[g] > 0).map((g) => ({ 등급: g, 인원: row.grades[g] })),
    조정됨: row.조정됨,
  }));
  return {
    key: "ruralMaintenance", label: "농촌공간정비사업",
    GRADES: ruralMaintenanceCalc.GRADES, SECTOR_COL: RURAL_MAINTENANCE_SECTOR_COL, wageKeyByGrade: {}, wageByGrade,
    rows,
    사업조건: [
      { 항목: "정비지구 면적", 값: `${input.정비지구면적.toLocaleString("ko-KR")}㎡` },
      input.이전지구면적 > 0 ? { 항목: "이전지구 면적", 값: `${input.이전지구면적.toLocaleString("ko-KR")}㎡` } : null,
    ].filter(Boolean),
    적용계수: [
      { 항목: "보정계수(정비대상시설수)", 값: corr.보정시설수 },
      { 항목: "보정계수(마을수)", 값: corr.보정마을수 },
      { 항목: "보정계수(인구수)", 값: corr.보정인구수 },
    ],
    unitPriceItemDefs,
    직접인건비: labor.직접인건비,
    직접경비: (input.rates && input.rates.직접경비) ?? 5000000,
    설명: "낡거나 혐오시설을 정비하거나 다른 부지로 이전하는 농촌공간정비사업 기본계획 수립 용역",
    referenceImages: { basketFolder: "ruralMaintenance", variant: null },
  };
}
// ════════════════════════════════════════════════════════════════════════
// 농촌공간 재구조화 및 재생 — ruralRestructuring (기본계획/시행계획 "별도 품" 2개로 등록)
//
// 사용자 결정(2026-12-25): 기본계획과 시행계획은 dam/waterworks처럼 한 품목 안에서 "단계"
// 질문으로 고르게 하지 않고, 처음부터 완전히 별도의 품목(SERVICES 키 2개)으로 카탈로그에
// 등록한다 — 두 계획이 서로 다른 발주 단위라 같은 품목의 "단계"로 묶는 게 부적절하다는 판단.
// 둘 다 필요한 사용자는 기존 복합생성(품목 최대 3개 묶음) 기능으로 두 품목을 각각 골라 묶으면
// 된다(COMBINED_ADAPTERS에 ruralRestructuringBasic/ruralRestructuringImplementation 둘 다 등록).
// ════════════════════════════════════════════════════════════════════════

const RURAL_RESTRUCTURING_SECTOR_COL = 8; // 노임단가표 "기타"(농림분야 포함) 열
const RURAL_RESTRUCTURING_FACTOR_SHEET = "6.보정계수·환산계수 산출";
const RURAL_RESTRUCTURING_INSURANCE_SHEET = "9.엔지니어링공제비";
const RURAL_RESTRUCTURING_VARIANT_LABEL = { basic: "기본계획", implementation: "시행계획" };

function assertRuralRestructuringInput(data, variant) {
  const d = data || {};
  const num = (v) => Math.max(0, Number(v) || 0);
  const common = { rates: d.rates ? d.rates : {}, 조정항목: sanitizeAdjustments(d.조정항목), variant };

  if (variant === "basic") {
    const input = {
      ...common,
      대상지역면적: num(d.대상지역면적),
      읍면개소수: num(d.읍면개소수),
      주민공람공청회횟수: num(d.주민공람공청회횟수),
      관계기관협의횟수: num(d.관계기관협의횟수),
      의회의견청취횟수: num(d.의회의견청취횟수),
      위원회자문심의지원횟수: num(d.위원회자문심의지원횟수),
      인구: num(d.인구),
    };
    if (input.대상지역면적 <= 0) {
      throw new HttpsError("invalid-argument", "대상지역 면적(㎢)을 입력해주세요.");
    }
    return input;
  }

  const input = {
    ...common,
    후보개소수: num(d.후보개소수),
    지정개소수: num(d.지정개소수),
    계획면적: num(d.계획면적),
    읍면개소수: num(d.읍면개소수),
    주민공람공청회횟수: num(d.주민공람공청회횟수),
    관계기관협의횟수: num(d.관계기관협의횟수),
    의회의견청취횟수: num(d.의회의견청취횟수),
    위원회자문심의지원횟수: num(d.위원회자문심의지원횟수),
  };
  if (input.계획면적 <= 0) {
    throw new HttpsError("invalid-argument", "계획 면적(㎡)을 입력해주세요.");
  }
  return input;
}

async function runRuralRestructuringCalculation(variant, input) {
  const db = admin.firestore();
  const [criteriaRows, wageByGrade] = await Promise.all([
    ruralRestructuringCalc.fetchCriteriaRows(db, variant),
    ruralRestructuringCalc.fetchWageByGrade(db),
  ]);
  let criteriaResult = ruralRestructuringCalc.computeCriteriaResult(variant, criteriaRows, input);
  let adjustmentNotes = [];
  let ratiosByItem = {};
  if (input.조정항목 && input.조정항목.length) {
    const baseLabor = ruralRestructuringCalc.computeLaborCost(criteriaResult, wageByGrade);
    const applied = applyItemAdjustments(criteriaResult, baseLabor.rows, input.조정항목);
    criteriaResult = applied.criteriaResult;
    adjustmentNotes = applied.notes;
    ratiosByItem = applied.ratiosByItem;
  }
  const labor = ruralRestructuringCalc.computeLaborCost(criteriaResult, wageByGrade);
  const statement = environmentCalc.computeStatement(labor.직접인건비, input.rates);
  return { criteriaRows, wageByGrade, criteriaResult, labor, statement, adjustmentNotes, ratiosByItem };
}

function ruralRestructuringTechnicalRows(labor, criteriaRows) {
  return labor.rows
    .map((r, i) => ({
      업무구분: r.업무구분, 세부항목: r.세부항목, 단위: r.단위, grades: r.grades, 기간: r.기간, 계: r.계,
      정의: criteriaRows[i] && criteriaRows[i].정의,
      조정됨: !!r.조정됨, 조정사유: r.조정사유,
    }))
    .filter((r) => r.계 > 0 || r.조정됨);
}

function ruralRestructuringFactorRows(variant, criteriaRows, criteriaResult, corr) {
  return criteriaRows.map((row, i) => {
    const notes = [`환산계수 ${row.환산계수 || "없음"}`];
    if (variant === "basic") {
      if (row.보정읍면) notes.push(`읍면 보정×${corr.보정읍면}`);
      if (row.보정인구밀도) notes.push(`인구밀도 보정×${corr.보정인구밀도}`);
    }
    const entry = {
      업무구분: `${row.업무구분} - ${row.세부항목}`,
      환산계수: criteriaResult[i].환산계수,
      보정계수: criteriaResult[i].보정계수,
      비고: notes.join(" + "),
    };
    ruralRestructuringCalc.GRADES.forEach((g) => {
      entry[`기준_${g}`] = row.grades[g] || "";
      entry[`최종_${g}`] = criteriaResult[i].grades[g] || "";
    });
    return entry;
  });
}

async function buildRuralRestructuringExcel(variant, {
  용역명, 발주기관명, 과업대상지, 과업기간표시,
  input, criteriaRows, wageByGrade, criteriaResult, labor, statement,
  ratiosByItem = {},
}) {
  const ExcelJS = require("exceljs");

  const corr = variant === "basic" ? ruralRestructuringCalc.computeBasicCorrectionFactors(input) : null;
  const factorRows = ruralRestructuringFactorRows(variant, criteriaRows, criteriaResult, corr);

  const 사업조건 = variant === "basic"
    ? [
        { 항목: "대상지역 면적", 값: `${input.대상지역면적.toLocaleString("ko-KR")}㎢` },
        { 항목: "읍ㆍ면 개소수", 값: `${input.읍면개소수}개` },
        { 항목: "인구", 값: `${input.인구.toLocaleString("ko-KR")}명` },
        { 항목: "주민공람ㆍ공청회 횟수", 값: `${input.주민공람공청회횟수}회` },
        { 항목: "관계기관 협의 횟수", 값: `${input.관계기관협의횟수}회` },
        { 항목: "의회의견 청취 횟수", 값: `${input.의회의견청취횟수}회` },
        { 항목: "위원회 자문ㆍ심의 지원 횟수", 값: `${input.위원회자문심의지원횟수}회` },
      ]
    : [
        { 항목: "계획 면적", 값: `${input.계획면적.toLocaleString("ko-KR")}㎡` },
        { 항목: "농촌특화지구 후보 개소수", 값: `${input.후보개소수}개` },
        { 항목: "농촌특화지구 지정 개소수", 값: `${input.지정개소수}개` },
        { 항목: "읍ㆍ면 개소수", 값: `${input.읍면개소수}개` },
        { 항목: "주민공람ㆍ공청회 횟수", 값: `${input.주민공람공청회횟수}회` },
        { 항목: "관계기관 협의 횟수", 값: `${input.관계기관협의횟수}회` },
        { 항목: "의회의견 청취 횟수", 값: `${input.의회의견청취횟수}회` },
        { 항목: "위원회 자문ㆍ심의 지원 횟수", 값: `${input.위원회자문심의지원횟수}회` },
      ];
  const 적용계수 = variant === "basic"
    ? [
        { 항목: "보정계수(읍ㆍ면 개소수)", 값: corr.보정읍면 },
        { 항목: "보정계수(인구밀도)", 값: corr.보정인구밀도 },
      ]
    : [];
  const 과업별시작행 = excelLib.factorSheetTaskStartRow(사업조건.length, 적용계수.length);

  const laborItems = criteriaRows.map((row, i) => ({
    업무구분: `${row.업무구분} - ${row.세부항목}`,
    단위: row.단위,
    기간: labor.rows[i].기간 || 1,
    counts: row.grades,
    환산계수: excelLib.formulaCell(`'${RURAL_RESTRUCTURING_FACTOR_SHEET}'!B${과업별시작행 + i}`, factorRows[i].환산계수),
    보정계수: adjustedFactorCell(`'${RURAL_RESTRUCTURING_FACTOR_SHEET}'!C${과업별시작행 + i}`, factorRows[i].보정계수, ratiosByItem[row.업무구분]),
    조정됨: ratiosByItem[row.업무구분] != null,
  }));
  const { rows: rrLaborRows, 직접인건비 } = excelLib.buildLaborRows(laborItems, ruralRestructuringCalc.GRADES, wageByGrade, RURAL_RESTRUCTURING_SECTOR_COL, 3, {}, { splitFactors: true });
  const rrMoneyCol = excelLib.gradeColLetter(ruralRestructuringCalc.GRADES.length + 4);
  const laborRange = `${rrMoneyCol}3:${rrMoneyCol}${2 + laborItems.length}`;

  const { rates } = statement;
  const byType = Object.fromEntries(statement.rows.map((r) => [r.공종, r.금액]));
  const 직접경비 = rates.직접경비;
  const 제경비 = byType["제경비"];
  const 기술료 = byType["기술료"];
  const 소계 = 직접인건비 + 직접경비 + 제경비 + 기술료;
  const 손해공제비기본값 = byType["손해공제비"];
  const 합계 = 소계 + 손해공제비기본값;
  const 부가세 = byType["부가가치세"];
  const 총용역비 = statement.도급예정액;

  const today = new Date();
  const 연도 = `${today.getFullYear()}년`;
  const 작성연월 = `${today.getFullYear()}년 ${today.getMonth() + 1}월`;

  const wb = new ExcelJS.Workbook();

  excelLib.buildCoverPageSheet(wb.addWorksheet("1.설계표지"), { 연도, 용역명, 발주기관명 });

  excelLib.buildSummarySheet(wb.addWorksheet("2.갑지"), {
    용역명,
    작성연월,
    사업위치: 과업대상지,
    사업개요: [`농촌공간 재구조화 및 재생 ${RURAL_RESTRUCTURING_VARIANT_LABEL[variant]} 수립(세부내역 7.경비·산출내역서 참조)`],
    사업기간: 과업기간표시,
    총용역비: excelLib.formulaCell("'3.총괄'!K22", 총용역비),
    순용역비: excelLib.formulaCell("'3.총괄'!K18", 합계),
    부가가치세: excelLib.formulaCell("'3.총괄'!K20", 부가세),
    발주기관명,
  });

  excelLib.buildOverallSheet(wb.addWorksheet("3.총괄"), {
    용역명,
    rows: [
      { label: "1. 직접인건비", 노무비: excelLib.formulaCell(`SUM('5.투입인원수 산정'!${laborRange})`, 직접인건비), 합계금액: excelLib.formulaCell("F4", 직접인건비) },
      { label: "2. 직접경비", 경비금액: excelLib.formulaCell("'7.경비'!F6", 직접경비), 합계금액: excelLib.formulaCell("J6", 직접경비) },
      { label: "3. 제경비", 합계금액: excelLib.formulaCell("K4*110/100", 제경비), 비고: `직접인건비×${rates.제경비율}%` },
      { label: "4. 기술료", 합계금액: excelLib.formulaCell("(K4+K8)*20/100", 기술료), 비고: `(직접인건비+제경비)×${rates.기술료율}%` },
      { label: "소   계", 합계금액: excelLib.formulaCell("SUM(K4:K10)", 소계), bold: true },
      { label: "5. 손해배상공제료", 합계금액: excelLib.formulaCell(`'${RURAL_RESTRUCTURING_INSURANCE_SHEET}'!B5`, 손해공제비기본값), 비고: "엔지니어링공제조합 견적 반영" },
      { label: "6. 절   사", 합계금액: 0, 비고: "미적용(정책 미정)" },
      { label: "합   계", 합계금액: excelLib.formulaCell("SUM(K12:K16)", 합계), bold: true },
      { label: "7. 부가가치세", 합계금액: excelLib.formulaCell("K18*10/100", 부가세), 비고: `합계×${rates.부가세율}%` },
      { label: "총 용 역 비", 합계금액: excelLib.formulaCell("K18+K20", 총용역비), bold: true },
    ],
  });

  const unitPriceItemDefs = criteriaResult.map((row, i) => ({
    품목명: `${row.업무구분} ${row.세부항목}`,
    기간: labor.rows[i].기간 || 1,
    등급별: ruralRestructuringCalc.GRADES.filter((g) => row.grades[g] > 0).map((g) => ({
      등급: g,
      인원: excelLib.formulaCell(laborSheetCellRefSplit(ruralRestructuringCalc.GRADES, g, i), row.grades[g]),
    })),
    조정됨: row.조정됨,
  }));
  excelLib.buildUnitPriceListSheet(wb.addWorksheet("4.일위대가"), {
    items: excelLib.buildUnitPriceItems(unitPriceItemDefs, wageByGrade, RURAL_RESTRUCTURING_SECTOR_COL),
  });

  const laborSheet = wb.addWorksheet("5.투입인원수 산정");
  excelLib.buildLaborEstimateSheet(laborSheet, { GRADES: ruralRestructuringCalc.GRADES, rows: rrLaborRows, splitFactors: true });
  excelLib.embedReferenceImages(wb, laborSheet, {
    buffers: readCriteriaImages("ruralRestructuring", "투입인원수_산정기준", variant),
    startCol: nextFreeCol(laborSheet), row: 0, width: 420, height: 594,
  });

  const factorSheet = wb.addWorksheet(RURAL_RESTRUCTURING_FACTOR_SHEET);
  const factorSheetResult = excelLib.buildFactorSheet(factorSheet, {
    사업조건,
    적용계수,
    과업별적용: {
      columns: [
        { key: "업무구분", type: "name", header: "업 무 구 분" },
        { key: "환산계수", type: "qty", header: "환산계수" },
        { key: "보정계수", type: "qty", header: "보정계수" },
        { key: "비고", type: "note", header: "비 고" },
        ...ruralRestructuringCalc.GRADES.map((g) => ({ key: `기준_${g}`, type: "qty", header: `${g}\n(기준)` })),
        ...ruralRestructuringCalc.GRADES.map((g) => ({ key: `최종_${g}`, type: "qty", header: `${g}\n(최종)` })),
      ],
      rows: factorRows,
    },
  });
  if (factorSheetResult.과업별시작행 !== 과업별시작행) {
    throw new Error(`"5.투입인원수 산정"이 참조한 행(${과업별시작행})과 실제 "${RURAL_RESTRUCTURING_FACTOR_SHEET}" 레이아웃이 어긋났다.`);
  }
  excelLib.embedReferenceImages(wb, factorSheet, {
    buffers: readCriteriaImages("ruralRestructuring", "환산계수_보정계수", variant),
    startCol: nextFreeCol(factorSheet), row: 0, width: 420, height: 594,
  });

  excelLib.buildListSheet(wb.addWorksheet("7.경비"), {
    title: "단   가   산   출   서",
    columns: [
      { key: "항목", type: "name", header: "항 목" },
      { key: "산출내역", type: "spec", header: "산 출 내 역", width: 32 },
      { key: "수량", type: "qty", header: "수 량" },
      { key: "단위", type: "unit", header: "단 위" },
      { key: "단가", type: "amount", header: "단 가" },
      { key: "금액", type: "amount", header: "금 액" },
    ],
    rows: buildDirectExpenseRows(직접경비, ["제출도서 인쇄비", "주민설명회 운영비", "현장조사 경비"]),
    totalColumns: ["금액"],
  });

  const wageTable = await environmentCalc.fetchWageTableRows(admin.firestore());
  const wageSheet = wb.addWorksheet("8.노임단가");
  excelLib.buildListSheet(wageSheet, {
    title: "노   임   단   가",
    columns: [
      { key: "직종명", type: "name", header: "직 종 명", width: 14 },
      ...["기계설비", "전기", "정보통신", "건설", "환경", "원자력", "기타"].map((f) => ({ key: f, type: "amount", header: f, width: 12 })),
    ],
    rows: wageTable,
    totalColumns: [],
  });
  // 표(직종명+7개 분야, H열까지) 바로 옆 I열에 붙인다 — 인쇄 영역도 이 이미지까지 포함하도록
  // L열까지 넓혀뒀다(excelReportLibrary.js의 applyCleanPrintFrame, "8.노임단가" 전용 여유 4칸
  // 참고, 2027-01-02 사용자 보고).
  excelLib.embedReferenceImage(wb, wageSheet, { buffer: readWageNoticeImage(), col: 8, row: 0, width: 480, height: 679 });

  excelLib.buildEngineeringInsuranceSheet(wb.addWorksheet(RURAL_RESTRUCTURING_INSURANCE_SHEET), { 견적액: 손해공제비기본값 });

  wb.eachSheet((ws) => excelLib.applyCleanPrintFrame(ws));

  return Buffer.from(await wb.xlsx.writeBuffer());
}

const RURAL_RESTRUCTURING_SCHEDULE_CATEGORIES_BY_VARIANT = {
  basic: ["1. 현황 및 여건 분석", "2. 기본구상", "3. 부문계획", "4. 농촌특화지구 운용 및 관리계획", "5. 계획의 실행 및 성과관리", "6. 성과품 작성", "7. 기술협의"],
  implementation: ["1. 현황 및 여건 분석", "2. 기본구상", "3. 세부사업 발굴 및 선정", "4. 사업계획", "5. 농촌특화지구 지정에 관한 사항", "6. 계획의 실행 및 성과관리", "7. 성과품 작성", "8. 기술협의"],
};
const RURAL_RESTRUCTURING_SCHEDULE_WEIGHTS_BY_VARIANT = {
  basic: [10, 15, 20, 20, 15, 15, 5],
  implementation: [10, 10, 15, 15, 15, 15, 15, 5],
};

async function buildRuralRestructuringDirective(variant, { 용역명, 발주기관명, 과업대상지, 과업기간표시, 과업기간일수, input, 추가요구사항, 문단수정 }) {
  const templatePath = path.join(__dirname, "serviceBlueprint", "ruralRestructuring", "templates", `directive_${variant}.hwpx`);
  const zip = await JSZip.loadAsync(fs.readFileSync(templatePath));
  const sectionNames = Object.keys(zip.files).filter((n) => /^Contents\/section\d+\.xml$/i.test(n));

  const today = new Date().toISOString().slice(0, 10);
  const valueByToken = {
    "용역명": 용역명,
    "날짜": today,
    "발주기관명": 발주기관명,
    "과업대상지": 과업대상지,
    "과업기간": 과업기간표시,
  };

  const scheduleCategories = RURAL_RESTRUCTURING_SCHEDULE_CATEGORIES_BY_VARIANT[variant];
  let scheduleTableXml = "";
  if (scheduleCategories && Number.isFinite(과업기간일수) && 과업기간일수 > 0) {
    ({ xml: scheduleTableXml } = scheduleTableLib.buildScheduleTableXml({
      categories: scheduleCategories,
      totalDays: 과업기간일수,
      weights: RURAL_RESTRUCTURING_SCHEDULE_WEIGHTS_BY_VARIANT[variant],
      usableWidth: LEAKFAMILY_USABLE_WIDTH,
      emptyBorderFillIDRef: "4",
      filledBorderFillIDRef: "5",
      tblBorderFillIDRef: "4",
    }));
  }

  for (const name of sectionNames) {
    let xml = await zip.file(name).async("string");
    xml = applyParagraphEdits(xml, 문단수정);
    xml = applyGenericExtraClauses(xml, 추가요구사항);
    xml = insertAfterParagraphText(xml, "Ⅳ. 예정공정표", scheduleTableXml, { last: true });
    xml = xml.replace(/\{\{([^}]+)\}\}/g, (m, token) => {
      const value = valueByToken[token.trim()];
      return value != null ? escapeXml(value) : m;
    });
    zip.file(name, xml);
  }

  return zip.generateAsync({ type: "nodebuffer" });
}

function makeRuralRestructuringService(variant, suffix) {
  const calcFnName = `calculateRuralRestructuring${suffix}Fee`;
  exports[calcFnName] = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
    const uid = request.auth && request.auth.uid;
    if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

    const input = assertRuralRestructuringInput(request.data, variant);
    const { criteriaRows, labor, statement, adjustmentNotes } = await runRuralRestructuringCalculation(variant, input);
    return {
      technicalRows: ruralRestructuringTechnicalRows(labor, criteriaRows),
      직접인건비: labor.직접인건비, statement, adjustmentNotes,
    };
  });

  const genFnName = `generateRuralRestructuring${suffix}Documents`;
  exports[genFnName] = onCall({ memory: "512MiB", timeoutSeconds: 60 }, async (request) => {
    const uid = request.auth && request.auth.uid;
    if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

    const data = request.data || {};
    const 용역명 = String(data.용역명 || "").trim();
    const 발주기관명 = String(data.발주기관명 || "").trim();
    const 과업대상지 = String(data.과업대상지 || "").trim();
    const 과업기간일수 = Number(data.과업기간일수);
    if (!용역명 || !발주기관명 || !과업대상지) {
      throw new HttpsError("invalid-argument", "용역명·발주기관명·과업대상지를 모두 입력해주세요.");
    }
    if (!Number.isFinite(과업기간일수) || 과업기간일수 <= 0) {
      throw new HttpsError("invalid-argument", "과업기간(일수)을 올바르게 입력해주세요.");
    }

    const input = assertRuralRestructuringInput(data, variant);
    const { criteriaRows, wageByGrade, criteriaResult, labor, statement, ratiosByItem } = await runRuralRestructuringCalculation(variant, input);
    await consumeGeneration(uid);

    const 과업기간표시 = environmentCalc.formatPeriod(과업기간일수);
    const 추가요구사항 = sanitizeExtraClauses(data.추가요구사항);
    const 문단수정 = sanitizeParagraphEdits(data.문단수정);
    const [xlsxBuf, hwpxBuf] = await Promise.all([
      buildRuralRestructuringExcel(variant, { 용역명, 발주기관명, 과업대상지, 과업기간표시, input, criteriaRows, wageByGrade, criteriaResult, labor, statement, ratiosByItem }),
      buildRuralRestructuringDirective(variant, { 추가요구사항, 문단수정, 용역명, 발주기관명, 과업대상지, 과업기간표시, 과업기간일수, input }),
    ]);

    return {
      fileBaseName: 용역명,
      도급예정액: statement.도급예정액,
      statement,
      xlsxBase64: xlsxBuf.toString("base64"),
      hwpxBase64: hwpxBuf.toString("base64"),
    };
  });

  const previewFnName = `previewRuralRestructuring${suffix}Directive`;
  exports[previewFnName] = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
    const uid = request.auth && request.auth.uid;
    if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

    const data = request.data || {};
    const 용역명 = String(data.용역명 || "").trim();
    const 발주기관명 = String(data.발주기관명 || "").trim();
    const 과업대상지 = String(data.과업대상지 || "").trim();
    const 과업기간일수 = Number(data.과업기간일수);
    if (!용역명 || !발주기관명 || !과업대상지) {
      throw new HttpsError("invalid-argument", "용역명·발주기관명·과업대상지를 모두 입력해주세요.");
    }
    if (!Number.isFinite(과업기간일수) || 과업기간일수 <= 0) {
      throw new HttpsError("invalid-argument", "과업기간(일수)을 올바르게 입력해주세요.");
    }

    const input = assertRuralRestructuringInput(data, variant);
    const 과업기간표시 = environmentCalc.formatPeriod(과업기간일수);
    const 추가요구사항 = sanitizeExtraClauses(data.추가요구사항);
    const 문단수정 = sanitizeParagraphEdits(data.문단수정);
    const hwpxBuf = await buildRuralRestructuringDirective(variant, { 추가요구사항, 문단수정, 용역명, 발주기관명, 과업대상지, 과업기간표시, 과업기간일수, input });
    return { previewText: await extractReadableText(hwpxBuf) };
  });
}

makeRuralRestructuringService("basic", "Basic");
makeRuralRestructuringService("implementation", "Implementation");

async function prepareRuralRestructuringItem(variant, rawInput) {
  const input = assertRuralRestructuringInput(rawInput, variant);
  const { criteriaRows, wageByGrade, criteriaResult, labor } = await runRuralRestructuringCalculation(variant, input);
  const rows = criteriaRows.map((row, i) => ({
    업무구분: `${row.업무구분} - ${row.세부항목}`,
    단위: row.단위,
    기간: labor.rows[i].기간 || 1,
    기준grades: row.grades,
    grades: criteriaResult[i].grades,
    적용배율: criteriaResult[i].적용배율,
    환산계수: criteriaResult[i].환산계수,
    보정계수: criteriaResult[i].보정계수,
    비고: `환산계수${row.환산계수 || "없음"}`,
  }));
  const unitPriceItemDefs = criteriaResult.map((row, i) => ({
    품목명: `${row.업무구분} ${row.세부항목}`,
    기간: labor.rows[i].기간 || 1,
    등급별: ruralRestructuringCalc.GRADES.filter((g) => row.grades[g] > 0).map((g) => ({ 등급: g, 인원: row.grades[g] })),
    조정됨: row.조정됨,
  }));
  const corr = variant === "basic" ? ruralRestructuringCalc.computeBasicCorrectionFactors(input) : null;
  return {
    key: `ruralRestructuring${variant === "basic" ? "Basic" : "Implementation"}`,
    label: `농촌공간 재구조화 및 재생 - ${RURAL_RESTRUCTURING_VARIANT_LABEL[variant]}`,
    GRADES: ruralRestructuringCalc.GRADES, SECTOR_COL: RURAL_RESTRUCTURING_SECTOR_COL, wageKeyByGrade: {}, wageByGrade,
    rows,
    사업조건: variant === "basic"
      ? [{ 항목: "대상지역 면적", 값: `${input.대상지역면적.toLocaleString("ko-KR")}㎢` }]
      : [{ 항목: "계획 면적", 값: `${input.계획면적.toLocaleString("ko-KR")}㎡` }],
    적용계수: variant === "basic"
      ? [{ 항목: "보정계수(읍ㆍ면 개소수)", 값: corr.보정읍면 }, { 항목: "보정계수(인구밀도)", 값: corr.보정인구밀도 }]
      : [],
    unitPriceItemDefs,
    직접인건비: labor.직접인건비,
    직접경비: (input.rates && input.rates.직접경비) ?? 5000000,
    설명: `농촌공간 재구조화 및 재생 ${RURAL_RESTRUCTURING_VARIANT_LABEL[variant]} 수립 용역`,
    referenceImages: { basketFolder: "ruralRestructuring", variant },
  };
}
async function prepareRuralRestructuringBasicItem(rawInput) {
  return prepareRuralRestructuringItem("basic", rawInput);
}
async function prepareRuralRestructuringImplementationItem(rawInput) {
  return prepareRuralRestructuringItem("implementation", rawInput);
}

// ============================================================================
// 65. 전기설비 엔지니어링 (electricalEngineering) — variant "diagnosis"(제2장 전기설비진단) /
// "systemAnalysis"(제3장 전력계통분석). 두 variant가 폴더 하나(electricalEngineering)를
// 공유하되 카탈로그에는 별도 품목 2개로 노출한다(ruralRestructuring과 같은 구조).
// 이 바구니엔 "조정항목(사후 수량 보정)"이 필요 없어 ruralRestructuring보다 단순하게
// criteriaResult → labor 한 번으로 바로 끝낸다.
// ============================================================================
const ELECTRICAL_ENGINEERING_SECTOR_COL = 3; // 노임단가표 "전기" 열(VLOOKUP 열번호) — electricalEngineeringCalc.WAGE_FIELD와 일치
const ELECTRICAL_ENGINEERING_FACTOR_SHEET = "6.보정계수·환산계수 산출";
const ELECTRICAL_ENGINEERING_INSURANCE_SHEET = "9.엔지니어링공제비";
const ELECTRICAL_ENGINEERING_VARIANT_LABEL = { diagnosis: "전기설비진단", systemAnalysis: "전력계통분석" };
const ELECTRICAL_ENGINEERING_DIAGNOSIS_N_LABELS = {
  2: "개소수", 3: "회로수", 4: "BAY수", 5: "변압기수", 6: "차단기수", 7: "보호계전기수",
  8: "CT수", 9: "PT수", 10: "피뢰서지흡수기수", 11: "피뢰설비개소수", 12: "커패시터대수",
  13: "접지설비개소수", 14: "비상발전기대수", 15: "전력품질개소수", 16: "회전기대수",
};
const ELECTRICAL_ENGINEERING_SYSTEM_ANALYSIS_N_LABELS = {
  1: "회로수(변압기ㆍ케이블ㆍ전동기ㆍ발전기)", 2: "계전기대수", 3: "보호계전기대수",
  4: "회로수(부하설비 포함)", 5: "전동기대수", 6: "배ㆍ분전반수", 7: "개소수(접지설계 대상)",
  8: "회로수(고조파발생원 포함)",
};

function assertElectricalEngineeringInput(data, variant) {
  const d = data || {};
  const num = (v) => Math.max(0, Number(v) || 0);
  const rates = d.rates ? d.rates : {};

  if (variant === "diagnosis") {
    return {
      variant,
      N: {
        2: num(d.개소수), 3: num(d.회로수), 4: num(d.BAY수), 5: num(d.변압기수),
        6: num(d.차단기수), 7: num(d.보호계전기수), 8: num(d.CT수), 9: num(d.PT수),
        10: num(d.피뢰서지흡수기수), 11: num(d.피뢰설비개소수), 12: num(d.커패시터대수),
        13: num(d.접지설비개소수), 14: num(d.비상발전기대수), 15: num(d.전력품질개소수),
        16: num(d.회전기대수),
      },
      설비전압: num(d.설비전압),
      환경조건: d.환경조건 || "일반",
      계전기종류: d.계전기종류 || "아날로그",
      계전요소수: num(d.계전요소수),
      rates,
    };
  }
  if (variant === "systemAnalysis") {
    return {
      variant,
      N: {
        1: num(d.회로수1), 2: num(d.계전기대수), 3: num(d.보호계전기대수), 4: num(d.회로수4),
        5: num(d.전동기대수), 6: num(d.배분전반수), 7: num(d.접지설계개소수), 8: num(d.회로수8),
      },
      계전요소수: num(d.계전요소수),
      rates,
    };
  }
  throw new HttpsError("invalid-argument", `알 수 없는 variant입니다: ${variant}`);
}

async function runElectricalEngineeringCalculation(variant, input) {
  const db = admin.firestore();
  const [criteriaRows, wageByGrade] = await Promise.all([
    electricalEngineeringCalc.fetchCriteriaRows(db, variant),
    electricalEngineeringCalc.fetchWageByGrade(db),
  ]);
  const criteriaResult = electricalEngineeringCalc.computeCriteriaResult(variant, criteriaRows, input);
  const labor = electricalEngineeringCalc.computeLaborCost(criteriaResult, wageByGrade);
  const statement = environmentCalc.computeStatement(labor.직접인건비, input.rates);
  return { criteriaRows, wageByGrade, criteriaResult, labor, statement };
}

function electricalEngineeringTechnicalRows(labor, criteriaRows) {
  return labor.rows
    .map((r, i) => ({
      업무구분: r.업무구분, 세부항목: r.세부항목, 단위: r.단위, grades: r.grades, 기간: r.기간, 계: r.계,
      정의: criteriaRows[i] && criteriaRows[i].정의,
    }))
    .filter((r) => r.계 > 0);
}

// criteriaResult(calc.js)에 이미 적용배율·비고(실제로 적용된 보정계수 설명)가 들어있으므로
// 여기서 다시 계산하지 않고 그대로 가져다 쓴다.
function electricalEngineeringFactorRows(criteriaRows, criteriaResult) {
  return criteriaRows.map((row, i) => {
    const entry = {
      업무구분: `${row.업무구분}${row.세부항목 ? ` - ${row.세부항목}` : ""}`,
      환산계수: criteriaResult[i].환산계수,
      보정계수: criteriaResult[i].보정계수,
      비고: criteriaResult[i].비고,
    };
    electricalEngineeringCalc.GRADES.forEach((g) => {
      entry[`기준_${g}`] = row.grades[g] || "";
      entry[`최종_${g}`] = criteriaResult[i].grades[g] || "";
    });
    return entry;
  });
}

async function buildElectricalEngineeringExcel(variant, {
  용역명, 발주기관명, 과업대상지, 과업기간표시,
  input, criteriaRows, wageByGrade, criteriaResult, labor, statement,
}) {
  const ExcelJS = require("exceljs");

  const factorRows = electricalEngineeringFactorRows(criteriaRows, criteriaResult);

  const N_LABELS = variant === "diagnosis" ? ELECTRICAL_ENGINEERING_DIAGNOSIS_N_LABELS : ELECTRICAL_ENGINEERING_SYSTEM_ANALYSIS_N_LABELS;
  const nEntries = Object.entries(input.N)
    .filter(([, v]) => Number(v) > 0)
    .map(([code, v]) => ({ 항목: N_LABELS[code] || `환산계수${code}`, 값: `${v}개` }));

  const 사업조건 = variant === "diagnosis"
    ? [
        { 항목: "설비전압", 값: `${input.설비전압.toLocaleString("ko-KR")}kV` },
        { 항목: "환경조건", 값: input.환경조건 },
        { 항목: "계전기종류", 값: input.계전기종류 },
        { 항목: "계전요소수", 값: `${input.계전요소수}개` },
        ...nEntries,
      ]
    : [
        { 항목: "계전요소수", 값: `${input.계전요소수}개` },
        ...nEntries,
      ];

  const 적용계수 = variant === "diagnosis"
    ? [
        { 항목: "보정계수(환경조건)", 값: electricalEngineeringCalc.resolveEnvironmentFactor(input.환경조건) },
        { 항목: "보정계수(계전기종류)", 값: electricalEngineeringCalc.resolveRelayTypeFactor(input.계전기종류) },
        { 항목: "보정계수(계전요소수)", 값: electricalEngineeringCalc.resolveRelayElementFactorCh2(input.계전요소수) },
        { 항목: "보정계수(설비전압)", 값: electricalEngineeringCalc.resolveVoltageFactor(input.설비전압) },
      ]
    : [
        { 항목: "보정계수(계전요소수)", 값: electricalEngineeringCalc.resolveRelayElementFactorCh3(input.계전요소수) },
      ];
  const 과업별시작행 = excelLib.factorSheetTaskStartRow(사업조건.length, 적용계수.length);

  const laborItems = criteriaRows.map((row, i) => ({
    업무구분: `${row.업무구분}${row.세부항목 ? ` - ${row.세부항목}` : ""}`,
    단위: row.단위,
    기간: labor.rows[i].기간 || 1,
    counts: row.grades,
    환산계수: excelLib.formulaCell(`'${ELECTRICAL_ENGINEERING_FACTOR_SHEET}'!B${과업별시작행 + i}`, factorRows[i].환산계수),
    보정계수: excelLib.formulaCell(`'${ELECTRICAL_ENGINEERING_FACTOR_SHEET}'!C${과업별시작행 + i}`, factorRows[i].보정계수),
  }));
  const { rows: eeLaborRows, 직접인건비 } = excelLib.buildLaborRows(laborItems, electricalEngineeringCalc.GRADES, wageByGrade, ELECTRICAL_ENGINEERING_SECTOR_COL, 3, {}, { splitFactors: true });
  const eeMoneyCol = excelLib.gradeColLetter(electricalEngineeringCalc.GRADES.length + 4);
  const laborRange = `${eeMoneyCol}3:${eeMoneyCol}${2 + laborItems.length}`;

  const { rates } = statement;
  const byType = Object.fromEntries(statement.rows.map((r) => [r.공종, r.금액]));
  const 직접경비 = rates.직접경비;
  const 제경비 = byType["제경비"];
  const 기술료 = byType["기술료"];
  const 소계 = 직접인건비 + 직접경비 + 제경비 + 기술료;
  const 손해공제비기본값 = byType["손해공제비"];
  const 합계 = 소계 + 손해공제비기본값;
  const 부가세 = byType["부가가치세"];
  const 총용역비 = statement.도급예정액;

  const today = new Date();
  const 연도 = `${today.getFullYear()}년`;
  const 작성연월 = `${today.getFullYear()}년 ${today.getMonth() + 1}월`;

  const wb = new ExcelJS.Workbook();

  excelLib.buildCoverPageSheet(wb.addWorksheet("1.설계표지"), { 연도, 용역명, 발주기관명 });

  excelLib.buildSummarySheet(wb.addWorksheet("2.갑지"), {
    용역명,
    작성연월,
    사업위치: 과업대상지,
    사업개요: [`전기설비 엔지니어링(${ELECTRICAL_ENGINEERING_VARIANT_LABEL[variant]}) 용역(세부내역 7.경비·산출내역서 참조)`],
    사업기간: 과업기간표시,
    총용역비: excelLib.formulaCell("'3.총괄'!K22", 총용역비),
    순용역비: excelLib.formulaCell("'3.총괄'!K18", 합계),
    부가가치세: excelLib.formulaCell("'3.총괄'!K20", 부가세),
    발주기관명,
  });

  excelLib.buildOverallSheet(wb.addWorksheet("3.총괄"), {
    용역명,
    rows: [
      { label: "1. 직접인건비", 노무비: excelLib.formulaCell(`SUM('5.투입인원수 산정'!${laborRange})`, 직접인건비), 합계금액: excelLib.formulaCell("F4", 직접인건비) },
      { label: "2. 직접경비", 경비금액: excelLib.formulaCell("'7.경비'!F6", 직접경비), 합계금액: excelLib.formulaCell("J6", 직접경비) },
      { label: "3. 제경비", 합계금액: excelLib.formulaCell("K4*110/100", 제경비), 비고: `직접인건비×${rates.제경비율}%` },
      { label: "4. 기술료", 합계금액: excelLib.formulaCell("(K4+K8)*20/100", 기술료), 비고: `(직접인건비+제경비)×${rates.기술료율}%` },
      { label: "소   계", 합계금액: excelLib.formulaCell("SUM(K4:K10)", 소계), bold: true },
      { label: "5. 손해배상공제료", 합계금액: excelLib.formulaCell(`'${ELECTRICAL_ENGINEERING_INSURANCE_SHEET}'!B5`, 손해공제비기본값), 비고: "엔지니어링공제조합 견적 반영" },
      { label: "6. 절   사", 합계금액: 0, 비고: "미적용(정책 미정)" },
      { label: "합   계", 합계금액: excelLib.formulaCell("SUM(K12:K16)", 합계), bold: true },
      { label: "7. 부가가치세", 합계금액: excelLib.formulaCell("K18*10/100", 부가세), 비고: `합계×${rates.부가세율}%` },
      { label: "총 용 역 비", 합계금액: excelLib.formulaCell("K18+K20", 총용역비), bold: true },
    ],
  });

  const unitPriceItemDefs = criteriaResult.map((row, i) => ({
    품목명: `${row.업무구분} ${row.세부항목 || ""}`.trim(),
    기간: labor.rows[i].기간 || 1,
    등급별: electricalEngineeringCalc.GRADES.filter((g) => row.grades[g] > 0).map((g) => ({
      등급: g,
      인원: excelLib.formulaCell(laborSheetCellRefSplit(electricalEngineeringCalc.GRADES, g, i), row.grades[g]),
    })),
  }));
  excelLib.buildUnitPriceListSheet(wb.addWorksheet("4.일위대가"), {
    items: excelLib.buildUnitPriceItems(unitPriceItemDefs, wageByGrade, ELECTRICAL_ENGINEERING_SECTOR_COL),
  });

  const laborSheet = wb.addWorksheet("5.투입인원수 산정");
  excelLib.buildLaborEstimateSheet(laborSheet, { GRADES: electricalEngineeringCalc.GRADES, rows: eeLaborRows, splitFactors: true });
  excelLib.embedReferenceImages(wb, laborSheet, {
    buffers: readCriteriaImages("electricalEngineering", "투입인원수_산정기준", variant),
    startCol: nextFreeCol(laborSheet), row: 0, width: 420, height: 594,
  });

  const factorSheet = wb.addWorksheet(ELECTRICAL_ENGINEERING_FACTOR_SHEET);
  const factorSheetResult = excelLib.buildFactorSheet(factorSheet, {
    사업조건,
    적용계수,
    과업별적용: {
      columns: [
        { key: "업무구분", type: "name", header: "업 무 구 분" },
        { key: "환산계수", type: "qty", header: "환산계수" },
        { key: "보정계수", type: "qty", header: "보정계수" },
        { key: "비고", type: "note", header: "비 고" },
        ...electricalEngineeringCalc.GRADES.map((g) => ({ key: `기준_${g}`, type: "qty", header: `${g}\n(기준)` })),
        ...electricalEngineeringCalc.GRADES.map((g) => ({ key: `최종_${g}`, type: "qty", header: `${g}\n(최종)` })),
      ],
      rows: factorRows,
    },
  });
  if (factorSheetResult.과업별시작행 !== 과업별시작행) {
    throw new Error(`"5.투입인원수 산정"이 참조한 행(${과업별시작행})과 실제 "${ELECTRICAL_ENGINEERING_FACTOR_SHEET}" 레이아웃이 어긋났다.`);
  }
  excelLib.embedReferenceImages(wb, factorSheet, {
    buffers: readCriteriaImages("electricalEngineering", "환산계수_보정계수", variant),
    startCol: nextFreeCol(factorSheet), row: 0, width: 420, height: 594,
  });

  excelLib.buildListSheet(wb.addWorksheet("7.경비"), {
    title: "단   가   산   출   서",
    columns: [
      { key: "항목", type: "name", header: "항 목" },
      { key: "산출내역", type: "spec", header: "산 출 내 역", width: 32 },
      { key: "수량", type: "qty", header: "수 량" },
      { key: "단위", type: "unit", header: "단 위" },
      { key: "단가", type: "amount", header: "단 가" },
      { key: "금액", type: "amount", header: "금 액" },
    ],
    rows: buildDirectExpenseRows(직접경비, ["제출도서 인쇄비", "시험장비 운반비", "현장측정 경비"]),
    totalColumns: ["금액"],
  });

  const wageTable = await environmentCalc.fetchWageTableRows(admin.firestore());
  const wageSheet = wb.addWorksheet("8.노임단가");
  excelLib.buildListSheet(wageSheet, {
    title: "노   임   단   가",
    columns: [
      { key: "직종명", type: "name", header: "직 종 명", width: 14 },
      ...["기계설비", "전기", "정보통신", "건설", "환경", "원자력", "기타"].map((f) => ({ key: f, type: "amount", header: f, width: 12 })),
    ],
    rows: wageTable,
    totalColumns: [],
  });
  // 표(직종명+7개 분야, H열까지) 바로 옆 I열에 붙인다 — 인쇄 영역도 이 이미지까지 포함하도록
  // L열까지 넓혀뒀다(excelReportLibrary.js의 applyCleanPrintFrame, "8.노임단가" 전용 여유 4칸
  // 참고, 2027-01-02 사용자 보고).
  excelLib.embedReferenceImage(wb, wageSheet, { buffer: readWageNoticeImage(), col: 8, row: 0, width: 480, height: 679 });

  excelLib.buildEngineeringInsuranceSheet(wb.addWorksheet(ELECTRICAL_ENGINEERING_INSURANCE_SHEET), { 견적액: 손해공제비기본값 });

  wb.eachSheet((ws) => excelLib.applyCleanPrintFrame(ws));

  return Buffer.from(await wb.xlsx.writeBuffer());
}

// Ⅳ.예정공정표: 2026-12-28 과업지시서 표준으로 재작성. 중구분은 각 variant의 criteria 업무구분을
// 그대로 쓴다(diagnosis 15개, systemAnalysis 11개 — "성과품 작성" 등 criteria에 없는 행정 항목은
// 공정표 중구분에 넣지 않는다).
const EE_SCHEDULE_CATEGORIES_BY_VARIANT = {
  diagnosis: ["1. 기초조사", "2. 전력케이블", "3. GIS", "4. 변압기", "5. 차단기", "6. 보호계전기", "7. CT", "8. PT", "9. 피뢰기 및 서지흡수기", "10. 피뢰설비", "11. 커패시터", "12. 접지설비", "13. 비상용 예비 발전기", "14. 전원, 부하 등", "15. 회전기(전동기 등)"],
  systemAnalysis: ["1. 고장전류 계산", "2. 단락용량 검토", "3. 보호협조(Relay Coordination)", "4. 보호계전기 정정", "5. 전력조류 계산", "6. 전동기 기동분석", "7. 아크플래쉬 평가", "8. 접지 설계", "9. 고조파 분석", "10. 신뢰도 분석(Reliability Analysis)", "11. 안정도 분석(Stability Analysis)"],
};
const EE_SCHEDULE_WEIGHTS_BY_VARIANT = {
  diagnosis: [8, 10, 8, 10, 8, 7, 5, 5, 5, 5, 5, 6, 6, 6, 6],
  systemAnalysis: [12, 10, 12, 10, 10, 8, 8, 8, 8, 7, 7],
};
// 템플릿(directive_diagnosis.hwpx 등) secPr 기준 usable width = pagePr.width(61200) - margin.left/right(9000×2) = 43200.
const EE_USABLE_WIDTH = 43200;
async function buildElectricalEngineeringDirective(variant, { 용역명, 발주기관명, 과업대상지, 과업기간표시, 과업기간일수, 추가요구사항, 문단수정 }) {
  const templatePath = path.join(__dirname, "serviceBlueprint", "electricalEngineering", "templates", `directive_${variant}.hwpx`);
  const zip = await JSZip.loadAsync(fs.readFileSync(templatePath));
  const sectionNames = Object.keys(zip.files).filter((n) => /^Contents\/section\d+\.xml$/i.test(n));

  const today = new Date().toISOString().slice(0, 10);
  const valueByToken = {
    "용역명": 용역명,
    "날짜": today,
    "발주기관명": 발주기관명,
    "과업대상지": 과업대상지,
    "과업기간": 과업기간표시,
  };

  const scheduleCategories = EE_SCHEDULE_CATEGORIES_BY_VARIANT[variant];
  let scheduleTableXml = "";
  if (scheduleCategories && Number.isFinite(과업기간일수) && 과업기간일수 > 0) {
    ({ xml: scheduleTableXml } = scheduleTableLib.buildScheduleTableXml({
      categories: scheduleCategories,
      totalDays: 과업기간일수,
      weights: EE_SCHEDULE_WEIGHTS_BY_VARIANT[variant],
      usableWidth: EE_USABLE_WIDTH,
      emptyBorderFillIDRef: "4",
      filledBorderFillIDRef: "5",
      tblBorderFillIDRef: "4",
    }));
  }

  for (const name of sectionNames) {
    let xml = await zip.file(name).async("string");
    xml = applyParagraphEdits(xml, 문단수정);
    xml = applyGenericExtraClauses(xml, 추가요구사항);
    xml = insertAfterParagraphText(xml, "Ⅳ. 예정공정표", scheduleTableXml, { last: true });
    xml = xml.replace(/\{\{([^}]+)\}\}/g, (m, token) => {
      const value = valueByToken[token.trim()];
      return value != null ? escapeXml(value) : m;
    });
    zip.file(name, xml);
  }

  return zip.generateAsync({ type: "nodebuffer" });
}

function makeElectricalEngineeringService(variant, suffix) {
  const calcFnName = `calculateElectricalEngineering${suffix}Fee`;
  exports[calcFnName] = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
    const uid = request.auth && request.auth.uid;
    if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

    const input = assertElectricalEngineeringInput(request.data, variant);
    const { criteriaRows, labor, statement } = await runElectricalEngineeringCalculation(variant, input);
    return {
      technicalRows: electricalEngineeringTechnicalRows(labor, criteriaRows),
      직접인건비: labor.직접인건비, statement,
    };
  });

  const genFnName = `generateElectricalEngineering${suffix}Documents`;
  exports[genFnName] = onCall({ memory: "512MiB", timeoutSeconds: 60 }, async (request) => {
    const uid = request.auth && request.auth.uid;
    if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

    const data = request.data || {};
    const 용역명 = String(data.용역명 || "").trim();
    const 발주기관명 = String(data.발주기관명 || "").trim();
    const 과업대상지 = String(data.과업대상지 || "").trim();
    const 과업기간일수 = Number(data.과업기간일수);
    if (!용역명 || !발주기관명 || !과업대상지) {
      throw new HttpsError("invalid-argument", "용역명·발주기관명·과업대상지를 모두 입력해주세요.");
    }
    if (!Number.isFinite(과업기간일수) || 과업기간일수 <= 0) {
      throw new HttpsError("invalid-argument", "과업기간(일수)을 올바르게 입력해주세요.");
    }

    const input = assertElectricalEngineeringInput(data, variant);
    const { criteriaRows, wageByGrade, criteriaResult, labor, statement } = await runElectricalEngineeringCalculation(variant, input);
    await consumeGeneration(uid);

    const 과업기간표시 = environmentCalc.formatPeriod(과업기간일수);
    const 추가요구사항 = sanitizeExtraClauses(data.추가요구사항);
    const 문단수정 = sanitizeParagraphEdits(data.문단수정);
    const [xlsxBuf, hwpxBuf] = await Promise.all([
      buildElectricalEngineeringExcel(variant, { 용역명, 발주기관명, 과업대상지, 과업기간표시, input, criteriaRows, wageByGrade, criteriaResult, labor, statement }),
      buildElectricalEngineeringDirective(variant, { 추가요구사항, 문단수정, 용역명, 발주기관명, 과업대상지, 과업기간표시, 과업기간일수 }),
    ]);

    return {
      fileBaseName: 용역명,
      도급예정액: statement.도급예정액,
      statement,
      xlsxBase64: xlsxBuf.toString("base64"),
      hwpxBase64: hwpxBuf.toString("base64"),
    };
  });

  const previewFnName = `previewElectricalEngineering${suffix}Directive`;
  exports[previewFnName] = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
    const uid = request.auth && request.auth.uid;
    if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

    const data = request.data || {};
    const 용역명 = String(data.용역명 || "").trim();
    const 발주기관명 = String(data.발주기관명 || "").trim();
    const 과업대상지 = String(data.과업대상지 || "").trim();
    const 과업기간일수 = Number(data.과업기간일수);
    if (!용역명 || !발주기관명 || !과업대상지) {
      throw new HttpsError("invalid-argument", "용역명·발주기관명·과업대상지를 모두 입력해주세요.");
    }
    if (!Number.isFinite(과업기간일수) || 과업기간일수 <= 0) {
      throw new HttpsError("invalid-argument", "과업기간(일수)을 올바르게 입력해주세요.");
    }

    const 과업기간표시 = environmentCalc.formatPeriod(과업기간일수);
    const 추가요구사항 = sanitizeExtraClauses(data.추가요구사항);
    const 문단수정 = sanitizeParagraphEdits(data.문단수정);
    const hwpxBuf = await buildElectricalEngineeringDirective(variant, { 추가요구사항, 문단수정, 용역명, 발주기관명, 과업대상지, 과업기간표시, 과업기간일수 });
    return { previewText: await extractReadableText(hwpxBuf) };
  });
}

makeElectricalEngineeringService("diagnosis", "Diagnosis");
makeElectricalEngineeringService("systemAnalysis", "SystemAnalysis");

async function prepareElectricalEngineeringItem(variant, rawInput) {
  const input = assertElectricalEngineeringInput(rawInput, variant);
  const { criteriaRows, wageByGrade, criteriaResult, labor } = await runElectricalEngineeringCalculation(variant, input);
  const rows = criteriaRows.map((row, i) => ({
    업무구분: `${row.업무구분}${row.세부항목 ? ` - ${row.세부항목}` : ""}`,
    단위: row.단위,
    기간: labor.rows[i].기간 || 1,
    기준grades: row.grades,
    grades: criteriaResult[i].grades,
    적용배율: criteriaResult[i].적용배율,
    환산계수: criteriaResult[i].환산계수,
    보정계수: criteriaResult[i].보정계수,
    비고: criteriaResult[i].비고,
  }));
  const unitPriceItemDefs = criteriaResult.map((row, i) => ({
    품목명: `${row.업무구분} ${row.세부항목 || ""}`.trim(),
    기간: labor.rows[i].기간 || 1,
    등급별: electricalEngineeringCalc.GRADES.filter((g) => row.grades[g] > 0).map((g) => ({ 등급: g, 인원: row.grades[g] })),
  }));
  const N_LABELS = variant === "diagnosis" ? ELECTRICAL_ENGINEERING_DIAGNOSIS_N_LABELS : ELECTRICAL_ENGINEERING_SYSTEM_ANALYSIS_N_LABELS;
  const nEntries = Object.entries(input.N)
    .filter(([, v]) => Number(v) > 0)
    .map(([code, v]) => ({ 항목: N_LABELS[code] || `환산계수${code}`, 값: `${v}개` }));
  const 사업조건 = variant === "diagnosis"
    ? [
        { 항목: "설비전압", 값: `${input.설비전압.toLocaleString("ko-KR")}kV` },
        { 항목: "환경조건", 값: input.환경조건 },
        { 항목: "계전기종류", 값: input.계전기종류 },
        { 항목: "계전요소수", 값: `${input.계전요소수}개` },
        ...nEntries,
      ]
    : [
        { 항목: "계전요소수", 값: `${input.계전요소수}개` },
        ...nEntries,
      ];
  const 적용계수 = variant === "diagnosis"
    ? [
        { 항목: "보정계수(환경조건)", 값: electricalEngineeringCalc.resolveEnvironmentFactor(input.환경조건) },
        { 항목: "보정계수(계전기종류)", 값: electricalEngineeringCalc.resolveRelayTypeFactor(input.계전기종류) },
        { 항목: "보정계수(계전요소수)", 값: electricalEngineeringCalc.resolveRelayElementFactorCh2(input.계전요소수) },
        { 항목: "보정계수(설비전압)", 값: electricalEngineeringCalc.resolveVoltageFactor(input.설비전압) },
      ]
    : [
        { 항목: "보정계수(계전요소수)", 값: electricalEngineeringCalc.resolveRelayElementFactorCh3(input.계전요소수) },
      ];
  return {
    key: `electricalEngineering${variant === "diagnosis" ? "Diagnosis" : "SystemAnalysis"}`,
    label: `전기설비 엔지니어링 - ${ELECTRICAL_ENGINEERING_VARIANT_LABEL[variant]}`,
    GRADES: electricalEngineeringCalc.GRADES, SECTOR_COL: ELECTRICAL_ENGINEERING_SECTOR_COL, wageKeyByGrade: {}, wageByGrade,
    rows,
    사업조건,
    적용계수,
    unitPriceItemDefs,
    직접인건비: labor.직접인건비,
    직접경비: (input.rates && input.rates.직접경비) ?? 5000000,
    설명: `전기설비 엔지니어링 ${ELECTRICAL_ENGINEERING_VARIANT_LABEL[variant]} 용역`,
    referenceImages: { basketFolder: "electricalEngineering", variant },
  };
}
async function prepareElectricalEngineeringDiagnosisItem(rawInput) {
  return prepareElectricalEngineeringItem("diagnosis", rawInput);
}
async function prepareElectricalEngineeringSystemAnalysisItem(rawInput) {
  return prepareElectricalEngineeringItem("systemAnalysis", rawInput);
}

// ============================================================================
// 66. 정보통신공사 감리 (infoCommSupervision) — variant "general"(제2장 일반 정보통신공사 감리) /
// "apartment"(제3장 공동주택 정보통신공사 감리). 두 variant가 폴더 하나(infoCommSupervision)를
// 공유하되 카탈로그에는 별도 품목 2개로 노출한다(ruralRestructuring/electricalEngineering과 같은
// 구조). 이 바구니만의 특이점 — "책임감리원등급"/"보조감리원등급"(targetGrade)을 사용자가 직접
// 선택해 넘겨야 하고, computeCriteriaResult()가 5개 인자(variant, criteriaRows, input,
// targetGrade, wageByGrade)를 받는다(calc.js 참고). filterApplicableRows()는
// computeCriteriaResult() 내부에서 이미 호출되므로 여기서 또 호출하지 않는다 — criteriaRows
// (원본, technicalRows 매핑용)와 criteriaResult(필터링+계산 결과)는 길이가 다를 수 있어
// technicalRows는 반드시 criteriaResult 자신을 순회해야 한다(원본 criteriaRows를 인덱스로
// 다시 매칭하지 않는다 — apartment에서 보조감리원 행이 필터링되면 자리가 밀린다).
// ============================================================================
const INFO_COMM_SUPERVISION_SECTOR_COL = 4; // 노임단가표 "정보통신" 열(VLOOKUP 열번호) — infoCommSupervisionCalc.WAGE_FIELD와 일치
const INFO_COMM_SUPERVISION_FACTOR_SHEET = "6.보정계수·환산계수 산출";
const INFO_COMM_SUPERVISION_INSURANCE_SHEET = "9.엔지니어링공제비";
const INFO_COMM_SUPERVISION_VARIANT_LABEL = { general: "일반감리", apartment: "공동주택감리" };

function assertInfoCommSupervisionInput(data, variant) {
  const d = data || {};
  const num = (v) => Math.max(0, Number(v) || 0);
  const GRADES = infoCommSupervisionCalc.GRADES;

  const 책임감리원등급 = GRADES.includes(d.책임감리원등급) ? d.책임감리원등급 : null;
  if (!책임감리원등급) {
    throw new HttpsError("invalid-argument", "책임감리원 등급을 선택해주세요.");
  }
  const 보조감리원등급 = GRADES.includes(d.보조감리원등급) ? d.보조감리원등급 : 책임감리원등급;

  const common = {
    variant,
    책임감리원등급,
    보조감리원등급,
    rates: d.rates ? d.rates : {},
  };

  if (variant === "general") {
    const input = {
      ...common,
      공사기간Mp: num(d.공사기간Mp),
      총공사비억: num(d.총공사비억),
      월평균근무일수: num(d.월평균근무일수),
      공종분류: d.공종분류 || "보통공종",
      공사성격: d.공사성격 || "신설",
      철도운행선차단: !!d.철도운행선차단,
      지역특성: d.지역특성 || "일반지역",
      사업연장Lp: num(d.사업연장Lp),
      참여공사업자수: num(d.참여공사업자수),
    };
    if (input.총공사비억 <= 0) {
      throw new HttpsError("invalid-argument", "총공사비(억원)를 입력해주세요.");
    }
    return input;
  }
  if (variant === "apartment") {
    const input = {
      ...common,
      공사기간Ma: num(d.공사기간Ma),
      주택유형: d.주택유형 || "민간",
      세대수: num(d.세대수),
    };
    if (input.세대수 <= 0) {
      throw new HttpsError("invalid-argument", "세대수를 입력해주세요.");
    }
    return input;
  }
  throw new HttpsError("invalid-argument", `알 수 없는 variant입니다: ${variant}`);
}

async function runInfoCommSupervisionCalculation(variant, input) {
  const db = admin.firestore();
  const [criteriaRows, wageByGrade] = await Promise.all([
    infoCommSupervisionCalc.fetchCriteriaRows(db, variant),
    infoCommSupervisionCalc.fetchWageByGrade(db),
  ]);
  const targetGrade = { 책임감리원등급: input.책임감리원등급, 보조감리원등급: input.보조감리원등급 || input.책임감리원등급 };
  const criteriaResult = infoCommSupervisionCalc.computeCriteriaResult(variant, criteriaRows, input, targetGrade, wageByGrade);
  const labor = infoCommSupervisionCalc.computeLaborCost(criteriaResult, wageByGrade);
  const statement = environmentCalc.computeStatement(labor.직접인건비, input.rates);
  return { criteriaRows, wageByGrade, criteriaResult, labor, statement };
}

// criteriaResult는 이미 filterApplicableRows()를 거친 결과라 원본 criteriaRows와 길이가 다를 수
// 있다(apartment에서 보조감리원 행이 빠질 때) — 따라서 반드시 criteriaResult/labor.rows 자신을
// 순회하고, 원본 criteriaRows를 인덱스로 다시 참조하지 않는다.
function infoCommSupervisionTechnicalRows(criteriaResult, labor) {
  return criteriaResult
    .map((r, i) => ({
      업무구분: r.업무구분, 단계: r.단계, 역할: r.역할, 단위: r.단위, grades: r.grades,
      기간: labor.rows[i].기간 || 1, 계: labor.rows[i].계 || 0, 정의: r.정의,
    }))
    .filter((r) => r.계 > 0);
}

// criteriaResult(calc.js)에 이미 적용배율·비고(실제로 적용된 보정계수 설명)가 들어있으므로
// 여기서 다시 계산하지 않고 그대로 가져다 쓴다. criteriaResult 자신을 순회한다(위 함수와 동일
// 이유 — 필터링된 결과 기준으로 자리번호를 맞춘다).
function infoCommSupervisionFactorRows(criteriaResult) {
  return criteriaResult.map((row) => {
    const entry = {
      업무구분: `${row.단계 ? `${row.단계} - ` : ""}${row.업무구분}${row.역할 ? ` (${row.역할})` : ""}`,
      환산계수: row.환산계수,
      보정계수: row.보정계수,
      비고: row.비고,
    };
    infoCommSupervisionCalc.GRADES.forEach((g) => {
      entry[`기준_${g}`] = row.기준grades ? row.기준grades[g] || "" : "";
      entry[`최종_${g}`] = row.grades[g] || "";
    });
    return entry;
  });
}

async function buildInfoCommSupervisionExcel(variant, {
  용역명, 발주기관명, 과업대상지, 과업기간표시,
  input, wageByGrade, criteriaResult, labor, statement,
}) {
  const ExcelJS = require("exceljs");
  const GRADES = infoCommSupervisionCalc.GRADES;

  const factorRows = infoCommSupervisionFactorRows(criteriaResult);

  const 사업조건 = variant === "general"
    ? [
        { 항목: "공사기간", 값: `${input.공사기간Mp}개월` },
        { 항목: "총공사비", 값: `${input.총공사비억.toLocaleString("ko-KR")}억원` },
        { 항목: "공종분류", 값: input.공종분류 },
        { 항목: "공사성격", 값: input.공사성격 },
        { 항목: "지역특성", 값: input.지역특성 },
        { 항목: "사업연장", 값: `${input.사업연장Lp}km` },
        { 항목: "참여 공사업자수", 값: `${input.참여공사업자수}개사` },
        { 항목: "책임감리원 등급", 값: input.책임감리원등급 },
      ]
    : [
        { 항목: "공사기간", 값: `${input.공사기간Ma}개월` },
        { 항목: "주택유형", 값: input.주택유형 },
        { 항목: "세대수", 값: `${input.세대수.toLocaleString("ko-KR")}세대` },
        { 항목: "책임감리원 등급", 값: input.책임감리원등급 },
        { 항목: "보조감리원 등급", 값: input.보조감리원등급 },
      ];

  const 적용계수 = variant === "general"
    ? [
        { 항목: "보정계수(공사난이도)", 값: infoCommSupervisionCalc.difficultyFactorGeneral(input.총공사비억) },
        { 항목: "보정계수(공종분류)", 값: infoCommSupervisionCalc.workCategoryFactorGeneral(input.공종분류) },
        { 항목: "보정계수(공사성격)", 값: infoCommSupervisionCalc.constructionNatureFactorGeneral(input.공사성격, input.철도운행선차단) },
        { 항목: "보정계수(지역특성)", 값: infoCommSupervisionCalc.regionFactorGeneral(input.지역특성) },
        { 항목: "보정계수(원거리특성)", 값: infoCommSupervisionCalc.distanceFactorGeneral(input.사업연장Lp) },
        { 항목: "보정계수(참여공사업자수)", 값: infoCommSupervisionCalc.contractorCountFactorGeneral(input.참여공사업자수) },
      ]
    : [
        { 항목: "보정계수(공공주택특성)", 값: infoCommSupervisionCalc.publicHousingFactorApartment(input) },
      ];
  const 과업별시작행 = excelLib.factorSheetTaskStartRow(사업조건.length, 적용계수.length);

  // counts는 반드시 "기준grades"(배율 적용 전 원본 기준인원수)를 써야 한다 — row.grades는
  // 이미 환산계수·보정계수·등급환산비까지 다 곱해진 최종값이라, 여기에 적용배율을 또 곱하면
  // 숫자가 제곱으로 틀어진다(2026-12-27, 실사용 전 발견·수정 — 라이브 버그였음).
  const laborItems = criteriaResult.map((row, i) => ({
    업무구분: factorRows[i].업무구분,
    단위: row.단위,
    기간: labor.rows[i].기간 || 1,
    counts: row.기준grades,
    환산계수: excelLib.formulaCell(`'${INFO_COMM_SUPERVISION_FACTOR_SHEET}'!B${과업별시작행 + i}`, factorRows[i].환산계수),
    보정계수: excelLib.formulaCell(`'${INFO_COMM_SUPERVISION_FACTOR_SHEET}'!C${과업별시작행 + i}`, factorRows[i].보정계수),
  }));
  const { rows: icsLaborRows, 직접인건비 } = excelLib.buildLaborRows(laborItems, GRADES, wageByGrade, INFO_COMM_SUPERVISION_SECTOR_COL, 3, {}, { splitFactors: true });
  const icsMoneyCol = excelLib.gradeColLetter(GRADES.length + 4);
  const laborRange = `${icsMoneyCol}3:${icsMoneyCol}${2 + laborItems.length}`;

  const { rates } = statement;
  const byType = Object.fromEntries(statement.rows.map((r) => [r.공종, r.금액]));
  const 직접경비 = rates.직접경비;
  const 제경비 = byType["제경비"];
  const 기술료 = byType["기술료"];
  const 소계 = 직접인건비 + 직접경비 + 제경비 + 기술료;
  const 손해공제비기본값 = byType["손해공제비"];
  const 합계 = 소계 + 손해공제비기본값;
  const 부가세 = byType["부가가치세"];
  const 총용역비 = statement.도급예정액;

  const today = new Date();
  const 연도 = `${today.getFullYear()}년`;
  const 작성연월 = `${today.getFullYear()}년 ${today.getMonth() + 1}월`;

  const wb = new ExcelJS.Workbook();

  excelLib.buildCoverPageSheet(wb.addWorksheet("1.설계표지"), { 연도, 용역명, 발주기관명 });

  excelLib.buildSummarySheet(wb.addWorksheet("2.갑지"), {
    용역명,
    작성연월,
    사업위치: 과업대상지,
    사업개요: [`정보통신공사 감리(${INFO_COMM_SUPERVISION_VARIANT_LABEL[variant]}) 용역(세부내역 7.경비·산출내역서 참조)`],
    사업기간: 과업기간표시,
    총용역비: excelLib.formulaCell("'3.총괄'!K22", 총용역비),
    순용역비: excelLib.formulaCell("'3.총괄'!K18", 합계),
    부가가치세: excelLib.formulaCell("'3.총괄'!K20", 부가세),
    발주기관명,
  });

  excelLib.buildOverallSheet(wb.addWorksheet("3.총괄"), {
    용역명,
    rows: [
      { label: "1. 직접인건비", 노무비: excelLib.formulaCell(`SUM('5.투입인원수 산정'!${laborRange})`, 직접인건비), 합계금액: excelLib.formulaCell("F4", 직접인건비) },
      { label: "2. 직접경비", 경비금액: excelLib.formulaCell("'7.경비'!F6", 직접경비), 합계금액: excelLib.formulaCell("J6", 직접경비) },
      { label: "3. 제경비", 합계금액: excelLib.formulaCell("K4*110/100", 제경비), 비고: `직접인건비×${rates.제경비율}%` },
      { label: "4. 기술료", 합계금액: excelLib.formulaCell("(K4+K8)*20/100", 기술료), 비고: `(직접인건비+제경비)×${rates.기술료율}%` },
      { label: "소   계", 합계금액: excelLib.formulaCell("SUM(K4:K10)", 소계), bold: true },
      { label: "5. 손해배상공제료", 합계금액: excelLib.formulaCell(`'${INFO_COMM_SUPERVISION_INSURANCE_SHEET}'!B5`, 손해공제비기본값), 비고: "엔지니어링공제조합 견적 반영" },
      { label: "6. 절   사", 합계금액: 0, 비고: "미적용(정책 미정)" },
      { label: "합   계", 합계금액: excelLib.formulaCell("SUM(K12:K16)", 합계), bold: true },
      { label: "7. 부가가치세", 합계금액: excelLib.formulaCell("K18*10/100", 부가세), 비고: `합계×${rates.부가세율}%` },
      { label: "총 용 역 비", 합계금액: excelLib.formulaCell("K18+K20", 총용역비), bold: true },
    ],
  });

  const unitPriceItemDefs = criteriaResult.map((row, i) => ({
    품목명: factorRows[i].업무구분,
    기간: labor.rows[i].기간 || 1,
    등급별: GRADES.filter((g) => row.grades[g] > 0).map((g) => ({
      등급: g,
      인원: excelLib.formulaCell(laborSheetCellRefSplit(GRADES, g, i), row.grades[g]),
    })),
  }));
  excelLib.buildUnitPriceListSheet(wb.addWorksheet("4.일위대가"), {
    items: excelLib.buildUnitPriceItems(unitPriceItemDefs, wageByGrade, INFO_COMM_SUPERVISION_SECTOR_COL),
  });

  const laborSheet = wb.addWorksheet("5.투입인원수 산정");
  excelLib.buildLaborEstimateSheet(laborSheet, { GRADES, rows: icsLaborRows, splitFactors: true });
  excelLib.embedReferenceImages(wb, laborSheet, {
    buffers: readCriteriaImages("infoCommSupervision", "투입인원수_산정기준", variant),
    startCol: nextFreeCol(laborSheet), row: 0, width: 420, height: 594,
  });

  const factorSheet = wb.addWorksheet(INFO_COMM_SUPERVISION_FACTOR_SHEET);
  const factorSheetResult = excelLib.buildFactorSheet(factorSheet, {
    사업조건,
    적용계수,
    과업별적용: {
      columns: [
        { key: "업무구분", type: "name", header: "업 무 구 분" },
        { key: "환산계수", type: "qty", header: "환산계수" },
        { key: "보정계수", type: "qty", header: "보정계수" },
        { key: "비고", type: "note", header: "비 고" },
        ...GRADES.map((g) => ({ key: `기준_${g}`, type: "qty", header: `${g}\n(기준)` })),
        ...GRADES.map((g) => ({ key: `최종_${g}`, type: "qty", header: `${g}\n(최종)` })),
      ],
      rows: factorRows,
    },
  });
  if (factorSheetResult.과업별시작행 !== 과업별시작행) {
    throw new Error(`"5.투입인원수 산정"이 참조한 행(${과업별시작행})과 실제 "${INFO_COMM_SUPERVISION_FACTOR_SHEET}" 레이아웃이 어긋났다.`);
  }
  excelLib.embedReferenceImages(wb, factorSheet, {
    buffers: readCriteriaImages("infoCommSupervision", "환산계수_보정계수", variant),
    startCol: nextFreeCol(factorSheet), row: 0, width: 420, height: 594,
  });

  excelLib.buildListSheet(wb.addWorksheet("7.경비"), {
    title: "단   가   산   출   서",
    columns: [
      { key: "항목", type: "name", header: "항 목" },
      { key: "산출내역", type: "spec", header: "산 출 내 역", width: 32 },
      { key: "수량", type: "qty", header: "수 량" },
      { key: "단위", type: "unit", header: "단 위" },
      { key: "단가", type: "amount", header: "단 가" },
      { key: "금액", type: "amount", header: "금 액" },
    ],
    rows: buildDirectExpenseRows(직접경비, ["제출도서 인쇄비", "현장상주 경비", "시험장비 임차비"]),
    totalColumns: ["금액"],
  });

  const wageTable = await environmentCalc.fetchWageTableRows(admin.firestore());
  const wageSheet = wb.addWorksheet("8.노임단가");
  excelLib.buildListSheet(wageSheet, {
    title: "노   임   단   가",
    columns: [
      { key: "직종명", type: "name", header: "직 종 명", width: 14 },
      ...["기계설비", "전기", "정보통신", "건설", "환경", "원자력", "기타"].map((f) => ({ key: f, type: "amount", header: f, width: 12 })),
    ],
    rows: wageTable,
    totalColumns: [],
  });
  // 표(직종명+7개 분야, H열까지) 바로 옆 I열에 붙인다 — 인쇄 영역도 이 이미지까지 포함하도록
  // L열까지 넓혀뒀다(excelReportLibrary.js의 applyCleanPrintFrame, "8.노임단가" 전용 여유 4칸
  // 참고, 2027-01-02 사용자 보고).
  excelLib.embedReferenceImage(wb, wageSheet, { buffer: readWageNoticeImage(), col: 8, row: 0, width: 480, height: 679 });

  excelLib.buildEngineeringInsuranceSheet(wb.addWorksheet(INFO_COMM_SUPERVISION_INSURANCE_SHEET), { 견적액: 손해공제비기본값 });

  wb.eachSheet((ws) => excelLib.applyCleanPrintFrame(ws));

  return Buffer.from(await wb.xlsx.writeBuffer());
}

const INFO_COMM_SUPERVISION_SCHEDULE_CATEGORIES = [
  "1. 감리준비 및 착공관리", "2. 시공단계 감리", "3. 설계변경 및 계약금액의 조정", "4. 검사", "5. 시설물의 인계ㆍ인수 계획 검토 및 관련 업무지원",
];
const INFO_COMM_SUPERVISION_SCHEDULE_WEIGHTS = [10, 45, 10, 15, 10];

async function buildInfoCommSupervisionDirective(variant, { 용역명, 발주기관명, 과업대상지, 과업기간표시, 과업기간일수, 추가요구사항, 문단수정 }) {
  const templatePath = path.join(__dirname, "serviceBlueprint", "infoCommSupervision", "templates", `directive_${variant}.hwpx`);
  const zip = await JSZip.loadAsync(fs.readFileSync(templatePath));
  const sectionNames = Object.keys(zip.files).filter((n) => /^Contents\/section\d+\.xml$/i.test(n));

  const today = new Date().toISOString().slice(0, 10);
  const valueByToken = {
    "용역명": 용역명,
    "날짜": today,
    "발주기관명": 발주기관명,
    "과업대상지": 과업대상지,
    "과업기간": 과업기간표시,
  };

  let scheduleTableXml = "";
  if (Number.isFinite(과업기간일수) && 과업기간일수 > 0) {
    ({ xml: scheduleTableXml } = scheduleTableLib.buildScheduleTableXml({
      categories: INFO_COMM_SUPERVISION_SCHEDULE_CATEGORIES,
      totalDays: 과업기간일수,
      weights: INFO_COMM_SUPERVISION_SCHEDULE_WEIGHTS,
      usableWidth: LEAKFAMILY_USABLE_WIDTH,
      emptyBorderFillIDRef: "4",
      filledBorderFillIDRef: "5",
      tblBorderFillIDRef: "4",
    }));
  }

  for (const name of sectionNames) {
    let xml = await zip.file(name).async("string");
    xml = applyParagraphEdits(xml, 문단수정);
    xml = applyGenericExtraClauses(xml, 추가요구사항);
    xml = insertAfterParagraphText(xml, "Ⅳ. 예정공정표", scheduleTableXml, { last: true });
    xml = xml.replace(/\{\{([^}]+)\}\}/g, (m, token) => {
      const value = valueByToken[token.trim()];
      return value != null ? escapeXml(value) : m;
    });
    zip.file(name, xml);
  }

  return zip.generateAsync({ type: "nodebuffer" });
}

function makeInfoCommSupervisionService(variant, suffix) {
  const calcFnName = `calculateInfoCommSupervision${suffix}Fee`;
  exports[calcFnName] = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
    const uid = request.auth && request.auth.uid;
    if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

    const input = assertInfoCommSupervisionInput(request.data, variant);
    const { criteriaResult, labor, statement } = await runInfoCommSupervisionCalculation(variant, input);
    return {
      technicalRows: infoCommSupervisionTechnicalRows(criteriaResult, labor),
      직접인건비: labor.직접인건비, statement,
    };
  });

  const genFnName = `generateInfoCommSupervision${suffix}Documents`;
  exports[genFnName] = onCall({ memory: "512MiB", timeoutSeconds: 60 }, async (request) => {
    const uid = request.auth && request.auth.uid;
    if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

    const data = request.data || {};
    const 용역명 = String(data.용역명 || "").trim();
    const 발주기관명 = String(data.발주기관명 || "").trim();
    const 과업대상지 = String(data.과업대상지 || "").trim();
    const 과업기간일수 = Number(data.과업기간일수);
    if (!용역명 || !발주기관명 || !과업대상지) {
      throw new HttpsError("invalid-argument", "용역명·발주기관명·과업대상지를 모두 입력해주세요.");
    }
    if (!Number.isFinite(과업기간일수) || 과업기간일수 <= 0) {
      throw new HttpsError("invalid-argument", "과업기간(일수)을 올바르게 입력해주세요.");
    }

    const input = assertInfoCommSupervisionInput(data, variant);
    const { wageByGrade, criteriaResult, labor, statement } = await runInfoCommSupervisionCalculation(variant, input);
    await consumeGeneration(uid);

    const 과업기간표시 = environmentCalc.formatPeriod(과업기간일수);
    const 추가요구사항 = sanitizeExtraClauses(data.추가요구사항);
    const 문단수정 = sanitizeParagraphEdits(data.문단수정);
    const [xlsxBuf, hwpxBuf] = await Promise.all([
      buildInfoCommSupervisionExcel(variant, { 용역명, 발주기관명, 과업대상지, 과업기간표시, input, wageByGrade, criteriaResult, labor, statement }),
      buildInfoCommSupervisionDirective(variant, { 추가요구사항, 문단수정, 용역명, 발주기관명, 과업대상지, 과업기간표시, 과업기간일수 }),
    ]);

    return {
      fileBaseName: 용역명,
      도급예정액: statement.도급예정액,
      statement,
      xlsxBase64: xlsxBuf.toString("base64"),
      hwpxBase64: hwpxBuf.toString("base64"),
    };
  });

  const previewFnName = `previewInfoCommSupervision${suffix}Directive`;
  exports[previewFnName] = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
    const uid = request.auth && request.auth.uid;
    if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

    const data = request.data || {};
    const 용역명 = String(data.용역명 || "").trim();
    const 발주기관명 = String(data.발주기관명 || "").trim();
    const 과업대상지 = String(data.과업대상지 || "").trim();
    const 과업기간일수 = Number(data.과업기간일수);
    if (!용역명 || !발주기관명 || !과업대상지) {
      throw new HttpsError("invalid-argument", "용역명·발주기관명·과업대상지를 모두 입력해주세요.");
    }
    if (!Number.isFinite(과업기간일수) || 과업기간일수 <= 0) {
      throw new HttpsError("invalid-argument", "과업기간(일수)을 올바르게 입력해주세요.");
    }

    const 과업기간표시 = environmentCalc.formatPeriod(과업기간일수);
    const 추가요구사항 = sanitizeExtraClauses(data.추가요구사항);
    const 문단수정 = sanitizeParagraphEdits(data.문단수정);
    const hwpxBuf = await buildInfoCommSupervisionDirective(variant, { 추가요구사항, 문단수정, 용역명, 발주기관명, 과업대상지, 과업기간표시, 과업기간일수 });
    return { previewText: await extractReadableText(hwpxBuf) };
  });
}

makeInfoCommSupervisionService("general", "General");
makeInfoCommSupervisionService("apartment", "Apartment");

async function prepareInfoCommSupervisionItem(variant, rawInput) {
  const input = assertInfoCommSupervisionInput(rawInput, variant);
  const { wageByGrade, criteriaResult, labor } = await runInfoCommSupervisionCalculation(variant, input);
  const GRADES = infoCommSupervisionCalc.GRADES;
  const factorRows = infoCommSupervisionFactorRows(criteriaResult);
  // 기준grades는 반드시 배율 적용 전 원본(row.기준grades)을 써야 한다 — row.grades는 이미
  // 환산계수·보정계수·등급환산비까지 다 곱해진 최종값이다(2026-12-27, "복합사무" 묶음 기능에서
  // 발견한 이중곱 버그를 여기서도 같이 바로잡음). 적용배율도 환산계수×보정계수(=등급환산비까지
  // 포함된 값, infoCommSupervisionCalc 참고)로 맞춰서 "기준grades×적용배율=grades"가 성립하게 한다.
  const rows = criteriaResult.map((row, i) => ({
    업무구분: factorRows[i].업무구분,
    단위: row.단위,
    기간: labor.rows[i].기간 || 1,
    기준grades: row.기준grades,
    grades: row.grades,
    적용배율: row.환산계수 * row.보정계수,
    환산계수: row.환산계수,
    보정계수: row.보정계수,
    비고: row.비고,
  }));
  const unitPriceItemDefs = criteriaResult.map((row, i) => ({
    품목명: factorRows[i].업무구분,
    기간: labor.rows[i].기간 || 1,
    등급별: GRADES.filter((g) => row.grades[g] > 0).map((g) => ({ 등급: g, 인원: row.grades[g] })),
  }));
  const 사업조건 = variant === "general"
    ? [
        { 항목: "공사기간", 값: `${input.공사기간Mp}개월` },
        { 항목: "총공사비", 값: `${input.총공사비억.toLocaleString("ko-KR")}억원` },
        { 항목: "책임감리원 등급", 값: input.책임감리원등급 },
      ]
    : [
        { 항목: "공사기간", 값: `${input.공사기간Ma}개월` },
        { 항목: "세대수", 값: `${input.세대수.toLocaleString("ko-KR")}세대` },
        { 항목: "책임감리원 등급", 값: input.책임감리원등급 },
        { 항목: "보조감리원 등급", 값: input.보조감리원등급 },
      ];
  return {
    key: `infoCommSupervision${variant === "general" ? "General" : "Apartment"}`,
    label: `정보통신공사 감리 - ${INFO_COMM_SUPERVISION_VARIANT_LABEL[variant]}`,
    GRADES, SECTOR_COL: INFO_COMM_SUPERVISION_SECTOR_COL, wageKeyByGrade: {}, wageByGrade,
    rows,
    사업조건,
    적용계수: [],
    unitPriceItemDefs,
    직접인건비: labor.직접인건비,
    직접경비: (input.rates && input.rates.직접경비) ?? 5000000,
    설명: `정보통신공사 감리 ${INFO_COMM_SUPERVISION_VARIANT_LABEL[variant]} 용역`,
    referenceImages: { basketFolder: "infoCommSupervision", variant },
  };
}
async function prepareInfoCommSupervisionGeneralItem(rawInput) {
  return prepareInfoCommSupervisionItem("general", rawInput);
}
async function prepareInfoCommSupervisionApartmentItem(rawInput) {
  return prepareInfoCommSupervisionItem("apartment", rawInput);
}

// ============================================================================
// 68. 철도시설 정밀진단 및 성능평가(신호제어분야) (railwayDiagnosisSignal) —
// variant "diagnosis"(제2장 정밀진단) / "performance"(제3장 성능평가). 두 variant가
// 폴더 하나(railwayDiagnosisSignal)를 공유하되 카탈로그에는 별도 품목 2개로 노출한다
// (infoCommSupervision과 같은 구조). 이 품셈은 보정계수가 없고 행별 환산계수(const/
// linear/power)만 있어 조정항목(ratiosByItem)·보정계수 축 로직이 필요 없다 — input은
// quantitiesByRow({ [row.id]: number }) 하나로 단순하다. computeLaborCost()는
// variant가 첫 인자다(calc.js GRADES(variant) 내부 호출용, 다른 바구니와 다름).
// ============================================================================
const RAILWAY_DIAGNOSIS_SIGNAL_SECTOR_COL = 4; // 노임단가표 "정보통신" 열(VLOOKUP 열번호) — railwayDiagnosisSignalCalc.WAGE_FIELD와 일치
const RAILWAY_DIAGNOSIS_SIGNAL_FACTOR_SHEET = "6.보정계수·환산계수 산출";
const RAILWAY_DIAGNOSIS_SIGNAL_INSURANCE_SHEET = "9.엔지니어링공제비";
const RAILWAY_DIAGNOSIS_SIGNAL_VARIANT_LABEL = { diagnosis: "정밀진단", performance: "성능평가" };

function assertRailwayDiagnosisSignalInput(data, variant) {
  const d = data || {};
  const num = (v) => Math.max(0, Number(v) || 0);
  const quantitiesByRow = Object.fromEntries(
    Object.entries(d.quantitiesByRow || {}).map(([k, v]) => [k, num(v)])
  );
  return { variant, quantitiesByRow, rates: d.rates || {} };
}

async function runRailwayDiagnosisSignalCalculation(variant, input) {
  const db = admin.firestore();
  const [criteriaRows, wageByGrade] = await Promise.all([
    railwayDiagnosisSignalCalc.fetchCriteriaRows(db, variant),
    railwayDiagnosisSignalCalc.fetchWageByGrade(db),
  ]);
  const criteriaResult = railwayDiagnosisSignalCalc.computeCriteriaResult(variant, criteriaRows, input.quantitiesByRow);
  const labor = railwayDiagnosisSignalCalc.computeLaborCost(variant, criteriaResult, wageByGrade);
  const statement = environmentCalc.computeStatement(labor.직접인건비, input.rates);
  return { criteriaRows, wageByGrade, criteriaResult, labor, statement };
}

// calc.js의 computeCriteriaResult() 리턴 객체 자체엔 "정의"가 없으므로(원본 criteriaRows에만
// 있음) 여기서 인덱스로 끼워넣는다 — criteriaResult와 criteriaRows는 길이가 항상 같다(이
// 바구니는 filterApplicableRows 같은 필터링이 없다).
function railwayDiagnosisSignalTechnicalRows(criteriaRows, criteriaResult, labor) {
  return criteriaResult
    .map((r, i) => ({
      업무구분: r.업무구분, 단위: r.단위, grades: r.grades,
      기간: labor.rows[i].기간 || 1, 계: labor.rows[i].계 || 0,
      정의: criteriaRows[i] && criteriaRows[i].정의,
    }))
    .filter((r) => r.계 > 0);
}

// criteriaResult(calc.js)에 이미 환산계수값·비고(실제 적용된 환산계수 설명)가 들어있으므로
// 여기서 다시 계산하지 않고 그대로 가져다 쓴다.
function railwayDiagnosisSignalFactorRows(variant, criteriaRows, criteriaResult) {
  const GRADES = railwayDiagnosisSignalCalc.GRADES(variant);
  return criteriaResult.map((row, i) => {
    // 이 바구니는 보정계수 개념이 없다(환산계수만 적용) — 보정계수는 1(적용 없음)로 고정.
    const entry = { 업무구분: row.업무구분, 환산계수: row.환산계수값, 보정계수: 1, 비고: row.비고 };
    GRADES.forEach((g) => {
      entry[`기준_${g}`] = (criteriaRows[i] && criteriaRows[i].grades[g]) || "";
      entry[`최종_${g}`] = row.grades[g] || "";
    });
    return entry;
  });
}

async function buildRailwayDiagnosisSignalExcel(variant, {
  용역명, 발주기관명, 과업대상지, 과업기간표시,
  input, criteriaRows, wageByGrade, criteriaResult, labor, statement,
}) {
  const ExcelJS = require("exceljs");
  const GRADES = railwayDiagnosisSignalCalc.GRADES(variant);

  const factorRows = railwayDiagnosisSignalFactorRows(variant, criteriaRows, criteriaResult);

  // 사업조건 = 질문받은 수량(환산계수가 const가 아닌 행)들을 그대로 나열.
  const 사업조건 = criteriaRows
    .filter((row) => row.환산계수 && row.환산계수.type !== "const")
    .map((row) => ({
      항목: `${row.업무구분}${row.변수설명 ? ` (${row.변수설명})` : ""}`,
      값: (input.quantitiesByRow && input.quantitiesByRow[row.id]) || 0,
    }));
  const 적용계수 = [];
  const 과업별시작행 = excelLib.factorSheetTaskStartRow(사업조건.length, 적용계수.length);

  // counts는 criteriaRows(배율 적용 전 원본)를 써야 한다 — criteriaResult.grades는 이미 환산계수가
  // 곱해진 최종값이라, 여기에 적용배율을 또 곱하면 숫자가 제곱으로 틀어진다(2026-12-27 발견·수정 —
  // 실사용 전 발견된 라이브 버그).
  const laborItems = criteriaResult.map((row, i) => ({
    업무구분: row.업무구분,
    단위: row.단위,
    기간: labor.rows[i].기간 || 1,
    counts: criteriaRows[i] ? criteriaRows[i].grades : row.grades,
    환산계수: excelLib.formulaCell(`'${RAILWAY_DIAGNOSIS_SIGNAL_FACTOR_SHEET}'!B${과업별시작행 + i}`, factorRows[i].환산계수),
    보정계수: excelLib.formulaCell(`'${RAILWAY_DIAGNOSIS_SIGNAL_FACTOR_SHEET}'!C${과업별시작행 + i}`, factorRows[i].보정계수),
  }));
  const { rows: rdsLaborRows, 직접인건비 } = excelLib.buildLaborRows(laborItems, GRADES, wageByGrade, RAILWAY_DIAGNOSIS_SIGNAL_SECTOR_COL, 3, {}, { splitFactors: true });
  const rdsMoneyCol = excelLib.gradeColLetter(GRADES.length + 4);
  const laborRange = `${rdsMoneyCol}3:${rdsMoneyCol}${2 + laborItems.length}`;

  const { rates } = statement;
  const byType = Object.fromEntries(statement.rows.map((r) => [r.공종, r.금액]));
  const 직접경비 = rates.직접경비;
  const 제경비 = byType["제경비"];
  const 기술료 = byType["기술료"];
  const 소계 = 직접인건비 + 직접경비 + 제경비 + 기술료;
  const 손해공제비기본값 = byType["손해공제비"];
  const 합계 = 소계 + 손해공제비기본값;
  const 부가세 = byType["부가가치세"];
  const 총용역비 = statement.도급예정액;

  const today = new Date();
  const 연도 = `${today.getFullYear()}년`;
  const 작성연월 = `${today.getFullYear()}년 ${today.getMonth() + 1}월`;

  const wb = new ExcelJS.Workbook();

  excelLib.buildCoverPageSheet(wb.addWorksheet("1.설계표지"), { 연도, 용역명, 발주기관명 });

  excelLib.buildSummarySheet(wb.addWorksheet("2.갑지"), {
    용역명,
    작성연월,
    사업위치: 과업대상지,
    사업개요: [`철도시설 ${RAILWAY_DIAGNOSIS_SIGNAL_VARIANT_LABEL[variant]}(신호제어분야) 용역(세부내역 7.경비·산출내역서 참조)`],
    사업기간: 과업기간표시,
    총용역비: excelLib.formulaCell("'3.총괄'!K22", 총용역비),
    순용역비: excelLib.formulaCell("'3.총괄'!K18", 합계),
    부가가치세: excelLib.formulaCell("'3.총괄'!K20", 부가세),
    발주기관명,
  });

  excelLib.buildOverallSheet(wb.addWorksheet("3.총괄"), {
    용역명,
    rows: [
      { label: "1. 직접인건비", 노무비: excelLib.formulaCell(`SUM('5.투입인원수 산정'!${laborRange})`, 직접인건비), 합계금액: excelLib.formulaCell("F4", 직접인건비) },
      { label: "2. 직접경비", 경비금액: excelLib.formulaCell("'7.경비'!F6", 직접경비), 합계금액: excelLib.formulaCell("J6", 직접경비) },
      { label: "3. 제경비", 합계금액: excelLib.formulaCell("K4*110/100", 제경비), 비고: `직접인건비×${rates.제경비율}%` },
      { label: "4. 기술료", 합계금액: excelLib.formulaCell("(K4+K8)*20/100", 기술료), 비고: `(직접인건비+제경비)×${rates.기술료율}%` },
      { label: "소   계", 합계금액: excelLib.formulaCell("SUM(K4:K10)", 소계), bold: true },
      { label: "5. 손해배상공제료", 합계금액: excelLib.formulaCell(`'${RAILWAY_DIAGNOSIS_SIGNAL_INSURANCE_SHEET}'!B5`, 손해공제비기본값), 비고: "엔지니어링공제조합 견적 반영" },
      { label: "6. 절   사", 합계금액: 0, 비고: "미적용(정책 미정)" },
      { label: "합   계", 합계금액: excelLib.formulaCell("SUM(K12:K16)", 합계), bold: true },
      { label: "7. 부가가치세", 합계금액: excelLib.formulaCell("K18*10/100", 부가세), 비고: `합계×${rates.부가세율}%` },
      { label: "총 용 역 비", 합계금액: excelLib.formulaCell("K18+K20", 총용역비), bold: true },
    ],
  });

  const unitPriceItemDefs = criteriaResult.map((row, i) => ({
    품목명: row.업무구분,
    기간: labor.rows[i].기간 || 1,
    등급별: GRADES.filter((g) => row.grades[g] > 0).map((g) => ({
      등급: g,
      인원: excelLib.formulaCell(laborSheetCellRefSplit(GRADES, g, i), row.grades[g]),
    })),
  }));
  excelLib.buildUnitPriceListSheet(wb.addWorksheet("4.일위대가"), {
    items: excelLib.buildUnitPriceItems(unitPriceItemDefs, wageByGrade, RAILWAY_DIAGNOSIS_SIGNAL_SECTOR_COL),
  });

  const laborSheet = wb.addWorksheet("5.투입인원수 산정");
  excelLib.buildLaborEstimateSheet(laborSheet, { GRADES, rows: rdsLaborRows, splitFactors: true });
  excelLib.embedReferenceImages(wb, laborSheet, {
    buffers: readCriteriaImages("railwayDiagnosisSignal", "투입인원수_산정기준", variant),
    startCol: nextFreeCol(laborSheet), row: 0, width: 420, height: 594,
  });

  const factorSheet = wb.addWorksheet(RAILWAY_DIAGNOSIS_SIGNAL_FACTOR_SHEET);
  const factorSheetResult = excelLib.buildFactorSheet(factorSheet, {
    사업조건,
    적용계수,
    과업별적용: {
      columns: [
        { key: "업무구분", type: "name", header: "업 무 구 분" },
        { key: "환산계수", type: "qty", header: "환산계수" },
        { key: "보정계수", type: "qty", header: "보정계수" },
        { key: "비고", type: "note", header: "비 고" },
        ...GRADES.map((g) => ({ key: `기준_${g}`, type: "qty", header: `${g}\n(기준)` })),
        ...GRADES.map((g) => ({ key: `최종_${g}`, type: "qty", header: `${g}\n(최종)` })),
      ],
      rows: factorRows,
    },
  });
  if (factorSheetResult.과업별시작행 !== 과업별시작행) {
    throw new Error(`"5.투입인원수 산정"이 참조한 행(${과업별시작행})과 실제 "${RAILWAY_DIAGNOSIS_SIGNAL_FACTOR_SHEET}" 레이아웃이 어긋났다.`);
  }
  excelLib.embedReferenceImages(wb, factorSheet, {
    buffers: readCriteriaImages("railwayDiagnosisSignal", "환산계수_보정계수", variant),
    startCol: nextFreeCol(factorSheet), row: 0, width: 420, height: 594,
  });

  excelLib.buildListSheet(wb.addWorksheet("7.경비"), {
    title: "단   가   산   출   서",
    columns: [
      { key: "항목", type: "name", header: "항 목" },
      { key: "산출내역", type: "spec", header: "산 출 내 역", width: 32 },
      { key: "수량", type: "qty", header: "수 량" },
      { key: "단위", type: "unit", header: "단 위" },
      { key: "단가", type: "amount", header: "단 가" },
      { key: "금액", type: "amount", header: "금 액" },
    ],
    rows: buildDirectExpenseRows(직접경비, ["제출도서 인쇄비", "현장측정 장비 운반비", "시험장비 임차비"]),
    totalColumns: ["금액"],
  });

  const wageTable = await environmentCalc.fetchWageTableRows(admin.firestore());
  const wageSheet = wb.addWorksheet("8.노임단가");
  excelLib.buildListSheet(wageSheet, {
    title: "노   임   단   가",
    columns: [
      { key: "직종명", type: "name", header: "직 종 명", width: 14 },
      ...["기계설비", "전기", "정보통신", "건설", "환경", "원자력", "기타"].map((f) => ({ key: f, type: "amount", header: f, width: 12 })),
    ],
    rows: wageTable,
    totalColumns: [],
  });
  // 표(직종명+7개 분야, H열까지) 바로 옆 I열에 붙인다 — 인쇄 영역도 이 이미지까지 포함하도록
  // L열까지 넓혀뒀다(excelReportLibrary.js의 applyCleanPrintFrame, "8.노임단가" 전용 여유 4칸
  // 참고, 2027-01-02 사용자 보고).
  excelLib.embedReferenceImage(wb, wageSheet, { buffer: readWageNoticeImage(), col: 8, row: 0, width: 480, height: 679 });

  excelLib.buildEngineeringInsuranceSheet(wb.addWorksheet(RAILWAY_DIAGNOSIS_SIGNAL_INSURANCE_SHEET), { 견적액: 손해공제비기본값 });

  wb.eachSheet((ws) => excelLib.applyCleanPrintFrame(ws));

  return Buffer.from(await wb.xlsx.writeBuffer());
}

// railwayDiagnosisSignal/Power/Comm 3개 바구니가 공유하는 Ⅲ중구분 체계(진단/성능 variant 공통) — 분야(신호제어/
// 전철전력/통신)마다 세부 측정항목 문구는 다르지만 중구분 제목 자체는 동일해서 하나로 공유한다.
const RAILWAY_DIAGNOSIS_SCHEDULE_CATEGORIES_BY_VARIANT = {
  diagnosis: ["1. 진단계획 수립", "2. 자료수집 및 분석", "3. 현장조사 및 측정", "4. 진단평가", "5. 종합평가", "6. 보수ㆍ보강 대책", "7. 성과품 작성"],
  performance: ["1. 자료수집 및 분석", "2. 성능목표 설정", "3. 성능평가 시행", "4. 유지관리 전략제안 및 종합결론", "5. 성과품 작성"],
};
const RAILWAY_DIAGNOSIS_SCHEDULE_WEIGHTS_BY_VARIANT = {
  diagnosis: [10, 15, 35, 15, 10, 10, 5],
  performance: [15, 15, 40, 20, 10],
};
// 2026-12-28: header.xml을 pipecleaning 셸로 전면 교체(paraPr/charPr/borderFill/numbering/fontface
// 정의 전부 pipecleaning과 바이트 단위 동일)하면서 section0.xml도 pipecleaning의 표지4줄/목차1페이지
// 구조로 재조립함 — usableWidth/앵커 문자열은 LEAKFAMILY_* 공용 상수와 값은 같지만(페이지설정이
// pipecleaning과 완전히 동일해짐), railwayDiagnosisSignal/Power/Comm 3개 바구니 전용으로 분리해서
// 다른 leakfamily 바구니(leakDetection 등)에 영향이 가지 않게 한다.
const RAILWAY_DIAGNOSIS_USABLE_WIDTH = 43200;
async function buildRailwayDiagnosisSignalDirective(variant, { 용역명, 발주기관명, 과업대상지, 과업기간표시, 과업기간일수, 추가요구사항, 문단수정 }) {
  const templatePath = path.join(__dirname, "serviceBlueprint", "railwayDiagnosisSignal", "templates", `directive_${variant}.hwpx`);
  const zip = await JSZip.loadAsync(fs.readFileSync(templatePath));
  const sectionNames = Object.keys(zip.files).filter((n) => /^Contents\/section\d+\.xml$/i.test(n));

  const today = new Date().toISOString().slice(0, 10);
  const valueByToken = {
    "용역명": 용역명,
    "날짜": today,
    "발주기관명": 발주기관명,
    "과업대상지": 과업대상지,
    "과업기간": 과업기간표시,
  };

  const scheduleCategories = RAILWAY_DIAGNOSIS_SCHEDULE_CATEGORIES_BY_VARIANT[variant];
  let scheduleTableXml = "";
  if (scheduleCategories && Number.isFinite(과업기간일수) && 과업기간일수 > 0) {
    ({ xml: scheduleTableXml } = scheduleTableLib.buildScheduleTableXml({
      categories: scheduleCategories,
      totalDays: 과업기간일수,
      weights: RAILWAY_DIAGNOSIS_SCHEDULE_WEIGHTS_BY_VARIANT[variant],
      usableWidth: RAILWAY_DIAGNOSIS_USABLE_WIDTH,
      emptyBorderFillIDRef: "4",
      filledBorderFillIDRef: "5",
      tblBorderFillIDRef: "4",
    }));
  }

  for (const name of sectionNames) {
    let xml = await zip.file(name).async("string");
    xml = applyParagraphEdits(xml, 문단수정);
    xml = applyGenericExtraClauses(xml, 추가요구사항);
    xml = insertAfterParagraphText(xml, "Ⅳ. 예정공정표", scheduleTableXml, { last: true });
    xml = xml.replace(/\{\{([^}]+)\}\}/g, (m, token) => {
      const value = valueByToken[token.trim()];
      return value != null ? escapeXml(value) : m;
    });
    zip.file(name, xml);
  }

  return zip.generateAsync({ type: "nodebuffer" });
}

function makeRailwayDiagnosisSignalService(variant, suffix) {
  const calcFnName = `calculateRailwayDiagnosisSignal${suffix}Fee`;
  exports[calcFnName] = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
    const uid = request.auth && request.auth.uid;
    if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

    const input = assertRailwayDiagnosisSignalInput(request.data, variant);
    const { criteriaRows, criteriaResult, labor, statement } = await runRailwayDiagnosisSignalCalculation(variant, input);
    return {
      technicalRows: railwayDiagnosisSignalTechnicalRows(criteriaRows, criteriaResult, labor),
      직접인건비: labor.직접인건비, statement,
    };
  });

  const genFnName = `generateRailwayDiagnosisSignal${suffix}Documents`;
  exports[genFnName] = onCall({ memory: "512MiB", timeoutSeconds: 60 }, async (request) => {
    const uid = request.auth && request.auth.uid;
    if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

    const data = request.data || {};
    const 용역명 = String(data.용역명 || "").trim();
    const 발주기관명 = String(data.발주기관명 || "").trim();
    const 과업대상지 = String(data.과업대상지 || "").trim();
    const 과업기간일수 = Number(data.과업기간일수);
    if (!용역명 || !발주기관명 || !과업대상지) {
      throw new HttpsError("invalid-argument", "용역명·발주기관명·과업대상지를 모두 입력해주세요.");
    }
    if (!Number.isFinite(과업기간일수) || 과업기간일수 <= 0) {
      throw new HttpsError("invalid-argument", "과업기간(일수)을 올바르게 입력해주세요.");
    }

    const input = assertRailwayDiagnosisSignalInput(data, variant);
    const { criteriaRows, wageByGrade, criteriaResult, labor, statement } = await runRailwayDiagnosisSignalCalculation(variant, input);
    await consumeGeneration(uid);

    const 과업기간표시 = environmentCalc.formatPeriod(과업기간일수);
    const 추가요구사항 = sanitizeExtraClauses(data.추가요구사항);
    const 문단수정 = sanitizeParagraphEdits(data.문단수정);
    const [xlsxBuf, hwpxBuf] = await Promise.all([
      buildRailwayDiagnosisSignalExcel(variant, { 용역명, 발주기관명, 과업대상지, 과업기간표시, input, criteriaRows, wageByGrade, criteriaResult, labor, statement }),
      buildRailwayDiagnosisSignalDirective(variant, { 추가요구사항, 문단수정, 용역명, 발주기관명, 과업대상지, 과업기간표시, 과업기간일수 }),
    ]);

    return {
      fileBaseName: 용역명,
      도급예정액: statement.도급예정액,
      statement,
      xlsxBase64: xlsxBuf.toString("base64"),
      hwpxBase64: hwpxBuf.toString("base64"),
    };
  });

  const previewFnName = `previewRailwayDiagnosisSignal${suffix}Directive`;
  exports[previewFnName] = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
    const uid = request.auth && request.auth.uid;
    if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

    const data = request.data || {};
    const 용역명 = String(data.용역명 || "").trim();
    const 발주기관명 = String(data.발주기관명 || "").trim();
    const 과업대상지 = String(data.과업대상지 || "").trim();
    const 과업기간일수 = Number(data.과업기간일수);
    if (!용역명 || !발주기관명 || !과업대상지) {
      throw new HttpsError("invalid-argument", "용역명·발주기관명·과업대상지를 모두 입력해주세요.");
    }
    if (!Number.isFinite(과업기간일수) || 과업기간일수 <= 0) {
      throw new HttpsError("invalid-argument", "과업기간(일수)을 올바르게 입력해주세요.");
    }

    const 과업기간표시 = environmentCalc.formatPeriod(과업기간일수);
    const 추가요구사항 = sanitizeExtraClauses(data.추가요구사항);
    const 문단수정 = sanitizeParagraphEdits(data.문단수정);
    const hwpxBuf = await buildRailwayDiagnosisSignalDirective(variant, { 추가요구사항, 문단수정, 용역명, 발주기관명, 과업대상지, 과업기간표시, 과업기간일수 });
    return { previewText: await extractReadableText(hwpxBuf) };
  });
}

makeRailwayDiagnosisSignalService("diagnosis", "Diagnosis");
makeRailwayDiagnosisSignalService("performance", "Performance");

async function prepareRailwayDiagnosisSignalItem(variant, rawInput) {
  const input = assertRailwayDiagnosisSignalInput(rawInput, variant);
  const { criteriaRows, wageByGrade, criteriaResult, labor } = await runRailwayDiagnosisSignalCalculation(variant, input);
  const GRADES = railwayDiagnosisSignalCalc.GRADES(variant);
  const rows = criteriaResult.map((row, i) => ({
    업무구분: row.업무구분,
    단위: row.단위,
    기간: labor.rows[i].기간 || 1,
    기준grades: criteriaRows[i] ? criteriaRows[i].grades : {},
    grades: row.grades,
    적용배율: row.환산계수값,
    비고: row.비고,
  }));
  const unitPriceItemDefs = criteriaResult.map((row, i) => ({
    품목명: row.업무구분,
    기간: labor.rows[i].기간 || 1,
    등급별: GRADES.filter((g) => row.grades[g] > 0).map((g) => ({ 등급: g, 인원: row.grades[g] })),
  }));
  const 사업조건 = criteriaRows
    .filter((row) => row.환산계수 && row.환산계수.type !== "const")
    .map((row) => ({
      항목: `${row.업무구분}${row.변수설명 ? ` (${row.변수설명})` : ""}`,
      값: (input.quantitiesByRow && input.quantitiesByRow[row.id]) || 0,
    }));
  return {
    key: `railwayDiagnosisSignal${variant === "diagnosis" ? "Diagnosis" : "Performance"}`,
    label: `철도시설 정밀진단 및 성능평가(신호제어분야) - ${RAILWAY_DIAGNOSIS_SIGNAL_VARIANT_LABEL[variant]}`,
    GRADES, SECTOR_COL: RAILWAY_DIAGNOSIS_SIGNAL_SECTOR_COL, wageKeyByGrade: {}, wageByGrade,
    rows,
    사업조건,
    적용계수: [],
    unitPriceItemDefs,
    직접인건비: labor.직접인건비,
    직접경비: (input.rates && input.rates.직접경비) ?? 5000000,
    설명: `철도시설 ${RAILWAY_DIAGNOSIS_SIGNAL_VARIANT_LABEL[variant]}(신호제어분야) 용역`,
    referenceImages: { basketFolder: "railwayDiagnosisSignal", variant },
  };
}
async function prepareRailwayDiagnosisSignalDiagnosisItem(rawInput) {
  return prepareRailwayDiagnosisSignalItem("diagnosis", rawInput);
}
async function prepareRailwayDiagnosisSignalPerformanceItem(rawInput) {
  return prepareRailwayDiagnosisSignalItem("performance", rawInput);
}

// ============================================================================
// 69. 철도시설 정밀진단 및 성능평가(전철전력분야) (railwayDiagnosisPower) —
// variant "diagnosis"(제2장 정밀진단, 297개 세부항목) / "performance"(제3장 성능평가,
// 7개 세부항목). 두 variant가 폴더 하나(railwayDiagnosisPower)를 공유하되 카탈로그에는
// 별도 품목 2개로 노출한다(railwayDiagnosisSignal과 같은 구조). 환산계수 코드 하나를
// 여러 세부항목이 공유하므로(diagnosis 297행→54코드) 입력은 "행별"이 아니라 "코드별"로
// 받는다(quantitiesByCode). 가중합산식(6,7,11,16,17,18)은 코드당 N1/N2/(N3) 여러 값을
// 받는다(quantitiesByCode[code].values). 노임단가 분야는 "전기"(사용자 명시 확정).
// ============================================================================
const RAILWAY_DIAGNOSIS_POWER_SECTOR_COL = 3; // 노임단가표 "전기" 열(VLOOKUP 열번호) — railwayDiagnosisPowerCalc.WAGE_FIELD와 일치
const RAILWAY_DIAGNOSIS_POWER_FACTOR_SHEET = "6.보정계수·환산계수 산출";
const RAILWAY_DIAGNOSIS_POWER_INSURANCE_SHEET = "9.엔지니어링공제비";
const RAILWAY_DIAGNOSIS_POWER_VARIANT_LABEL = { diagnosis: "정밀진단", performance: "성능평가" };

function assertRailwayDiagnosisPowerInput(data, variant) {
  const d = data || {};
  const num = (v) => Math.max(0, Number(v) || 0);
  const defs = variant === "performance" ? railwayDiagnosisPowerCalc.FACTOR_DEFS_PERFORMANCE : railwayDiagnosisPowerCalc.FACTOR_DEFS_DIAGNOSIS;

  const quantitiesByCode = {};
  Object.keys(d.quantitiesByCode || {}).forEach((code) => {
    const raw = (d.quantitiesByCode && d.quantitiesByCode[code]) || {};
    const def = defs[code];
    if (def && def.type === "weighted") {
      quantitiesByCode[code] = { values: (Array.isArray(raw.values) ? raw.values : []).map(num) };
    } else {
      quantitiesByCode[code] = { value: num(raw.value) };
    }
  });

  const facilityByCode = {};
  Object.keys(d.facilityByCode || {}).forEach((code) => {
    const v = d.facilityByCode[code];
    facilityByCode[code] = railwayDiagnosisPowerCalc.FACILITY_CORRECTION[v] != null ? v : "그외설비";
  });

  return { variant, quantitiesByCode, facilityByCode, rates: d.rates || {} };
}

async function runRailwayDiagnosisPowerCalculation(variant, input) {
  const db = admin.firestore();
  const [criteriaRows, wageByGrade] = await Promise.all([
    railwayDiagnosisPowerCalc.fetchCriteriaRows(db, variant),
    railwayDiagnosisPowerCalc.fetchWageByGrade(db),
  ]);
  const criteriaResult = railwayDiagnosisPowerCalc.computeCriteriaResult(variant, criteriaRows, input.quantitiesByCode, input.facilityByCode);
  const labor = railwayDiagnosisPowerCalc.computeLaborCost(variant, criteriaResult, wageByGrade);
  const statement = environmentCalc.computeStatement(labor.직접인건비, input.rates);
  return { criteriaRows, wageByGrade, criteriaResult, labor, statement };
}

// calc.js의 computeCriteriaResult()가 이미 각 행에 정의를 끼워 리턴하므로(row.정의), computeLaborCost()가
// 그 행을 그대로 펼쳐 만드는 labor.rows에도 정의가 그대로 남아있다 — 따로 criteriaRows와 인덱스 매칭할 필요 없음.
function railwayDiagnosisPowerTechnicalRows(labor) {
  return labor.rows
    .filter((r) => r.계 > 0)
    .map((r) => ({
      업무구분: r.업무구분, 세부항목: r.세부항목, 단위: r.단위, grades: r.grades,
      기간: r.기간, 계: r.계, 정의: r.정의 || "",
    }));
}

// criteriaResult(calc.js)에 이미 적용배율·비고(실제로 적용된 환산계수·보정계수 설명)가 들어있으므로
// 여기서 다시 계산하지 않고 그대로 가져다 쓴다.
function railwayDiagnosisPowerFactorRows(GRADES, criteriaRows, criteriaResult) {
  return criteriaRows.map((row, i) => {
    const entry = {
      업무구분: `${row.업무구분 || ""}${row.세부항목 ? ` - ${row.세부항목}` : ""}`,
      환산계수: criteriaResult[i].환산계수,
      보정계수: criteriaResult[i].보정계수,
      비고: criteriaResult[i].비고,
    };
    GRADES.forEach((g) => {
      entry[`기준_${g}`] = row.grades[g] || "";
      entry[`최종_${g}`] = criteriaResult[i].grades[g] || "";
    });
    return entry;
  });
}

// "사업조건" 표 — 환산계수 코드별(fixed 제외) 사용자가 입력한 수량을 보여준다. 가중합산 코드는
// N1/N2/(N3)를 전부 나열한다. 값이 전부 0인 코드는 표에서 생략한다(입력 안 한 설비는 안 보여줌).
function railwayDiagnosisPowerConditionRows(variant, input) {
  const defs = variant === "performance" ? railwayDiagnosisPowerCalc.FACTOR_DEFS_PERFORMANCE : railwayDiagnosisPowerCalc.FACTOR_DEFS_DIAGNOSIS;
  const rows = [];
  Object.keys(defs).forEach((code) => {
    const def = defs[code];
    if (def.type === "fixed") return;
    const qty = (input.quantitiesByCode && input.quantitiesByCode[code]) || {};
    let 값;
    let hasValue;
    if (def.type === "weighted") {
      const values = qty.values || [];
      hasValue = values.some((v) => Number(v) > 0);
      값 = values.map((v, i) => `N${i + 1}=${Number(v) || 0}`).join(", ");
    } else {
      const v = Number(qty.value) || 0;
      hasValue = v > 0;
      값 = `${v}`;
    }
    if (!hasValue) return;
    rows.push({ 항목: `환산계수${code} — ${def.desc}`, 값 });
  });
  return rows;
}

// "적용계수" 표 — 보정계수_시설특성이 걸린 코드(diagnosis만, 동작상태/부분방전/SF6수분)에
// 사용자가 선택한 설비유형과 그 보정값을 보여준다. 하드코딩 없이 criteriaRows에서 플래그로 찾는다.
function railwayDiagnosisPowerCorrectionRows(variant, criteriaRows, input) {
  if (variant !== "diagnosis") return [];
  const codes = [...new Set(criteriaRows.filter((r) => r.보정계수_시설특성).map((r) => r.환산계수))];
  return codes.map((code) => {
    const key = (input.facilityByCode && input.facilityByCode[code]) || "그외설비";
    const corr = railwayDiagnosisPowerCalc.FACILITY_CORRECTION[key] != null ? railwayDiagnosisPowerCalc.FACILITY_CORRECTION[key] : 1.0;
    const def = railwayDiagnosisPowerCalc.FACTOR_DEFS_DIAGNOSIS[code];
    return { 항목: `보정계수(환산계수${code} ${def ? def.desc : ""} 시설특성: ${key})`, 값: corr };
  });
}

async function buildRailwayDiagnosisPowerExcel(variant, {
  용역명, 발주기관명, 과업대상지, 과업기간표시,
  input, criteriaRows, wageByGrade, criteriaResult, labor, statement,
}) {
  const ExcelJS = require("exceljs");
  const GRADES = railwayDiagnosisPowerCalc.gradesOf(variant);

  const factorRows = railwayDiagnosisPowerFactorRows(GRADES, criteriaRows, criteriaResult);

  const 사업조건 = railwayDiagnosisPowerConditionRows(variant, input);
  const 적용계수 = railwayDiagnosisPowerCorrectionRows(variant, criteriaRows, input);
  const 과업별시작행 = excelLib.factorSheetTaskStartRow(사업조건.length, 적용계수.length);

  const laborItems = criteriaRows.map((row, i) => ({
    업무구분: `${row.업무구분 || ""}${row.세부항목 ? ` - ${row.세부항목}` : ""}`,
    단위: row.단위,
    기간: labor.rows[i].기간 || 1,
    counts: row.grades,
    환산계수: excelLib.formulaCell(`'${RAILWAY_DIAGNOSIS_POWER_FACTOR_SHEET}'!B${과업별시작행 + i}`, factorRows[i].환산계수),
    보정계수: excelLib.formulaCell(`'${RAILWAY_DIAGNOSIS_POWER_FACTOR_SHEET}'!C${과업별시작행 + i}`, factorRows[i].보정계수),
  }));
  const { rows: rdpLaborRows, 직접인건비 } = excelLib.buildLaborRows(laborItems, GRADES, wageByGrade, RAILWAY_DIAGNOSIS_POWER_SECTOR_COL, 3, {}, { splitFactors: true });
  const rdpMoneyCol = excelLib.gradeColLetter(GRADES.length + 4);
  const laborRange = `${rdpMoneyCol}3:${rdpMoneyCol}${2 + laborItems.length}`;

  const { rates } = statement;
  const byType = Object.fromEntries(statement.rows.map((r) => [r.공종, r.금액]));
  const 직접경비 = rates.직접경비;
  const 제경비 = byType["제경비"];
  const 기술료 = byType["기술료"];
  const 소계 = 직접인건비 + 직접경비 + 제경비 + 기술료;
  const 손해공제비기본값 = byType["손해공제비"];
  const 합계 = 소계 + 손해공제비기본값;
  const 부가세 = byType["부가가치세"];
  const 총용역비 = statement.도급예정액;

  const today = new Date();
  const 연도 = `${today.getFullYear()}년`;
  const 작성연월 = `${today.getFullYear()}년 ${today.getMonth() + 1}월`;

  const wb = new ExcelJS.Workbook();

  excelLib.buildCoverPageSheet(wb.addWorksheet("1.설계표지"), { 연도, 용역명, 발주기관명 });

  excelLib.buildSummarySheet(wb.addWorksheet("2.갑지"), {
    용역명,
    작성연월,
    사업위치: 과업대상지,
    사업개요: [`철도시설 ${RAILWAY_DIAGNOSIS_POWER_VARIANT_LABEL[variant]}(전철전력분야) 용역(세부내역 7.경비·산출내역서 참조)`],
    사업기간: 과업기간표시,
    총용역비: excelLib.formulaCell("'3.총괄'!K22", 총용역비),
    순용역비: excelLib.formulaCell("'3.총괄'!K18", 합계),
    부가가치세: excelLib.formulaCell("'3.총괄'!K20", 부가세),
    발주기관명,
  });

  excelLib.buildOverallSheet(wb.addWorksheet("3.총괄"), {
    용역명,
    rows: [
      { label: "1. 직접인건비", 노무비: excelLib.formulaCell(`SUM('5.투입인원수 산정'!${laborRange})`, 직접인건비), 합계금액: excelLib.formulaCell("F4", 직접인건비) },
      { label: "2. 직접경비", 경비금액: excelLib.formulaCell("'7.경비'!F6", 직접경비), 합계금액: excelLib.formulaCell("J6", 직접경비) },
      { label: "3. 제경비", 합계금액: excelLib.formulaCell("K4*110/100", 제경비), 비고: `직접인건비×${rates.제경비율}%` },
      { label: "4. 기술료", 합계금액: excelLib.formulaCell("(K4+K8)*20/100", 기술료), 비고: `(직접인건비+제경비)×${rates.기술료율}%` },
      { label: "소   계", 합계금액: excelLib.formulaCell("SUM(K4:K10)", 소계), bold: true },
      { label: "5. 손해배상공제료", 합계금액: excelLib.formulaCell(`'${RAILWAY_DIAGNOSIS_POWER_INSURANCE_SHEET}'!B5`, 손해공제비기본값), 비고: "엔지니어링공제조합 견적 반영" },
      { label: "6. 절   사", 합계금액: 0, 비고: "미적용(정책 미정)" },
      { label: "합   계", 합계금액: excelLib.formulaCell("SUM(K12:K16)", 합계), bold: true },
      { label: "7. 부가가치세", 합계금액: excelLib.formulaCell("K18*10/100", 부가세), 비고: `합계×${rates.부가세율}%` },
      { label: "총 용 역 비", 합계금액: excelLib.formulaCell("K18+K20", 총용역비), bold: true },
    ],
  });

  const unitPriceItemDefs = criteriaResult.map((row, i) => ({
    품목명: `${row.업무구분 || ""}${row.세부항목 ? ` - ${row.세부항목}` : ""}`,
    기간: labor.rows[i].기간 || 1,
    등급별: GRADES.filter((g) => row.grades[g] > 0).map((g) => ({
      등급: g,
      인원: excelLib.formulaCell(laborSheetCellRefSplit(GRADES, g, i), row.grades[g]),
    })),
  }));
  excelLib.buildUnitPriceListSheet(wb.addWorksheet("4.일위대가"), {
    items: excelLib.buildUnitPriceItems(unitPriceItemDefs, wageByGrade, RAILWAY_DIAGNOSIS_POWER_SECTOR_COL),
  });

  const laborSheet = wb.addWorksheet("5.투입인원수 산정");
  excelLib.buildLaborEstimateSheet(laborSheet, { GRADES, rows: rdpLaborRows, splitFactors: true });
  excelLib.embedReferenceImages(wb, laborSheet, {
    buffers: readCriteriaImages("railwayDiagnosisPower", "투입인원수_산정기준", variant),
    startCol: nextFreeCol(laborSheet), row: 0, width: 420, height: 594,
  });

  const factorSheet = wb.addWorksheet(RAILWAY_DIAGNOSIS_POWER_FACTOR_SHEET);
  const factorSheetResult = excelLib.buildFactorSheet(factorSheet, {
    사업조건,
    적용계수,
    과업별적용: {
      columns: [
        { key: "업무구분", type: "name", header: "업 무 구 분" },
        { key: "환산계수", type: "qty", header: "환산계수" },
        { key: "보정계수", type: "qty", header: "보정계수" },
        { key: "비고", type: "note", header: "비 고" },
        ...GRADES.map((g) => ({ key: `기준_${g}`, type: "qty", header: `${g}\n(기준)` })),
        ...GRADES.map((g) => ({ key: `최종_${g}`, type: "qty", header: `${g}\n(최종)` })),
      ],
      rows: factorRows,
    },
  });
  if (factorSheetResult.과업별시작행 !== 과업별시작행) {
    throw new Error(`"5.투입인원수 산정"이 참조한 행(${과업별시작행})과 실제 "${RAILWAY_DIAGNOSIS_POWER_FACTOR_SHEET}" 레이아웃이 어긋났다.`);
  }
  excelLib.embedReferenceImages(wb, factorSheet, {
    buffers: readCriteriaImages("railwayDiagnosisPower", "환산계수_보정계수", variant),
    startCol: nextFreeCol(factorSheet), row: 0, width: 420, height: 594,
  });

  excelLib.buildListSheet(wb.addWorksheet("7.경비"), {
    title: "단   가   산   출   서",
    columns: [
      { key: "항목", type: "name", header: "항 목" },
      { key: "산출내역", type: "spec", header: "산 출 내 역", width: 32 },
      { key: "수량", type: "qty", header: "수 량" },
      { key: "단위", type: "unit", header: "단 위" },
      { key: "단가", type: "amount", header: "단 가" },
      { key: "금액", type: "amount", header: "금 액" },
    ],
    rows: buildDirectExpenseRows(직접경비, ["제출도서 인쇄비", "현장측정 장비 운반비", "전력설비 정전작업 입회비"]),
    totalColumns: ["금액"],
  });

  const wageTable = await environmentCalc.fetchWageTableRows(admin.firestore());
  const wageSheet = wb.addWorksheet("8.노임단가");
  excelLib.buildListSheet(wageSheet, {
    title: "노   임   단   가",
    columns: [
      { key: "직종명", type: "name", header: "직 종 명", width: 14 },
      ...["기계설비", "전기", "정보통신", "건설", "환경", "원자력", "기타"].map((f) => ({ key: f, type: "amount", header: f, width: 12 })),
    ],
    rows: wageTable,
    totalColumns: [],
  });
  // 표(직종명+7개 분야, H열까지) 바로 옆 I열에 붙인다 — 인쇄 영역도 이 이미지까지 포함하도록
  // L열까지 넓혀뒀다(excelReportLibrary.js의 applyCleanPrintFrame, "8.노임단가" 전용 여유 4칸
  // 참고, 2027-01-02 사용자 보고).
  excelLib.embedReferenceImage(wb, wageSheet, { buffer: readWageNoticeImage(), col: 8, row: 0, width: 480, height: 679 });

  excelLib.buildEngineeringInsuranceSheet(wb.addWorksheet(RAILWAY_DIAGNOSIS_POWER_INSURANCE_SHEET), { 견적액: 손해공제비기본값 });

  wb.eachSheet((ws) => excelLib.applyCleanPrintFrame(ws));

  return Buffer.from(await wb.xlsx.writeBuffer());
}

async function buildRailwayDiagnosisPowerDirective(variant, { 용역명, 발주기관명, 과업대상지, 과업기간표시, 과업기간일수, 추가요구사항, 문단수정 }) {
  const templatePath = path.join(__dirname, "serviceBlueprint", "railwayDiagnosisPower", "templates", `directive_${variant}.hwpx`);
  const zip = await JSZip.loadAsync(fs.readFileSync(templatePath));
  const sectionNames = Object.keys(zip.files).filter((n) => /^Contents\/section\d+\.xml$/i.test(n));

  const today = new Date().toISOString().slice(0, 10);
  const valueByToken = {
    "용역명": 용역명,
    "날짜": today,
    "발주기관명": 발주기관명,
    "과업대상지": 과업대상지,
    "과업기간": 과업기간표시,
  };

  const scheduleCategories = RAILWAY_DIAGNOSIS_SCHEDULE_CATEGORIES_BY_VARIANT[variant];
  let scheduleTableXml = "";
  if (scheduleCategories && Number.isFinite(과업기간일수) && 과업기간일수 > 0) {
    ({ xml: scheduleTableXml } = scheduleTableLib.buildScheduleTableXml({
      categories: scheduleCategories,
      totalDays: 과업기간일수,
      weights: RAILWAY_DIAGNOSIS_SCHEDULE_WEIGHTS_BY_VARIANT[variant],
      usableWidth: RAILWAY_DIAGNOSIS_USABLE_WIDTH,
      emptyBorderFillIDRef: "4",
      filledBorderFillIDRef: "5",
      tblBorderFillIDRef: "4",
    }));
  }

  for (const name of sectionNames) {
    let xml = await zip.file(name).async("string");
    xml = applyParagraphEdits(xml, 문단수정);
    xml = applyGenericExtraClauses(xml, 추가요구사항);
    xml = insertAfterParagraphText(xml, "Ⅳ. 예정공정표", scheduleTableXml, { last: true });
    xml = xml.replace(/\{\{([^}]+)\}\}/g, (m, token) => {
      const value = valueByToken[token.trim()];
      return value != null ? escapeXml(value) : m;
    });
    zip.file(name, xml);
  }

  return zip.generateAsync({ type: "nodebuffer" });
}

function makeRailwayDiagnosisPowerService(variant, suffix) {
  const calcFnName = `calculateRailwayDiagnosisPower${suffix}Fee`;
  exports[calcFnName] = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
    const uid = request.auth && request.auth.uid;
    if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

    const input = assertRailwayDiagnosisPowerInput(request.data, variant);
    const { labor, statement } = await runRailwayDiagnosisPowerCalculation(variant, input);
    return {
      technicalRows: railwayDiagnosisPowerTechnicalRows(labor),
      직접인건비: labor.직접인건비, statement,
    };
  });

  const genFnName = `generateRailwayDiagnosisPower${suffix}Documents`;
  exports[genFnName] = onCall({ memory: "512MiB", timeoutSeconds: 60 }, async (request) => {
    const uid = request.auth && request.auth.uid;
    if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

    const data = request.data || {};
    const 용역명 = String(data.용역명 || "").trim();
    const 발주기관명 = String(data.발주기관명 || "").trim();
    const 과업대상지 = String(data.과업대상지 || "").trim();
    const 과업기간일수 = Number(data.과업기간일수);
    if (!용역명 || !발주기관명 || !과업대상지) {
      throw new HttpsError("invalid-argument", "용역명·발주기관명·과업대상지를 모두 입력해주세요.");
    }
    if (!Number.isFinite(과업기간일수) || 과업기간일수 <= 0) {
      throw new HttpsError("invalid-argument", "과업기간(일수)을 올바르게 입력해주세요.");
    }

    const input = assertRailwayDiagnosisPowerInput(data, variant);
    const { criteriaRows, wageByGrade, criteriaResult, labor, statement } = await runRailwayDiagnosisPowerCalculation(variant, input);
    await consumeGeneration(uid);

    const 과업기간표시 = environmentCalc.formatPeriod(과업기간일수);
    const 추가요구사항 = sanitizeExtraClauses(data.추가요구사항);
    const 문단수정 = sanitizeParagraphEdits(data.문단수정);
    const [xlsxBuf, hwpxBuf] = await Promise.all([
      buildRailwayDiagnosisPowerExcel(variant, { 용역명, 발주기관명, 과업대상지, 과업기간표시, input, criteriaRows, wageByGrade, criteriaResult, labor, statement }),
      buildRailwayDiagnosisPowerDirective(variant, { 추가요구사항, 문단수정, 용역명, 발주기관명, 과업대상지, 과업기간표시, 과업기간일수 }),
    ]);

    return {
      fileBaseName: 용역명,
      도급예정액: statement.도급예정액,
      statement,
      xlsxBase64: xlsxBuf.toString("base64"),
      hwpxBase64: hwpxBuf.toString("base64"),
    };
  });

  const previewFnName = `previewRailwayDiagnosisPower${suffix}Directive`;
  exports[previewFnName] = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
    const uid = request.auth && request.auth.uid;
    if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

    const data = request.data || {};
    const 용역명 = String(data.용역명 || "").trim();
    const 발주기관명 = String(data.발주기관명 || "").trim();
    const 과업대상지 = String(data.과업대상지 || "").trim();
    const 과업기간일수 = Number(data.과업기간일수);
    if (!용역명 || !발주기관명 || !과업대상지) {
      throw new HttpsError("invalid-argument", "용역명·발주기관명·과업대상지를 모두 입력해주세요.");
    }
    if (!Number.isFinite(과업기간일수) || 과업기간일수 <= 0) {
      throw new HttpsError("invalid-argument", "과업기간(일수)을 올바르게 입력해주세요.");
    }

    const 과업기간표시 = environmentCalc.formatPeriod(과업기간일수);
    const 추가요구사항 = sanitizeExtraClauses(data.추가요구사항);
    const 문단수정 = sanitizeParagraphEdits(data.문단수정);
    const hwpxBuf = await buildRailwayDiagnosisPowerDirective(variant, { 추가요구사항, 문단수정, 용역명, 발주기관명, 과업대상지, 과업기간표시, 과업기간일수 });
    return { previewText: await extractReadableText(hwpxBuf) };
  });
}

makeRailwayDiagnosisPowerService("diagnosis", "Diagnosis");
makeRailwayDiagnosisPowerService("performance", "Performance");

async function prepareRailwayDiagnosisPowerItem(variant, rawInput) {
  const input = assertRailwayDiagnosisPowerInput(rawInput, variant);
  const { criteriaRows, wageByGrade, criteriaResult, labor } = await runRailwayDiagnosisPowerCalculation(variant, input);
  const GRADES = railwayDiagnosisPowerCalc.gradesOf(variant);
  const rows = criteriaRows.map((row, i) => ({
    업무구분: `${row.업무구분 || ""}${row.세부항목 ? ` - ${row.세부항목}` : ""}`,
    단위: row.단위,
    기간: labor.rows[i].기간 || 1,
    기준grades: row.grades,
    grades: criteriaResult[i].grades,
    적용배율: criteriaResult[i].적용배율,
    환산계수: criteriaResult[i].환산계수,
    보정계수: criteriaResult[i].보정계수,
    비고: criteriaResult[i].비고,
  }));
  const unitPriceItemDefs = criteriaResult.map((row, i) => ({
    품목명: `${row.업무구분 || ""}${row.세부항목 ? ` - ${row.세부항목}` : ""}`,
    기간: labor.rows[i].기간 || 1,
    등급별: GRADES.filter((g) => row.grades[g] > 0).map((g) => ({ 등급: g, 인원: row.grades[g] })),
  }));
  return {
    key: `railwayDiagnosisPower${variant === "diagnosis" ? "Diagnosis" : "Performance"}`,
    label: `철도시설 정밀진단 및 성능평가(전철전력분야) - ${RAILWAY_DIAGNOSIS_POWER_VARIANT_LABEL[variant]}`,
    GRADES, SECTOR_COL: RAILWAY_DIAGNOSIS_POWER_SECTOR_COL, wageKeyByGrade: {}, wageByGrade,
    rows,
    사업조건: railwayDiagnosisPowerConditionRows(variant, input),
    적용계수: railwayDiagnosisPowerCorrectionRows(variant, criteriaRows, input),
    unitPriceItemDefs,
    직접인건비: labor.직접인건비,
    직접경비: (input.rates && input.rates.직접경비) ?? 5000000,
    설명: `철도시설 ${RAILWAY_DIAGNOSIS_POWER_VARIANT_LABEL[variant]}(전철전력분야) 용역`,
    referenceImages: { basketFolder: "railwayDiagnosisPower", variant },
  };
}
async function prepareRailwayDiagnosisPowerDiagnosisItem(rawInput) {
  return prepareRailwayDiagnosisPowerItem("diagnosis", rawInput);
}
async function prepareRailwayDiagnosisPowerPerformanceItem(rawInput) {
  return prepareRailwayDiagnosisPowerItem("performance", rawInput);
}

// ============================================================================
// 70. 철도시설 정밀진단 및 성능평가(통신분야) (railwayDiagnosisComm) —
// variant "diagnosis"(제2장 정밀진단) / "performance"(제3장 성능평가). 두 variant가
// 폴더 하나(railwayDiagnosisComm)를 공유하되 카탈로그에는 별도 품목 2개로 노출한다
// (infoCommSupervision/railwayDiagnosisSignal과 같은 구조). GRADES는 variant 상관없이
// 공통 상수(calc.js 참고, 다른 두 철도 바구니와 달리 함수가 아님). 입력은 named 수량
// 필드들을 input 객체 하나로 받아 그대로 computeCriteriaResult에 넘긴다(quantitiesByRow
// 패턴이 아님). diagnosis만 보정계수 2축(케이블코어페어수/철도종류)이 있고 calc.js
// computeCriteriaResult() 내부에서 이미 곱해져 적용배율에 반영된다. 노임단가 분야는
// "정보통신"(사용자 명시 확정).
// ============================================================================
const RAILWAY_DIAGNOSIS_COMM_SECTOR_COL = 4; // 노임단가표 "정보통신" 열(VLOOKUP 열번호) — railwayDiagnosisCommCalc.WAGE_FIELD와 일치
const RAILWAY_DIAGNOSIS_COMM_FACTOR_SHEET = "6.보정계수·환산계수 산출";
const RAILWAY_DIAGNOSIS_COMM_INSURANCE_SHEET = "9.엔지니어링공제비";
const RAILWAY_DIAGNOSIS_COMM_VARIANT_LABEL = { diagnosis: "정밀진단", performance: "성능평가" };

const RAILWAY_DIAGNOSIS_COMM_DIAGNOSIS_FIELDS = [
  ["역사개소수", "역사 개소수", "개소"],
  ["정밀진단대상설비개수", "정밀진단 대상설비 개수", "개"],
  ["모듈검사대수", "모듈검사 대수", "대"],
  ["NMS_EMS대수", "NMS/EMS 대수", "대"],
  ["BER측정회선수", "BER측정 회선수", "회선"],
  ["절연저항동케이블개소수", "절연저항(동케이블) 개소수", "개소"],
  ["절연저항UPS대수", "절연저항(UPS) 대수", "대"],
  ["저항전압대수", "저항전압 대수", "대"],
  ["내부저항대수", "내부저항 대수", "대"],
  ["열상측정대수", "열상측정 대수", "대"],
  ["손실측정개소수", "손실측정 개소수", "개소"],
  ["영상확인대수", "영상확인 대수", "대"],
  ["전계강도측정대수", "전계강도측정 대수", "대"],
  ["전계강도측정케이블안테나개소수", "전계강도측정(케이블안테나) 개소수", "개소"],
  ["전계강도측정중계장치대수", "전계강도측정(중계장치) 대수", "대"],
  ["전계강도측정RRU대수", "전계강도측정(RRU) 대수", "대"],
  ["결합손실대수", "결합손실 대수", "대"],
  ["부식검사대수", "부식검사 대수", "대"],
  ["통화감도대수", "통화감도 대수", "대"],
  ["본선개수", "본선 개수", "개"],
  ["기지선개수", "기지선 개수", "개"],
  ["지선개수", "지선 개수", "개"],
  ["정밀진단대상설비세분류종류수", "정밀진단 대상설비 세분류 종류수", "종"],
];
const RAILWAY_DIAGNOSIS_COMM_PERFORMANCE_FIELDS = [
  ["성능평가대상설비개수", "성능평가 대상설비 개수", "개"],
  ["성능평가대상설비세분류종류수", "성능평가 대상설비 세분류 종류수", "종"],
  ["본선개수", "본선 개수", "개"],
  ["기지선개수", "기지선 개수", "개"],
  ["지선개수", "지선 개수", "개"],
];

function assertRailwayDiagnosisCommInput(data, variant) {
  const d = data || {};
  const num = (v) => Math.max(0, Number(v) || 0);
  const common = {
    본선개수: num(d.본선개수),
    기지선개수: num(d.기지선개수),
    지선개수: num(d.지선개수),
    rates: d.rates || {},
    variant,
  };
  if (variant === "diagnosis") {
    return {
      ...common,
      역사개소수: num(d.역사개소수),
      정밀진단대상설비개수: num(d.정밀진단대상설비개수),
      모듈검사대수: num(d.모듈검사대수),
      NMS_EMS대수: num(d.NMS_EMS대수),
      BER측정회선수: num(d.BER측정회선수),
      절연저항동케이블개소수: num(d.절연저항동케이블개소수),
      절연저항UPS대수: num(d.절연저항UPS대수),
      저항전압대수: num(d.저항전압대수),
      내부저항대수: num(d.내부저항대수),
      열상측정대수: num(d.열상측정대수),
      손실측정개소수: num(d.손실측정개소수),
      영상확인대수: num(d.영상확인대수),
      전계강도측정대수: num(d.전계강도측정대수),
      전계강도측정케이블안테나개소수: num(d.전계강도측정케이블안테나개소수),
      전계강도측정중계장치대수: num(d.전계강도측정중계장치대수),
      전계강도측정RRU대수: num(d.전계강도측정RRU대수),
      결합손실대수: num(d.결합손실대수),
      부식검사대수: num(d.부식검사대수),
      통화감도대수: num(d.통화감도대수),
      정밀진단대상설비세분류종류수: num(d.정밀진단대상설비세분류종류수),
      케이블코어페어수: d.케이블코어페어수 || "1C/1P",
      철도종류: d.철도종류 || "도시철도",
    };
  }
  return {
    ...common,
    성능평가대상설비개수: num(d.성능평가대상설비개수),
    성능평가대상설비세분류종류수: num(d.성능평가대상설비세분류종류수),
  };
}

async function runRailwayDiagnosisCommCalculation(variant, input) {
  const db = admin.firestore();
  const [criteriaRows, wageByGrade] = await Promise.all([
    railwayDiagnosisCommCalc.fetchCriteriaRows(db, variant),
    railwayDiagnosisCommCalc.fetchWageByGrade(db),
  ]);
  const criteriaResult = railwayDiagnosisCommCalc.computeCriteriaResult(variant, criteriaRows, input);
  const labor = railwayDiagnosisCommCalc.computeLaborCost(criteriaResult, wageByGrade);
  const statement = environmentCalc.computeStatement(labor.직접인건비, input.rates);
  return { criteriaRows, wageByGrade, criteriaResult, labor, statement };
}

// criteriaResult(calc.js)에 이미 "정의"가 담겨 나온다(row.정의 || "") — criteriaRows를
// 따로 인덱스로 끼워 맞출 필요 없음.
function railwayDiagnosisCommTechnicalRows(criteriaResult, labor) {
  return criteriaResult
    .map((r, i) => ({
      업무구분: r.업무구분, 세부항목: r.세부항목, 단위: r.단위, grades: r.grades,
      기간: labor.rows[i].기간 || 1, 계: labor.rows[i].계 || 0,
      정의: r.정의,
    }))
    .filter((r) => r.계 > 0);
}

function railwayDiagnosisCommConditionRows(variant, input) {
  const fields = variant === "diagnosis" ? RAILWAY_DIAGNOSIS_COMM_DIAGNOSIS_FIELDS : RAILWAY_DIAGNOSIS_COMM_PERFORMANCE_FIELDS;
  return fields.map(([key, label, unit]) => ({ 항목: label, 값: `${input[key]}${unit}` }));
}

function railwayDiagnosisCommCorrectionRows(variant, input) {
  if (variant !== "diagnosis") return [];
  const corr = railwayDiagnosisCommCalc.computeCorrectionFactors(input);
  return [
    { 항목: "보정계수(케이블 코어/페어 수)", 값: corr.케이블코어페어수, 설명: input.케이블코어페어수 },
    { 항목: "보정계수(철도 종류)", 값: corr.철도종류, 설명: input.철도종류 },
  ];
}

function railwayDiagnosisCommFactorRows(criteriaRows, criteriaResult) {
  return criteriaResult.map((row, i) => {
    const entry = {
      업무구분: `${row.업무구분}${row.세부항목 && row.세부항목 !== row.업무구분 ? ` - ${row.세부항목}` : ""}`,
      환산계수: row.환산계수,
      보정계수: row.보정계수,
      비고: row.비고,
    };
    railwayDiagnosisCommCalc.GRADES.forEach((g) => {
      entry[`기준_${g}`] = (criteriaRows[i].grades || {})[g] || "";
      entry[`최종_${g}`] = row.grades[g] || "";
    });
    return entry;
  });
}

async function buildRailwayDiagnosisCommExcel(variant, {
  용역명, 발주기관명, 과업대상지, 과업기간표시,
  input, criteriaRows, wageByGrade, criteriaResult, labor, statement,
}) {
  const ExcelJS = require("exceljs");
  const GRADES = railwayDiagnosisCommCalc.GRADES;

  const factorRows = railwayDiagnosisCommFactorRows(criteriaRows, criteriaResult);
  const 사업조건 = railwayDiagnosisCommConditionRows(variant, input);
  const 적용계수 = railwayDiagnosisCommCorrectionRows(variant, input);
  const 과업별시작행 = excelLib.factorSheetTaskStartRow(사업조건.length, 적용계수.length);

  // counts는 criteriaRows(배율 적용 전 원본)를 써야 한다 — criteriaResult.grades는 이미 환산계수·
  // 보정계수가 곱해진 최종값이라, 여기에 적용배율을 또 곱하면 숫자가 제곱으로 틀어진다
  // (2026-12-27 발견·수정 — 실사용 전 발견된 라이브 버그).
  const laborItems = criteriaResult.map((row, i) => ({
    업무구분: factorRows[i].업무구분,
    단위: row.단위,
    기간: labor.rows[i].기간 || 1,
    counts: (criteriaRows[i] && criteriaRows[i].grades) || row.grades,
    환산계수: excelLib.formulaCell(`'${RAILWAY_DIAGNOSIS_COMM_FACTOR_SHEET}'!B${과업별시작행 + i}`, factorRows[i].환산계수),
    보정계수: excelLib.formulaCell(`'${RAILWAY_DIAGNOSIS_COMM_FACTOR_SHEET}'!C${과업별시작행 + i}`, factorRows[i].보정계수),
  }));
  const { rows: rdcLaborRows, 직접인건비 } = excelLib.buildLaborRows(laborItems, GRADES, wageByGrade, RAILWAY_DIAGNOSIS_COMM_SECTOR_COL, 3, {}, { splitFactors: true });
  const rdcMoneyCol = excelLib.gradeColLetter(GRADES.length + 4);
  const laborRange = `${rdcMoneyCol}3:${rdcMoneyCol}${2 + laborItems.length}`;

  const { rates } = statement;
  const byType = Object.fromEntries(statement.rows.map((r) => [r.공종, r.금액]));
  const 직접경비 = rates.직접경비;
  const 제경비 = byType["제경비"];
  const 기술료 = byType["기술료"];
  const 소계 = 직접인건비 + 직접경비 + 제경비 + 기술료;
  const 손해공제비기본값 = byType["손해공제비"];
  const 합계 = 소계 + 손해공제비기본값;
  const 부가세 = byType["부가가치세"];
  const 총용역비 = statement.도급예정액;

  const today = new Date();
  const 연도 = `${today.getFullYear()}년`;
  const 작성연월 = `${today.getFullYear()}년 ${today.getMonth() + 1}월`;

  const wb = new ExcelJS.Workbook();

  excelLib.buildCoverPageSheet(wb.addWorksheet("1.설계표지"), { 연도, 용역명, 발주기관명 });

  excelLib.buildSummarySheet(wb.addWorksheet("2.갑지"), {
    용역명,
    작성연월,
    사업위치: 과업대상지,
    사업개요: [`철도시설 ${RAILWAY_DIAGNOSIS_COMM_VARIANT_LABEL[variant]}(통신분야) 용역(세부내역 7.경비·산출내역서 참조)`],
    사업기간: 과업기간표시,
    총용역비: excelLib.formulaCell("'3.총괄'!K22", 총용역비),
    순용역비: excelLib.formulaCell("'3.총괄'!K18", 합계),
    부가가치세: excelLib.formulaCell("'3.총괄'!K20", 부가세),
    발주기관명,
  });

  excelLib.buildOverallSheet(wb.addWorksheet("3.총괄"), {
    용역명,
    rows: [
      { label: "1. 직접인건비", 노무비: excelLib.formulaCell(`SUM('5.투입인원수 산정'!${laborRange})`, 직접인건비), 합계금액: excelLib.formulaCell("F4", 직접인건비) },
      { label: "2. 직접경비", 경비금액: excelLib.formulaCell("'7.경비'!F6", 직접경비), 합계금액: excelLib.formulaCell("J6", 직접경비) },
      { label: "3. 제경비", 합계금액: excelLib.formulaCell("K4*110/100", 제경비), 비고: `직접인건비×${rates.제경비율}%` },
      { label: "4. 기술료", 합계금액: excelLib.formulaCell("(K4+K8)*20/100", 기술료), 비고: `(직접인건비+제경비)×${rates.기술료율}%` },
      { label: "소   계", 합계금액: excelLib.formulaCell("SUM(K4:K10)", 소계), bold: true },
      { label: "5. 손해배상공제료", 합계금액: excelLib.formulaCell(`'${RAILWAY_DIAGNOSIS_COMM_INSURANCE_SHEET}'!B5`, 손해공제비기본값), 비고: "엔지니어링공제조합 견적 반영" },
      { label: "6. 절   사", 합계금액: 0, 비고: "미적용(정책 미정)" },
      { label: "합   계", 합계금액: excelLib.formulaCell("SUM(K12:K16)", 합계), bold: true },
      { label: "7. 부가가치세", 합계금액: excelLib.formulaCell("K18*10/100", 부가세), 비고: `합계×${rates.부가세율}%` },
      { label: "총 용 역 비", 합계금액: excelLib.formulaCell("K18+K20", 총용역비), bold: true },
    ],
  });

  const unitPriceItemDefs = criteriaResult.map((row, i) => ({
    품목명: factorRows[i].업무구분,
    기간: labor.rows[i].기간 || 1,
    등급별: GRADES.filter((g) => row.grades[g] > 0).map((g) => ({
      등급: g,
      인원: excelLib.formulaCell(laborSheetCellRefSplit(GRADES, g, i), row.grades[g]),
    })),
  }));
  excelLib.buildUnitPriceListSheet(wb.addWorksheet("4.일위대가"), {
    items: excelLib.buildUnitPriceItems(unitPriceItemDefs, wageByGrade, RAILWAY_DIAGNOSIS_COMM_SECTOR_COL),
  });

  const laborSheet = wb.addWorksheet("5.투입인원수 산정");
  excelLib.buildLaborEstimateSheet(laborSheet, { GRADES, rows: rdcLaborRows, splitFactors: true });
  excelLib.embedReferenceImages(wb, laborSheet, {
    buffers: readCriteriaImages("railwayDiagnosisComm", "투입인원수_산정기준", variant),
    startCol: nextFreeCol(laborSheet), row: 0, width: 420, height: 594,
  });

  const factorSheet = wb.addWorksheet(RAILWAY_DIAGNOSIS_COMM_FACTOR_SHEET);
  const factorSheetResult = excelLib.buildFactorSheet(factorSheet, {
    사업조건,
    적용계수,
    과업별적용: {
      columns: [
        { key: "업무구분", type: "name", header: "업 무 구 분" },
        { key: "환산계수", type: "qty", header: "환산계수" },
        { key: "보정계수", type: "qty", header: "보정계수" },
        { key: "비고", type: "note", header: "비 고" },
        ...GRADES.map((g) => ({ key: `기준_${g}`, type: "qty", header: `${g}\n(기준)` })),
        ...GRADES.map((g) => ({ key: `최종_${g}`, type: "qty", header: `${g}\n(최종)` })),
      ],
      rows: factorRows,
    },
  });
  if (factorSheetResult.과업별시작행 !== 과업별시작행) {
    throw new Error(`"5.투입인원수 산정"이 참조한 행(${과업별시작행})과 실제 "${RAILWAY_DIAGNOSIS_COMM_FACTOR_SHEET}" 레이아웃이 어긋났다.`);
  }
  excelLib.embedReferenceImages(wb, factorSheet, {
    buffers: readCriteriaImages("railwayDiagnosisComm", "환산계수_보정계수", variant),
    startCol: nextFreeCol(factorSheet), row: 0, width: 420, height: 594,
  });

  excelLib.buildListSheet(wb.addWorksheet("7.경비"), {
    title: "단   가   산   출   서",
    columns: [
      { key: "항목", type: "name", header: "항 목" },
      { key: "산출내역", type: "spec", header: "산 출 내 역", width: 32 },
      { key: "수량", type: "qty", header: "수 량" },
      { key: "단위", type: "unit", header: "단 위" },
      { key: "단가", type: "amount", header: "단 가" },
      { key: "금액", type: "amount", header: "금 액" },
    ],
    rows: buildDirectExpenseRows(직접경비, ["제출도서 인쇄비", "현장측정 장비 운반비", "통신설비 시험장비 임차비"]),
    totalColumns: ["금액"],
  });

  const wageTable = await environmentCalc.fetchWageTableRows(admin.firestore());
  const wageSheet = wb.addWorksheet("8.노임단가");
  excelLib.buildListSheet(wageSheet, {
    title: "노   임   단   가",
    columns: [
      { key: "직종명", type: "name", header: "직 종 명", width: 14 },
      ...["기계설비", "전기", "정보통신", "건설", "환경", "원자력", "기타"].map((f) => ({ key: f, type: "amount", header: f, width: 12 })),
    ],
    rows: wageTable,
    totalColumns: [],
  });
  // 표(직종명+7개 분야, H열까지) 바로 옆 I열에 붙인다 — 인쇄 영역도 이 이미지까지 포함하도록
  // L열까지 넓혀뒀다(excelReportLibrary.js의 applyCleanPrintFrame, "8.노임단가" 전용 여유 4칸
  // 참고, 2027-01-02 사용자 보고).
  excelLib.embedReferenceImage(wb, wageSheet, { buffer: readWageNoticeImage(), col: 8, row: 0, width: 480, height: 679 });

  excelLib.buildEngineeringInsuranceSheet(wb.addWorksheet(RAILWAY_DIAGNOSIS_COMM_INSURANCE_SHEET), { 견적액: 손해공제비기본값 });

  wb.eachSheet((ws) => excelLib.applyCleanPrintFrame(ws));

  return Buffer.from(await wb.xlsx.writeBuffer());
}

async function buildRailwayDiagnosisCommDirective(variant, { 용역명, 발주기관명, 과업대상지, 과업기간표시, 과업기간일수, 추가요구사항, 문단수정 }) {
  const templatePath = path.join(__dirname, "serviceBlueprint", "railwayDiagnosisComm", "templates", `directive_${variant}.hwpx`);
  const zip = await JSZip.loadAsync(fs.readFileSync(templatePath));
  const sectionNames = Object.keys(zip.files).filter((n) => /^Contents\/section\d+\.xml$/i.test(n));

  const today = new Date().toISOString().slice(0, 10);
  const valueByToken = {
    "용역명": 용역명,
    "날짜": today,
    "발주기관명": 발주기관명,
    "과업대상지": 과업대상지,
    "과업기간": 과업기간표시,
  };

  const scheduleCategories = RAILWAY_DIAGNOSIS_SCHEDULE_CATEGORIES_BY_VARIANT[variant];
  let scheduleTableXml = "";
  if (scheduleCategories && Number.isFinite(과업기간일수) && 과업기간일수 > 0) {
    ({ xml: scheduleTableXml } = scheduleTableLib.buildScheduleTableXml({
      categories: scheduleCategories,
      totalDays: 과업기간일수,
      weights: RAILWAY_DIAGNOSIS_SCHEDULE_WEIGHTS_BY_VARIANT[variant],
      usableWidth: RAILWAY_DIAGNOSIS_USABLE_WIDTH,
      emptyBorderFillIDRef: "4",
      filledBorderFillIDRef: "5",
      tblBorderFillIDRef: "4",
    }));
  }

  for (const name of sectionNames) {
    let xml = await zip.file(name).async("string");
    xml = applyParagraphEdits(xml, 문단수정);
    xml = applyGenericExtraClauses(xml, 추가요구사항);
    xml = insertAfterParagraphText(xml, "Ⅳ. 예정공정표", scheduleTableXml, { last: true });
    xml = xml.replace(/\{\{([^}]+)\}\}/g, (m, token) => {
      const value = valueByToken[token.trim()];
      return value != null ? escapeXml(value) : m;
    });
    zip.file(name, xml);
  }

  return zip.generateAsync({ type: "nodebuffer" });
}

function makeRailwayDiagnosisCommService(variant, suffix) {
  const calcFnName = `calculateRailwayDiagnosisComm${suffix}Fee`;
  exports[calcFnName] = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
    const uid = request.auth && request.auth.uid;
    if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

    const input = assertRailwayDiagnosisCommInput(request.data, variant);
    const { criteriaResult, labor, statement } = await runRailwayDiagnosisCommCalculation(variant, input);
    return {
      technicalRows: railwayDiagnosisCommTechnicalRows(criteriaResult, labor),
      직접인건비: labor.직접인건비, statement,
    };
  });

  const genFnName = `generateRailwayDiagnosisComm${suffix}Documents`;
  exports[genFnName] = onCall({ memory: "512MiB", timeoutSeconds: 60 }, async (request) => {
    const uid = request.auth && request.auth.uid;
    if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

    const data = request.data || {};
    const 용역명 = String(data.용역명 || "").trim();
    const 발주기관명 = String(data.발주기관명 || "").trim();
    const 과업대상지 = String(data.과업대상지 || "").trim();
    const 과업기간일수 = Number(data.과업기간일수);
    if (!용역명 || !발주기관명 || !과업대상지) {
      throw new HttpsError("invalid-argument", "용역명·발주기관명·과업대상지를 모두 입력해주세요.");
    }
    if (!Number.isFinite(과업기간일수) || 과업기간일수 <= 0) {
      throw new HttpsError("invalid-argument", "과업기간(일수)을 올바르게 입력해주세요.");
    }

    const input = assertRailwayDiagnosisCommInput(data, variant);
    const { criteriaRows, wageByGrade, criteriaResult, labor, statement } = await runRailwayDiagnosisCommCalculation(variant, input);
    await consumeGeneration(uid);

    const 과업기간표시 = environmentCalc.formatPeriod(과업기간일수);
    const 추가요구사항 = sanitizeExtraClauses(data.추가요구사항);
    const 문단수정 = sanitizeParagraphEdits(data.문단수정);
    const [xlsxBuf, hwpxBuf] = await Promise.all([
      buildRailwayDiagnosisCommExcel(variant, { 용역명, 발주기관명, 과업대상지, 과업기간표시, input, criteriaRows, wageByGrade, criteriaResult, labor, statement }),
      buildRailwayDiagnosisCommDirective(variant, { 추가요구사항, 문단수정, 용역명, 발주기관명, 과업대상지, 과업기간표시, 과업기간일수 }),
    ]);

    return {
      fileBaseName: 용역명,
      도급예정액: statement.도급예정액,
      statement,
      xlsxBase64: xlsxBuf.toString("base64"),
      hwpxBase64: hwpxBuf.toString("base64"),
    };
  });

  const previewFnName = `previewRailwayDiagnosisComm${suffix}Directive`;
  exports[previewFnName] = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
    const uid = request.auth && request.auth.uid;
    if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

    const data = request.data || {};
    const 용역명 = String(data.용역명 || "").trim();
    const 발주기관명 = String(data.발주기관명 || "").trim();
    const 과업대상지 = String(data.과업대상지 || "").trim();
    const 과업기간일수 = Number(data.과업기간일수);
    if (!용역명 || !발주기관명 || !과업대상지) {
      throw new HttpsError("invalid-argument", "용역명·발주기관명·과업대상지를 모두 입력해주세요.");
    }
    if (!Number.isFinite(과업기간일수) || 과업기간일수 <= 0) {
      throw new HttpsError("invalid-argument", "과업기간(일수)을 올바르게 입력해주세요.");
    }

    const 과업기간표시 = environmentCalc.formatPeriod(과업기간일수);
    const 추가요구사항 = sanitizeExtraClauses(data.추가요구사항);
    const 문단수정 = sanitizeParagraphEdits(data.문단수정);
    const hwpxBuf = await buildRailwayDiagnosisCommDirective(variant, { 추가요구사항, 문단수정, 용역명, 발주기관명, 과업대상지, 과업기간표시, 과업기간일수 });
    return { previewText: await extractReadableText(hwpxBuf) };
  });
}

makeRailwayDiagnosisCommService("diagnosis", "Diagnosis");
makeRailwayDiagnosisCommService("performance", "Performance");

async function prepareRailwayDiagnosisCommItem(variant, rawInput) {
  const input = assertRailwayDiagnosisCommInput(rawInput, variant);
  const { criteriaRows, wageByGrade, criteriaResult, labor } = await runRailwayDiagnosisCommCalculation(variant, input);
  const GRADES = railwayDiagnosisCommCalc.GRADES;
  const factorRows = railwayDiagnosisCommFactorRows(criteriaRows, criteriaResult);
  const rows = criteriaResult.map((row, i) => ({
    업무구분: factorRows[i].업무구분,
    단위: row.단위,
    기간: labor.rows[i].기간 || 1,
    기준grades: criteriaRows[i] ? criteriaRows[i].grades : {},
    grades: row.grades,
    적용배율: row.적용배율,
    환산계수: row.환산계수,
    보정계수: row.보정계수,
    비고: row.비고,
  }));
  const unitPriceItemDefs = criteriaResult.map((row, i) => ({
    품목명: factorRows[i].업무구분,
    기간: labor.rows[i].기간 || 1,
    등급별: GRADES.filter((g) => row.grades[g] > 0).map((g) => ({ 등급: g, 인원: row.grades[g] })),
  }));
  return {
    key: `railwayDiagnosisComm${variant === "diagnosis" ? "Diagnosis" : "Performance"}`,
    label: `철도시설 정밀진단 및 성능평가(통신분야) - ${RAILWAY_DIAGNOSIS_COMM_VARIANT_LABEL[variant]}`,
    GRADES, SECTOR_COL: RAILWAY_DIAGNOSIS_COMM_SECTOR_COL, wageKeyByGrade: {}, wageByGrade,
    rows,
    사업조건: railwayDiagnosisCommConditionRows(variant, input),
    적용계수: railwayDiagnosisCommCorrectionRows(variant, input),
    unitPriceItemDefs,
    직접인건비: labor.직접인건비,
    직접경비: (input.rates && input.rates.직접경비) ?? 5000000,
    설명: `철도시설 ${RAILWAY_DIAGNOSIS_COMM_VARIANT_LABEL[variant]}(통신분야) 용역`,
    referenceImages: { basketFolder: "railwayDiagnosisComm", variant },
  };
}
async function prepareRailwayDiagnosisCommDiagnosisItem(rawInput) {
  return prepareRailwayDiagnosisCommItem("diagnosis", rawInput);
}
async function prepareRailwayDiagnosisCommPerformanceItem(rawInput) {
  return prepareRailwayDiagnosisCommItem("performance", rawInput);
}

const COMBINED_ADAPTERS = {
  environment: prepareEnvironmentItem,
  traffic: prepareTrafficItem,
  pipecleaning: preparePipeCleaningItem,
  post_eia: preparePostEiaItem,
  design_safety_review: prepareDfsItem,
  waterworks: prepareWaterworksItem,
  road: prepareRoadItem, // variant "detail"(실시설계)도 여기로 합쳐짐 — road_detail 전용 어댑터는 폐기
  landscape: prepareLandscapeItem,
  railway: prepareRailwayItem,
  railwayTrack: prepareRailwayTrackItem,
  port: preparePortItem,
  river: prepareRiverItem,
  dam: prepareDamItem,
  simpleSewage: prepareSimpleSewageItem,
  leakDetection: prepareLeakDetectionItem,
  valveInspection: prepareValveInspectionItem,
  networkMapping: prepareNetworkMappingItem,
  blockSystemPlanning: prepareBlockSystemPlanningItem,
  treatmentFacility: prepareTreatmentFacilityItem,
  sewerPipe: prepareSewerPipeItem,
  mountainHazardReview: prepareMountainHazardReviewItem,
  smartGreenIndustrialComplex: prepareSmartGreenIndustrialComplexItem,
  ruralMaintenance: prepareRuralMaintenanceItem,
  ruralRestructuringBasic: prepareRuralRestructuringBasicItem,
  ruralRestructuringImplementation: prepareRuralRestructuringImplementationItem,
  electricalEngineeringDiagnosis: prepareElectricalEngineeringDiagnosisItem,
  electricalEngineeringSystemAnalysis: prepareElectricalEngineeringSystemAnalysisItem,
  infoCommSupervisionGeneral: prepareInfoCommSupervisionGeneralItem,
  infoCommSupervisionApartment: prepareInfoCommSupervisionApartmentItem,
  railwayDiagnosisSignalDiagnosis: prepareRailwayDiagnosisSignalDiagnosisItem,
  railwayDiagnosisSignalPerformance: prepareRailwayDiagnosisSignalPerformanceItem,
  railwayDiagnosisPowerDiagnosis: prepareRailwayDiagnosisPowerDiagnosisItem,
  railwayDiagnosisPowerPerformance: prepareRailwayDiagnosisPowerPerformanceItem,
  railwayDiagnosisCommDiagnosis: prepareRailwayDiagnosisCommDiagnosisItem,
  railwayDiagnosisCommPerformance: prepareRailwayDiagnosisCommPerformanceItem,
};

async function runCombinedCalculation(selections) {
  if (!Array.isArray(selections) || !selections.length) {
    throw new HttpsError("invalid-argument", "선택된 품목이 없어요.");
  }
  if (selections.length > MAX_COMBINED_ITEMS) {
    throw new HttpsError("invalid-argument", `한 번에 최대 ${MAX_COMBINED_ITEMS}개까지만 묶을 수 있어요.`);
  }
  // 품목마다 독립적으로 Firestore를 읽고 계산하므로(서로 참조하지 않음), 순서대로 기다릴
  // 이유가 없다 — 병렬로 돌려서 3개를 묶어도 가장 느린 품목 하나만큼만 기다리면 된다
  // (2026-12-11, 코드 리뷰에서 순차 실행 비효율 지적받아 수정).
  const items = await Promise.all(
    selections.map((sel) => {
      const adapter = COMBINED_ADAPTERS[sel && sel.serviceKey];
      if (!adapter) throw new HttpsError("invalid-argument", `지원하지 않는 품목입니다: ${sel && sel.serviceKey}`);
      return adapter((sel && sel.input) || {});
    })
  );
  const 직접인건비 = items.reduce((s, it) => s + it.직접인건비, 0);
  const 직접경비 = items.reduce((s, it) => s + it.직접경비, 0);
  // 제경비율·기술료율·공제율·부가세율은 전 품목이 공통으로 쓰는 기본값을 그대로 적용한다
  // (computeStatement의 기본값 110/20/0.432/10 — 7개 바구니 전부 동일하게 호출하고 있음을
  // 확인함, 2026-12-10).
  const statement = environmentCalc.computeStatement(직접인건비, { 직접경비 });
  return { items, 직접인건비, 직접경비, statement };
}

async function buildCombinedExcel({ 용역명, 발주기관명, 과업대상지, 과업기간표시, items, statement }) {
  const ExcelJS = require("exceljs");
  const INSURANCE_SHEET = "9.엔지니어링공제비";

  const prepared = items.map((item, idx) => {
    const n = idx + 1;
    const FACTOR_SHEET = `6-${n}.환산계수(${item.label})`;
    const LABOR_SHEET = `5-${n}.투입인원수(${item.label})`;
    const 과업별시작행 = excelLib.factorSheetTaskStartRow(item.사업조건.length, item.적용계수.length);

    // 그 품목의 prepare*Item 어댑터가 환산계수·보정계수를 분리해서 줬는지로 판단한다 — 안 주는
    // 바구니(예: traffic은 공통 α×β 하나뿐, railwayDiagnosisSignal은 품셈 자체에 보정계수 개념이
    // 없음)는 예전처럼 "적용배율" 단일 칸으로 폴백한다(2027-01-02, 단일품목 쪽만 분리 표기가
    // 적용돼 있고 복합용역엔 빠져있던 것을 발견해 수정).
    const hasSplitFactors = item.rows.length > 0
      && item.rows[0].환산계수 !== undefined && item.rows[0].보정계수 !== undefined;

    const factorRows = item.rows.map((r) => {
      const entry = hasSplitFactors
        ? { 업무구분: r.업무구분, 환산계수: r.환산계수, 보정계수: r.보정계수, 비고: r.비고 }
        : { 업무구분: r.업무구분, 적용배율: r.적용배율, 비고: r.비고 };
      item.GRADES.forEach((g) => {
        entry[`기준_${g}`] = r.기준grades[g] || "";
        entry[`최종_${g}`] = r.grades[g] || "";
      });
      return entry;
    });

    // counts는 반드시 "기준grades"(배율 적용 전 원본)를 써야 한다 — r.grades는 이미 적용배율이
    // 다 곱해진 최종값이라, 아래서 적용배율을 또 곱하면 숫자가 제곱으로 틀어진다(2026-12-27
    // 발견·수정 — "복합사무" 묶음 기능 전체에 걸쳐 있던 라이브 버그).
    const laborItems = item.rows.map((r) => ({
      업무구분: r.업무구분,
      단위: r.단위,
      기간: r.기간,
      counts: r.기준grades,
    }));
    if (hasSplitFactors) {
      laborItems.forEach((li, i) => {
        li.환산계수 = excelLib.formulaCell(`'${FACTOR_SHEET}'!B${과업별시작행 + i}`, item.rows[i].환산계수);
        li.보정계수 = excelLib.formulaCell(`'${FACTOR_SHEET}'!C${과업별시작행 + i}`, item.rows[i].보정계수);
      });
    } else {
      laborItems.forEach((li, i) => {
        li.적용배율 = excelLib.formulaCell(`'${FACTOR_SHEET}'!B${과업별시작행 + i}`, item.rows[i].적용배율);
      });
    }
    const { rows: laborRows } = excelLib.buildLaborRows(
      laborItems, item.GRADES, item.wageByGrade, item.SECTOR_COL, 3, item.wageKeyByGrade || {}, { splitFactors: hasSplitFactors }
    );
    const factorColCount = hasSplitFactors ? 2 : 1;
    const moneyCol = excelLib.gradeColLetter(item.GRADES.length + 2 + factorColCount);
    const laborRange = `${moneyCol}3:${moneyCol}${2 + laborItems.length}`;

    const unitPriceItems = excelLib.buildUnitPriceItems(item.unitPriceItemDefs, item.wageByGrade, item.SECTOR_COL, 3, item.wageKeyByGrade || {});
    const directExpenseRows = buildDirectExpenseRows(item.직접경비, [
      `${item.label} 제출도서 인쇄비`, `${item.label} 홍보비`, `${item.label} 현장조사 경비`,
    ]);

    return { ...item, FACTOR_SHEET, LABOR_SHEET, factorRows, laborRows, laborRange, unitPriceItems, directExpenseRows, 과업별시작행, hasSplitFactors };
  });

  const { rates } = statement;
  const byType = Object.fromEntries(statement.rows.map((r) => [r.공종, r.금액]));
  const 직접인건비 = byType["직접인건비"];
  const 직접경비 = byType["직접경비"];
  const 제경비 = byType["제경비"];
  const 기술료 = byType["기술료"];
  const 소계 = 직접인건비 + 직접경비 + 제경비 + 기술료;
  const 손해공제비기본값 = byType["손해공제비"];
  const 합계 = 소계 + 손해공제비기본값;
  const 부가세 = byType["부가가치세"];
  const 총용역비 = statement.도급예정액;

  // "7.경비"는 품목별 3행씩 이어붙이므로, 합계행이 정확히 어느 행에 놓일지 미리 계산해둔다
  // (buildListSheet의 startRow=1 레이아웃: titleRow=1, headerRow=2, firstDataRow=3) —
  // "3.총괄"이 참조할 셀 주소를 먼저 확정해야 해서다. 실제로 시트를 만든 뒤 반환값과
  // 대조해서 어긋나면 바로 에러를 내게 해둔다(아래).
  const expenseRowsAll = prepared.flatMap((p) => p.directExpenseRows);
  const expenseLastRow = 3 + expenseRowsAll.length;

  const today = new Date();
  const 연도 = `${today.getFullYear()}년`;
  const 작성연월 = `${today.getFullYear()}년 ${today.getMonth() + 1}월`;

  const wb = new ExcelJS.Workbook();

  excelLib.buildCoverPageSheet(wb.addWorksheet("1.설계표지"), { 연도, 용역명, 발주기관명 });

  excelLib.buildSummarySheet(wb.addWorksheet("2.갑지"), {
    용역명,
    작성연월,
    사업위치: 과업대상지,
    사업개요: prepared.map((p) => `[${p.label}] ` + p.사업조건.map((c) => `${c.항목}: ${c.값}`).join(", ")),
    사업기간: 과업기간표시,
    총용역비: excelLib.formulaCell("'3.총괄'!K22", 총용역비),
    순용역비: excelLib.formulaCell("'3.총괄'!K18", 합계),
    부가가치세: excelLib.formulaCell("'3.총괄'!K20", 부가세),
    발주기관명,
  });

  const laborSumFormula = prepared.map((p) => `SUM('${p.LABOR_SHEET}'!${p.laborRange})`).join("+");

  excelLib.buildOverallSheet(wb.addWorksheet("3.총괄"), {
    용역명,
    rows: [
      { label: "1. 직접인건비", 노무비: excelLib.formulaCell(laborSumFormula, 직접인건비), 합계금액: excelLib.formulaCell("F4", 직접인건비) },
      { label: "2. 직접경비", 경비금액: excelLib.formulaCell(`'7.경비'!F${expenseLastRow}`, 직접경비), 합계금액: excelLib.formulaCell("J6", 직접경비) },
      { label: "3. 제경비", 합계금액: excelLib.formulaCell("K4*110/100", 제경비), 비고: `직접인건비×${rates.제경비율}%` },
      { label: "4. 기술료", 합계금액: excelLib.formulaCell("(K4+K8)*20/100", 기술료), 비고: `(직접인건비+제경비)×${rates.기술료율}%` },
      { label: "소   계", 합계금액: excelLib.formulaCell("SUM(K4:K10)", 소계), bold: true },
      { label: "5. 손해배상공제료", 합계금액: excelLib.formulaCell(`'${INSURANCE_SHEET}'!B5`, 손해공제비기본값), 비고: "엔지니어링공제조합 견적 반영(기본값: 소계×0.432%)" },
      { label: "6. 절   사", 합계금액: 0, 비고: "미적용(정책 미정)" },
      { label: "합   계", 합계금액: excelLib.formulaCell("SUM(K12:K16)", 합계), bold: true },
      { label: "7. 부가가치세", 합계금액: excelLib.formulaCell("K18*10/100", 부가세), 비고: `합계×${rates.부가세율}%` },
      { label: "총 용 역 비", 합계금액: excelLib.formulaCell("K18+K20", 총용역비), bold: true },
    ],
  });

  const unitPriceItemsAll = prepared.flatMap((p) => p.unitPriceItems);
  excelLib.buildUnitPriceListSheet(wb.addWorksheet("4.일위대가"), { items: unitPriceItemsAll });

  prepared.forEach((p) => {
    const laborSheet = wb.addWorksheet(p.LABOR_SHEET);
    excelLib.buildLaborEstimateSheet(laborSheet, { GRADES: p.GRADES, rows: p.laborRows, splitFactors: p.hasSplitFactors });
    if (p.referenceImages) {
      excelLib.embedReferenceImages(wb, laborSheet, {
        buffers: readCriteriaImages(p.referenceImages.basketFolder, "투입인원수_산정기준", p.referenceImages.variant),
        startCol: nextFreeCol(laborSheet), row: 0, width: 420, height: 594,
      });
    }

    const factorSheet = wb.addWorksheet(p.FACTOR_SHEET);
    const factorSheetResult = excelLib.buildFactorSheet(factorSheet, {
      사업조건: p.사업조건,
      적용계수: p.적용계수,
      과업별적용: {
        columns: [
          { key: "업무구분", type: "name", header: "업 무 구 분" },
          ...(p.hasSplitFactors
            ? [
              { key: "환산계수", type: "qty", header: "환산계수" },
              { key: "보정계수", type: "qty", header: "보정계수" },
            ]
            : [{ key: "적용배율", type: "qty", header: "적용배율" }]),
          { key: "비고", type: "note", header: "비 고", width: 28 },
          ...p.GRADES.map((g) => ({ key: `기준_${g}`, type: "qty", header: `${g}\n(기준)` })),
          ...p.GRADES.map((g) => ({ key: `최종_${g}`, type: "qty", header: `${g}\n(최종)` })),
        ],
        rows: p.factorRows,
      },
    });
    if (factorSheetResult.과업별시작행 !== p.과업별시작행) {
      throw new Error(`"${p.LABOR_SHEET}"이 참조한 행(${p.과업별시작행})과 실제 "${p.FACTOR_SHEET}" 레이아웃이 어긋났다.`);
    }
    if (p.referenceImages) {
      excelLib.embedReferenceImages(wb, factorSheet, {
        buffers: readCriteriaImages(p.referenceImages.basketFolder, "환산계수_보정계수", p.referenceImages.variant),
        startCol: nextFreeCol(factorSheet), row: 0, width: 420, height: 594,
      });
    }
  });

  const expenseLastRowActual = excelLib.buildListSheet(wb.addWorksheet("7.경비"), {
    title: "단   가   산   출   서",
    columns: [
      { key: "항목", type: "name", header: "항 목" },
      { key: "산출내역", type: "spec", header: "산 출 내 역", width: 32 },
      { key: "수량", type: "qty", header: "수 량" },
      { key: "단위", type: "unit", header: "단 위" },
      { key: "단가", type: "amount", header: "단 가" },
      { key: "금액", type: "amount", header: "금 액" },
    ],
    rows: expenseRowsAll,
    totalColumns: ["금액"],
  });
  if (expenseLastRowActual !== expenseLastRow) {
    throw new Error(`"7.경비" 합계행 추정(${expenseLastRow})과 실제(${expenseLastRowActual})가 어긋났다.`);
  }

  const wageTable = await environmentCalc.fetchWageTableRows(admin.firestore());
  const wageSheet = wb.addWorksheet("8.노임단가");
  excelLib.buildListSheet(wageSheet, {
    title: "노   임   단   가",
    columns: [
      { key: "직종명", type: "name", header: "직 종 명", width: 14 },
      ...["기계설비", "전기", "정보통신", "건설", "환경", "원자력", "기타"].map((f) => ({ key: f, type: "amount", header: f, width: 12 })),
    ],
    rows: wageTable,
    totalColumns: [],
  });
  // 표(직종명+7개 분야, H열까지) 바로 옆 I열에 붙인다 — 인쇄 영역도 이 이미지까지 포함하도록
  // L열까지 넓혀뒀다(excelReportLibrary.js의 applyCleanPrintFrame, "8.노임단가" 전용 여유 4칸
  // 참고, 2027-01-02 사용자 보고).
  excelLib.embedReferenceImage(wb, wageSheet, { buffer: readWageNoticeImage(), col: 8, row: 0, width: 480, height: 679 });

  excelLib.buildEngineeringInsuranceSheet(wb.addWorksheet(INSURANCE_SHEET), { 견적액: 손해공제비기본값 });

  wb.eachSheet((ws) => excelLib.applyCleanPrintFrame(ws));

  return Buffer.from(await wb.xlsx.writeBuffer());
}

// 과업지시서는 품목별 템플릿을 억지로 합치지 않는다(문단서식 id가 템플릿마다 달라 XML
// 수준에서 섞으면 쉽게 깨진다) — 대신 공통 틀 템플릿 하나를 재사용한다. 세부 과업범위는
// 엑셀(산출내역서) 쪽 5-N/6-N 탭에서 이미 확인 가능하다.
// 2027-01-01 품목 요약 목록("4-1.세부 과업추진내용")을 Ⅱ절 "과업범위" 뒤에 꽂던 기존 기능을
// 삭제 — 원래 "과업범위"와는 무관하게 고정 앵커가 깨질 때마다 편의상 옮겨붙던 자리였을 뿐이고
// (2026-12-10 도입 당시엔 "Ⅱ절 과업기간 문단 뒤"였다가 2026-12-28 서식통일 때 "과업범위" 뒤로
// 이동), Ⅰ절 "4.과업내용" 자동채움 기능이 생기면서 완전히 같은 정보가 중복으로 나오게 돼 불필요해짐
// (사용자 지시). 환경영향평가 템플릿을 임시 공통 틀로 재사용하던 것을, 사용자가 한글로 새로 만든
// 전용 범용 템플릿(combined/templates/directive.hwpx)으로 교체 — Ⅰ절 과업목적·과업내용·Ⅱ절
// 일반사항이 처음부터 분야명 없는 중립 문구로 작성돼 있다. 페이지 여백이 달라 usable width도
// 별도 상수(COMBINED_USABLE_WIDTH)로 분리했고, 한글 저장 과정에서 borderFill id=5(채움색)가
// 사라지고 id=4(빈칸)도 다른 서식으로 바뀌는 동일 버그가 또 발생해 id=5/6으로 새로 복구했다.
const COMBINED_USABLE_WIDTH = 43200;

// 품목별 "진짜" 예정공정표 중구분 — 단일 품목 예정공정표가 이미 쓰고 있는 상수를 "값 복사"가
// 아니라 "참조"로 그대로 매핑해둔다(2027-01-02). 그래서 원본 상수가 나중에 바뀌면 여기도 자동
// 으로 따라가고, "따로 노는 사본" 문제가 없다. COMBINED_ADAPTERS 키 기준 — 여기 없는 바구니
// (variant별 객체/함수로 구조가 달라 한 번에 못 끌어오는 것들: landscape, simpleSewage,
// treatmentFacility, sewerPipe, ruralRestructuring 2종, electricalEngineering 2종,
// railwayDiagnosis 6종)는 buildCombinedDirective에서 기존처럼 공용 4단계로 대체된다.
const COMBINED_SCHEDULE_PROFILES = {
  environment: { categories: ENVIRONMENT_SCHEDULE_CATEGORIES, weights: ENVIRONMENT_SCHEDULE_WEIGHTS },
  traffic: { categories: TRAFFIC_SCHEDULE_CATEGORIES, weights: TRAFFIC_SCHEDULE_WEIGHTS },
  pipecleaning: { categories: PIPECLEANING_SCHEDULE_CATEGORIES, weights: PIPECLEANING_SCHEDULE_WEIGHTS },
  post_eia: { categories: POST_EIA_SCHEDULE_CATEGORIES, weights: POST_EIA_SCHEDULE_WEIGHTS },
  design_safety_review: { categories: DFS_SCHEDULE_CATEGORIES, weights: DFS_SCHEDULE_WEIGHTS },
  waterworks: { categories: WATERWORKS_SCHEDULE_CATEGORIES, weights: WATERWORKS_SCHEDULE_WEIGHTS },
  road: { categories: ROAD_SCHEDULE_CATEGORIES, weights: ROAD_SCHEDULE_WEIGHTS },
  railway: { categories: RAILWAY_SCHEDULE_CATEGORIES, weights: RAILWAY_SCHEDULE_WEIGHTS },
  railwayTrack: { categories: RAILWAY_TRACK_SCHEDULE_CATEGORIES, weights: RAILWAY_TRACK_SCHEDULE_WEIGHTS },
  port: { categories: PORT_SCHEDULE_CATEGORIES, weights: PORT_SCHEDULE_WEIGHTS },
  river: { categories: RIVER_SCHEDULE_CATEGORIES, weights: RIVER_SCHEDULE_WEIGHTS },
  dam: { categories: DAM_SCHEDULE_CATEGORIES, weights: DAM_SCHEDULE_WEIGHTS },
  leakDetection: { categories: LEAK_DETECTION_SCHEDULE_CATEGORIES, weights: LEAK_DETECTION_SCHEDULE_WEIGHTS },
  valveInspection: { categories: VALVE_INSPECTION_SCHEDULE_CATEGORIES, weights: VALVE_INSPECTION_SCHEDULE_WEIGHTS },
  networkMapping: { categories: NETWORK_MAPPING_SCHEDULE_CATEGORIES, weights: NETWORK_MAPPING_SCHEDULE_WEIGHTS },
  blockSystemPlanning: { categories: BLOCK_SYSTEM_PLANNING_SCHEDULE_CATEGORIES, weights: BLOCK_SYSTEM_PLANNING_SCHEDULE_WEIGHTS },
  mountainHazardReview: { categories: MOUNTAIN_HAZARD_REVIEW_SCHEDULE_CATEGORIES, weights: MOUNTAIN_HAZARD_REVIEW_SCHEDULE_WEIGHTS },
  smartGreenIndustrialComplex: { categories: SMART_GREEN_INDUSTRIAL_COMPLEX_SCHEDULE_CATEGORIES, weights: SMART_GREEN_INDUSTRIAL_COMPLEX_SCHEDULE_WEIGHTS },
  ruralMaintenance: { categories: RURAL_MAINTENANCE_SCHEDULE_CATEGORIES, weights: RURAL_MAINTENANCE_SCHEDULE_WEIGHTS },
  infoCommSupervisionGeneral: { categories: INFO_COMM_SUPERVISION_SCHEDULE_CATEGORIES, weights: INFO_COMM_SUPERVISION_SCHEDULE_WEIGHTS },
  infoCommSupervisionApartment: { categories: INFO_COMM_SUPERVISION_SCHEDULE_CATEGORIES, weights: INFO_COMM_SUPERVISION_SCHEDULE_WEIGHTS },
};

async function buildCombinedDirective({ 용역명, 발주기관명, 과업대상지, 과업기간표시, 과업기간일수, items }) {
  const templatePath = path.join(__dirname, "serviceBlueprint", "combined", "templates", "directive.hwpx");
  const zip = await JSZip.loadAsync(fs.readFileSync(templatePath));
  const sectionNames = Object.keys(zip.files).filter((n) => /^Contents\/section\d+\.xml$/i.test(n));

  // AI/코드가 새로 삽입하는 모든 문단의 서식 번호는 하드코딩하지 않고, 템플릿 자신의 안정적인
  // 문단에서 그때그때 읽어온다(2027-01-02) — "과업기간" 선언 문단(항상 존재, 절대 안 건드림)을
  // 본문 서식 기준으로, "Ⅲ." 제목 문단을 소제목 서식 기준으로 삼는다. 번호를 고정해두면 템플릿이
  // 바뀔 때마다 조용히 다른 서식(엉뚱한 글꼴·크기, 자동 글머리표가 붙은 문단 등)으로 깨진다 —
  // 실제로 사용자가 만든 새 템플릿에서 "9"/"8"/"34"/"35" 번호가 전혀 다른 뜻으로 바뀌어 있었다.
  const firstSectionXml = await zip.file(sectionNames[0]).async("string");
  const firstSectionParagraphs = extractEditableParagraphs(firstSectionXml, { minLength: 0 });
  const styleFromParagraph = (p, fallback) => (p
    ? {
      paraPrIDRef: (p.xml.match(/paraPrIDRef="(\d+)"/) || [, fallback.paraPrIDRef])[1],
      styleIDRef: (p.xml.match(/styleIDRef="(\d+)"/) || [, fallback.styleIDRef])[1],
      charPrIDRef: (p.xml.match(/charPrIDRef="(\d+)"/) || [, fallback.charPrIDRef])[1],
    }
    : fallback);
  const periodAnchor = findParagraphContaining(firstSectionXml, "{{과업기간}}");
  const bodyStyle = styleFromParagraph(periodAnchor, { paraPrIDRef: "9", styleIDRef: "8", charPrIDRef: "35" });
  const detailHeadingAnchor = findLastParagraphMatching(firstSectionParagraphs, /^Ⅲ[.\s]/);
  const headingStyle = styleFromParagraph(detailHeadingAnchor, { paraPrIDRef: "9", styleIDRef: "8", charPrIDRef: "34" });
  const guidelineHeadingAnchor = findLastParagraphMatching(firstSectionParagraphs, /과업시\s*일반사항/);
  const guidelineNumPrefix = (guidelineHeadingAnchor && guidelineHeadingAnchor.text.match(/^\s*(\d+)\./) || [, "2"])[1];

  const today = new Date().toISOString().slice(0, 10);
  const valueByToken = {
    "용역명": 용역명,
    "날짜": today,
    "발주기관명": 발주기관명,
    "과업대상지": 과업대상지,
    "면적": "붙임 산출내역서 참조",
    "과업기간": 과업기간표시,
  };

  // Ⅲ절(세부과업지시서)·Ⅳ절(예정공정표)은 "사용자가 고른 1/2/3번" 순서를 그대로 번호로 써야
  // 하므로 items(선택 순서) 그대로 쓴다.
  const detailExtractions = await Promise.all(
    items.map((it) => extractItemDetailSection(
      resolveItemDirectiveTemplatePath(it.referenceImages.basketFolder, it.referenceImages.variant)
    ))
  );
  const detailSectionXml = buildCombinedDetailSectionXml(items, detailExtractions, bodyStyle, headingStyle);

  // Ⅰ절 "3.과업목적"도 같은 순서로 품목 원본을 뽑아 AI로 5줄 이내 병합(근거 법령·조항은 전부
  // 보존) — 실패하면 null이 와서 품목별로 그대로 나열하는 결정론적 대체본을 쓴다(사용자 지시,
  // 2027-01-01).
  const purposeExtractions = await Promise.all(
    items.map((it) => extractItemPurposeText(
      resolveItemDirectiveTemplatePath(it.referenceImages.basketFolder, it.referenceImages.variant)
    ))
  );
  const mergedPurpose = await mergeCombinedPurpose(items, purposeExtractions);
  const purposeLines = mergedPurpose || items.map((it, i) => `【${it.label}】 ${purposeExtractions[i] || it.설명 || ""}`);
  const purposeBodyXml = buildCombinedPurposeBodyXml(purposeLines, bodyStyle);

  // "N. 과업시 일반사항"부터 Ⅱ절 끝까지(일반지침·세부지침·보험가입·안전관리·환경관리·민원관리·
  // 하도급관리·품질관리·저작권및보안)도 같은 순서로 품목 원본을 뽑아 AI로 한 번에 병합 — 실패하면
  // null이 와서 품목별로 그대로 나열하는 결정론적 대체본을 쓴다(사용자 확인 절차 없음, 2026-12-30;
  // Ⅱ절 전체로 범위 확대는 2026-12-31).
  const guidelineExtractions = await Promise.all(
    items.map((it) => extractItemGeneralGuideline(
      resolveItemDirectiveTemplatePath(it.referenceImages.basketFolder, it.referenceImages.variant)
    ))
  );
  const mergedGuideline = await mergeCombinedGuidelines(items, guidelineExtractions);
  const guidelineLines = mergedGuideline || items.flatMap((it, i) => {
    const texts = guidelineExtractions[i];
    return texts && texts.length ? [`【${it.label}】`, ...texts] : [`【${it.label}】 ${it.설명 || ""}`];
  });
  const guidelineBodyXml = buildCombinedGuidelineBodyXml(guidelineLines, bodyStyle, guidelineNumPrefix);

  let scheduleTableXml = "";
  if (Number.isFinite(과업기간일수) && 과업기간일수 > 0) {
    ({ xml: scheduleTableXml } = scheduleTableLib.buildMultiScheduleTableXml({
      groups: items.map((it) => {
        const profile = COMBINED_SCHEDULE_PROFILES[it.key];
        return {
          label: it.label,
          categories: profile ? profile.categories : COMBINED_SCHEDULE_CATEGORIES,
          weights: profile ? profile.weights : COMBINED_SCHEDULE_WEIGHTS,
        };
      }),
      totalDays: 과업기간일수,
      usableWidth: COMBINED_USABLE_WIDTH,
      labelWidth: 15000, // 품목 이름을 첫 줄 라벨에 같이 적다 보니 기존 기본값(9000)보다 넓혀야 함.
      // combined 전용 템플릿 한글 수동편집으로 id=5(채움색)가 사라지고 id=4(빈칸)도 다른 서식으로
      // 바뀌어, 기존 id=4/5 정의를 5/6으로 새로 추가해 복구했다(기존 id=4는 건드리지 않음).
      emptyBorderFillIDRef: "5",
      filledBorderFillIDRef: "6",
      tblBorderFillIDRef: "5",
    }));
  }

  for (const name of sectionNames) {
    let xml = await zip.file(name).async("string");
    const overviewAnchor = findParagraphContaining(xml, "{{면적}}");
    xml = insertAfterParagraphContaining(xml, "{{면적}}", buildCombinedOverviewXml(overviewAnchor, items));
    xml = replaceCombinedPurposeSection(xml, purposeBodyXml);
    xml = replaceCombinedContentSection(xml, items);
    xml = replaceCombinedGuidelineSection(xml, guidelineBodyXml);
    xml = replaceCombinedDetailSection(xml, detailSectionXml);
    xml = insertAfterParagraphText(xml, "Ⅳ. 예정공정표", scheduleTableXml, { last: true });
    xml = xml.replace(/\{\{([^}]+)\}\}/g, (m, token) => {
      const value = valueByToken[token.trim()];
      return value != null ? escapeXml(value) : m;
    });
    zip.file(name, xml);
  }

  return zip.generateAsync({ type: "nodebuffer" });
}

exports.__tempTest_extractItemGeneralGuideline = extractItemGeneralGuideline;
exports.__tempTest_resolveItemDirectiveTemplatePath = resolveItemDirectiveTemplatePath;
exports.__tempTest_mergeCombinedGuidelines = mergeCombinedGuidelines;
exports.__tempTest_buildCombinedGuidelineBodyXml = buildCombinedGuidelineBodyXml;
exports.__tempTest_replaceCombinedGuidelineSection = replaceCombinedGuidelineSection;
exports.__tempTest_extractItemPurposeText = extractItemPurposeText;
exports.__tempTest_mergeCombinedPurpose = mergeCombinedPurpose;
exports.__tempTest_buildCombinedPurposeBodyXml = buildCombinedPurposeBodyXml;
exports.__tempTest_replaceCombinedPurposeSection = replaceCombinedPurposeSection;
exports.__tempTest_replaceCombinedContentSection = replaceCombinedContentSection;
exports.__tempTest_buildCombinedOverviewXml = buildCombinedOverviewXml;
exports.__tempTest_extractItemDetailSection = extractItemDetailSection;
exports.__tempTest_buildCombinedDetailSectionXml = buildCombinedDetailSectionXml;
exports.__tempTest_replaceCombinedDetailSection = replaceCombinedDetailSection;
exports.__tempTest_findParagraphContaining = findParagraphContaining;
exports.__tempTest_insertAfterParagraphContaining = insertAfterParagraphContaining;
exports.__tempTest_insertAfterParagraphText = insertAfterParagraphText;
exports.__tempTest_COMBINED_SCHEDULE_CATEGORIES = COMBINED_SCHEDULE_CATEGORIES;
exports.__tempTest_COMBINED_SCHEDULE_WEIGHTS = COMBINED_SCHEDULE_WEIGHTS;

exports.calculateCombinedFee = onCall({ memory: "256MiB", timeoutSeconds: 30 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const selections = Array.isArray(request.data && request.data.selections) ? request.data.selections : [];
  const { items, 직접인건비, statement } = await runCombinedCalculation(selections);

  return {
    items: items.map((it) => ({ key: it.key, label: it.label, 직접인건비: it.직접인건비 })),
    직접인건비,
    statement,
  };
});

// AI 병합(mergeCombinedGuidelines) 호출이 추가돼 ONEPORT_API_KEY 시크릿과 약간의 타임아웃
// 여유(60s→90s)가 필요해졌다(2026-12-30) — 실패해도 결정론적 나열로 대체되니 생성 자체는 안 막힘.
// Ⅱ절 전체로 병합 범위가 넓어져 AI에 보내는 원문 분량이 늘어서 90s→120s로 한 번 더 늘림(2026-12-31).
exports.generateCombinedDocuments = onCall({ secrets: [ONEPORT_API_KEY], memory: "512MiB", timeoutSeconds: 120 }, async (request) => {
  const uid = request.auth && request.auth.uid;
  if (!uid) throw new HttpsError("unauthenticated", "로그인이 필요합니다.");

  const data = request.data || {};
  const 용역명 = String(data.용역명 || "").trim();
  const 발주기관명 = String(data.발주기관명 || "").trim();
  const 과업대상지 = String(data.과업대상지 || "").trim();
  const 과업기간일수 = Number(data.과업기간일수);
  if (!용역명 || !발주기관명 || !과업대상지) {
    throw new HttpsError("invalid-argument", "용역명·발주기관명·과업대상지를 모두 입력해주세요.");
  }
  if (!Number.isFinite(과업기간일수) || 과업기간일수 <= 0) {
    throw new HttpsError("invalid-argument", "과업기간(일수)을 올바르게 입력해주세요.");
  }

  const selections = Array.isArray(data.selections) ? data.selections : [];
  const { items, statement } = await runCombinedCalculation(selections);
  await consumeGeneration(uid);
  const 과업기간표시 = environmentCalc.formatPeriod(과업기간일수);

  const [xlsxBuf, hwpxBuf] = await Promise.all([
    buildCombinedExcel({ 용역명, 발주기관명, 과업대상지, 과업기간표시, items, statement }),
    buildCombinedDirective({ 용역명, 발주기관명, 과업대상지, 과업기간표시, 과업기간일수, items }),
  ]);

  return {
    fileBaseName: 용역명,
    도급예정액: statement.도급예정액,
    statement,
    xlsxBase64: xlsxBuf.toString("base64"),
    hwpxBase64: hwpxBuf.toString("base64"),
  };
});



// 1회성 관리자 시딩 함수(applyDefinitionFields)는 Firestore 업데이트 완료 후 제거함(기존 관례와
// 동일) — 2026-12-12, 전 바구니(교통영향평가 제외 — 업무정의 원본 자료 부재) criteria 문서에
// `정의` 필드 562건 병합(update) 완료. 상세 수치는 "용역청사진 통합 메모.md" §28 참고.

// 1회성 시딩 함수(seedNewBasketsDec16)는 Firestore 업로드 완료 후 제거함(기존 관례와 동일) —
// 2026-12-16, 철도(노반)/철도궤도/항만/하천/댐 5개 군 24개 컬렉션(19개 criteria + 철도 reduction
// 5개) 755건 업로드 완료. 상세 수치는 "용역청사진 통합 메모.md" §39 참고.

// 1회성 시딩 함수(seedNewBasketsDec19)는 Firestore 업로드 완료 후 제거함(기존 관례와 동일) —
// 2026-12-19, 신규 7개 바구니(간이공공하수처리시설/상수도관망관리 4종/하수도설계 2종) 13개
// criteria 컬렉션(20+29+32+19+20+8+24+22+32+37+21+30+33=327건) 업로드 완료.

// 1회성 시딩 함수(seedNewBasketsDec25)는 Firestore 업로드 완료 후 제거함(기존 관례와 동일) —
// 2026-12-25, 신규 3개 바구니(농촌공간 재구조화및재생 기본/시행계획, 농촌공간정비사업,
// 산지관리-재해위험성검토) 4개 criteria 컬렉션(6+37+28+26=97건) 업로드 완료.

// 1회성 노임단가 갱신 함수(updateWageRatesDec25)는 Firestore 반영 완료 후 제거함(기존 관례와
// 동일) — 한국엔지니어링협회 "2026 엔지니어링업체 임금실태조사 결과 공표"(정책·기획팀-307호,
// 2026.12.7), 2027.1.1부터 적용되는 단가로 8개 등급 전면 교체(2026-12-25).

// 1회성 시딩 함수(seedNewBasketsDec26)는 Firestore 업로드 완료 후 제거함(기존 관례와 동일) —
// 2026-12-26, 신규 6개 바구니(64~70번, 67번 제외) 11개 criteria 컬렉션
// (22+69+11+15+30+22+7+297+7+24+7=511건) 업로드 완료.






