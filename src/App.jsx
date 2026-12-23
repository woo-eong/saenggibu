import React, { useMemo, useState } from "react";
import * as XLSX from "xlsx";
import {
  Upload,
  Download,
  AlertTriangle,
  CheckCircle2,
  Search,
  RotateCcw,
  ChevronDown,
  ChevronRight,
  ShieldCheck,
  FileSpreadsheet,
  Copy,
  Check,
  Info,
} from "lucide-react";

const SUBJECT_NAMES = [
  "국어",
  "수학",
  "사회",
  "과학",
  "도덕",
  "실과",
  "음악",
  "미술",
  "체육",
  "영어",
];

const RULES = {
  attendanceDays: 191,
  allowedDotPhrases: [
    "자율·자치/동아리/진로활동",
    "자율·자치",
    "3·1",
    "4·19",
    "5·18",
    "6·25",
    "8·15",
  ],
  allowedCenters: ["발명교육센터", "영재교육원"],
  allowedEnglishTerms: ["AI", "K-POP", "STEM", "SDGs", "LED", "PC", "MBTI"],
  replacements: [
    { find: "아주 체험의 날", replace: "교내 체험학습 또는 체험학습", level: "error" },
    { find: "아주체험의날", replace: "교내 체험학습 또는 체험학습", level: "error" },
    { find: "체험의 날", replace: "교내 체험학습 또는 체험학습", level: "error" },
    { find: "아주한마음운동회", replace: "가을 운동회", level: "error" },
    { find: "아주 한마음 운동회", replace: "가을 운동회", level: "error" },
    { find: "책마루 전시회", replace: "책 축제 또는 책 전시회", level: "error" },
    { find: "책마루", replace: "책 축제 또는 책 전시회", level: "error" },
    { find: "서울 온 가족 북웨이브 100일 챌린지", replace: "독서 챌린지 또는 교내 독서 활동", level: "error" },
    { find: "서울 북 웨이브 100일 챌린지", replace: "독서 챌린지 또는 교내 독서 활동", level: "error" },
    { find: "서울북웨이브 100일 챌린지", replace: "독서 챌린지 또는 교내 독서 활동", level: "error" },
    { find: "북웨이브 100일 챌린지", replace: "독서 챌린지 또는 교내 독서 활동", level: "error" },
    { find: "북 웨이브 100일 챌린지", replace: "독서 챌린지 또는 교내 독서 활동", level: "error" },
    { find: "서울 북 웨이브", replace: "독서 챌린지 또는 교내 독서 활동", level: "error" },
    { find: "서울북웨이브", replace: "독서 챌린지 또는 교내 독서 활동", level: "error" },
    { find: "북 웨이브", replace: "독서 챌린지 또는 교내 독서 활동", level: "error" },
    { find: "북웨이브", replace: "독서 챌린지 또는 교내 독서 활동", level: "error" },
    { find: "100일 챌린지", replace: "독서 챌린지 또는 꾸준한 독서 활동", level: "error" },
    { find: "얼티밋 프리스비", replace: "플라잉디스크 또는 원반 던지기 경기", level: "error" },
    { find: "프리스비", replace: "플라잉디스크 또는 원반", level: "error" },
    { find: "핑거코딩블록", replace: "블록형 코딩 교구", level: "error" },
    { find: "핑거 코딩 블록", replace: "블록형 코딩 교구", level: "error" },
    { find: "핑거코딩", replace: "블록형 코딩 교구", level: "error" },
    { find: "터틀봇", replace: "바퀴형 코딩 로봇 또는 자율주행 로봇 교구", level: "error" },
    { find: "한컴 타자", replace: "타자 연습 프로그램 또는 타자 연습", level: "error" },
    { find: "한컴타자", replace: "타자 연습 프로그램 또는 타자 연습", level: "error" },
    { find: "커리어넷", replace: "진로 정보 사이트", level: "error" },
    { find: "롯데월드", replace: "기관/업체명 삭제 또는 순화", level: "error" },
    { find: "스크래치", replace: "블록형 코딩 도구", level: "error" },
    { find: "엔트리", replace: "블록형 코딩 도구", level: "error" },
    { find: "유튜브", replace: "동영상 플랫폼", level: "error" },
    { find: "구글", replace: "포털사이트/검색엔진", level: "error" },
    { find: "네이버", replace: "포털사이트", level: "error" },
    { find: "캔바", replace: "디자인 제작 플랫폼", level: "error" },
    { find: "미리캔버스", replace: "디자인 제작 플랫폼", level: "error" },
    { find: "망고보드", replace: "디자인 제작 플랫폼", level: "error" },
    { find: "패들렛", replace: "온라인 협업 도구", level: "error" },
    { find: "노션", replace: "온라인 협업 도구", level: "error" },
    { find: "퀴즈렛", replace: "학습 도구", level: "error" },
    { find: "카훗", replace: "학습 도구", level: "error" },
    { find: "띵커벨", replace: "학습 도구", level: "error" },
    { find: "클래스팅", replace: "학급 소통 플랫폼", level: "error" },
    { find: "위두랑", replace: "학급 소통 플랫폼", level: "error" },
    { find: "챗GPT", replace: "인공지능 도구", level: "error" },
    { find: "코파일럿", replace: "인공지능 도구", level: "error" },
    { find: "GPT", replace: "인공지능 도구", level: "error" },
    { find: "카카오톡", replace: "메신저 서비스", level: "error" },
    { find: "아이패드", replace: "태블릿PC", level: "error" },
    { find: "MBTI", replace: "성격유형 검사", level: "error" },
  ],
  typoRules: [
    { find: "가을운동회", replace: "가을 운동회", level: "warn" },
    { find: "성실히함", replace: "성실히 함", level: "error" },
    { find: "비른 자세", replace: "바른 자세", level: "error" },
    { find: "비른자세", replace: "바른 자세", level: "error" },
    { find: "바른자세", replace: "바른 자세", level: "warn" },
    { find: "되엇", replace: "되었", level: "error" },
    { find: "햇다", replace: "했다", level: "error" },
    { find: "헀다", replace: "했다", level: "error" },
    { find: "어떻해", replace: "어떻게", level: "error" },
    { find: "금새", replace: "금세", level: "warn" },
    { find: "몇일", replace: "며칠", level: "warn" },
    { find: "문안하다", replace: "무난하다", level: "warn" },
    { find: "역활", replace: "역할", level: "error" },
    { find: "의사소통능력", replace: "의사소통 능력", level: "warn" },
    { find: "협동학습", replace: "협동 학습", level: "warn" },
  ],
  realPeople: [
    "선동열",
    "이승엽",
    "최중락",
    "배준서",
    "김나래",
    "장기려",
    "김도영",
    "하인리히 쿠비스",
    "서재필",
  ],
};

// 음절·어미 탈락 필수 수정 규칙 (모두 error)
const ENDING_TYPO_RULES = [
  { pattern: /(?:^|[\s|("‘“])있으므(?=$|[\s|.,!?)"’”])/g, find: "있으므", replace: "있으므로", level: "error" },
  { pattern: /(?:^|[\s|("‘“])함으(?=$|[\s|.,!?)"’”])/g, find: "함으", replace: "하므로", level: "error" },
  { pattern: /(?:^|[\s|("‘“])됨으(?=$|[\s|.,!?)"’”])/g, find: "됨으", replace: "되므로", level: "error" },
  { pattern: /(?:^|[\s|("‘“])왔으므(?=$|[\s|.,!?)"’”])/g, find: "왔으므", replace: "왔으므로", level: "error" },
  { pattern: /(?:^|[\s|("‘“])했으므(?=$|[\s|.,!?)"’”])/g, find: "했으므", replace: "했으므로", level: "error" },
  { pattern: /(?:^|[\s|("‘“])갔으므(?=$|[\s|.,!?)"’”])/g, find: "갔으므", replace: "갔으므로", level: "error" },
  { pattern: /(?:^|[\s|("‘“])없으므(?=$|[\s|.,!?)"’”])/g, find: "없으므", replace: "없으므로", level: "error" },
  { pattern: /(?:^|[\s|("‘“])같으므(?=$|[\s|.,!?)"’”])/g, find: "같으므", replace: "같으므로", level: "error" },
  { pattern: /(?:^|[\s|("‘“])해할(?=$|[\s|.,!?)"’”])/g, find: "해할", replace: "해야 할", level: "error" },
  { pattern: /파하(?=[고며는던지])/g, find: "파하", replace: "파악하", level: "error" },
];

// 화상회의 도구 '줌' 전용 탐지
const ZOOM_PLATFORM_REGEX =
  /(?:줌(?!\.)\s*(?:으로(?!써)|에서|을|를|과|와|에|도|만|까지|부터|수업|회의|화상|링크|화면|미팅|앱|플랫폼|접속|참여|원격|온라인|\(\s*zoom\s*\))|zoom(?:\s*으로|\s*수업|\s*회의|\s*화상)?)/gi;

const CLAUSE_COMMA_REGEX =
  /([가-힣]+(?:하고|하며|하면서|고|며|지만|으나|되|하여|해서|로서|으로써|통해|따라|위해|므로|등으로))\s*,/g;

const LIST_ONLY_PHRASES = new Set([
  "이상",
  "이하",
  "초과",
  "미만",
  "올림",
  "버림",
  "반올림",
  "순차",
  "반복",
  "조건",
  "지각",
  "조퇴",
  "결과",
]);

const SECTION_BADGE_INLINE = {
  교발: { backgroundColor: "#2563eb", color: "#ffffff" },
  창체: { backgroundColor: "#059669", color: "#ffffff" },
  행발: { backgroundColor: "#7c3aed", color: "#ffffff" },
  출결: { backgroundColor: "#ea580c", color: "#ffffff" },
  영어: { backgroundColor: "#0284c7", color: "#ffffff" },
  과학: { backgroundColor: "#0d9488", color: "#ffffff" },
  실과: { backgroundColor: "#d97706", color: "#ffffff" },
  도덕: { backgroundColor: "#6366f1", color: "#ffffff" },
  기타: { backgroundColor: "#475569", color: "#ffffff" },
};

const SAMPLE_PAGES = [
  {
    page: "1(샘플)·2행",
    studentLabel: "18번 홍길동",
    hasCreativeHeader: true,
    isSubjectReport: false,
    rawCellText:
      "[교발] 국어: 조언하는 말을 하는 방법과 상황에 맞게 대응하며 대화하는 방법을 정확히 이해하고, 친구의 고민을 끝까지 경청함.전지의 (+)극과 (-)극을 구분함,체계적으로 분석함. 비른 자세로 발표함. | [창체] (쑥쑥 줄넘기반  : 방과후학교스포츠클럽) | [창체] 1학기 학급회장(2026.03.02.~2026.08.20.)으로 선출됨. | [창체] 2학기 학급회장(2026. 08.21.-2027.02.28.)으로 활동함. | [창체] 서울 온 가족 북웨이브 100일 챌린지에 참여함. | [창체] 핑거코딩블록으로 활동함. | [행발] 솔직하게 솔직하게 표현함. 활동기간(2026.12.01.-2026.1.29.) 기재.",
    text: "[교발] 국어: 조언하는 말을 하는 방법과 상황에 맞게 대응하며 대화하는 방법을 정확히 이해하고, 친구의 고민을 끝까지 경청함.전지의 (+)극과 (-)극을 구분함,체계적으로 분석함. 비른 자세로 발표함. | [창체] (쑥쑥 줄넘기반 : 방과후학교스포츠클럽) | [창체] 1학기 학급회장(2026.03.02.~2026.08.20.)으로 선출됨. | [창체] 2학기 학급회장(2026. 08.21.-2027.02.28.)으로 활동함. | [창체] 서울 온 가족 북웨이브 100일 챌린지에 참여함. | [창체] 핑거코딩블록으로 활동함. | [행발] 솔직하게 솔직하게 표현함. 활동기간(2026.12.01.-2026.1.29.) 기재.",
  },
];

function detectSectionTag(headerText = "", cellText = "") {
  const h = String(headerText || "").replace(/\s+/g, " ");
  const c = String(cellText || "").replace(/\s+/g, " ");

  if (/행동특성|종합의견|행발/.test(h)) return "행발";
  if (/창의적\s*체험활동|자율·자치|동아리|진로활동|스포츠클럽|봉사활동|창체/.test(h)) {
    return "창체";
  }
  if (/교과학습|세부능력|특기사항|교발/.test(h)) return "교발";
  if (/출결|수업\s*일수|출석\s*일수|결석|지각|조퇴/.test(h)) return "출결";

  if (/국어:|수학:|사회:|과학:|도덕:|실과:|음악:|미술:|체육:|영어:/.test(c)) return "교발";
  if (/행동특성|종합의견/.test(c)) return "행발";
  if (/창의적\s*체험활동|자율·자치|방과후학교스포츠클럽|스포츠클럽/.test(c)) return "창체";
  if (/(?:수업|출석)\s*일수\s*\d+\s*일/.test(c) && c.length < 40) return "출결";
  return "기타";
}

function findSectionAtIndex(text, idx) {
  const prefix = text.slice(0, Math.max(0, idx + 1));
  const matches = [
    ...prefix.matchAll(
      /\[(교발|창체|행발|출결|영어|과학|실과|도덕|국어|수학|사회|음악|미술|체육|기타)\]/g
    ),
  ];
  if (matches.length > 0) return matches[matches.length - 1][1];
  return detectSectionTag("", prefix.slice(-120));
}

function findSubjectAtIndex(text, idx) {
  const prefix = String(text || "").slice(0, Math.max(0, idx + 1));
  const matches = [
    ...prefix.matchAll(
      /(?:^|[\s|\[])(국어|수학|사회|과학|도덕|실과|음악|미술|체육|영어)\s*[:：]/g
    ),
  ];
  if (matches.length > 0) return matches[matches.length - 1][1];
  return "";
}

function normalizeCommaSpacing(text) {
  return text.replace(/\s*,\s*/g, ", ").replace(/\s+/g, " ").trim();
}

function stripWatermark(text) {
  return text
    .replace(/서울아주초등학교\/[^\s]+(?:\s+[^\s/]+)*/g, "")
    .replace(/\d{1,3}\.\d{1,3}\.\*+\.\d{1,3}/g, "")
    .replace(/\d{4}[-./]\d{1,2}[-./]\d{1,2}\s+\d{1,2}:\d{2}/g, "")
    .replace(/\b\d+\s*\/\s*\d+\b/g, "");
}

function stripAllowedDotPhrases(text) {
  return RULES.allowedDotPhrases.reduce((acc, phrase) => acc.split(phrase).join(" "), text);
}

function isSimpleListSentence(sentence) {
  const parts = sentence
    .split(",")
    .map((p) =>
      p
        .replace(/(의\s*뜻.*|을\s*설명.*|을\s*구분.*|을\s*파악.*|등.*|함\.?)$/g, "")
        .trim()
    )
    .filter(Boolean);
  if (parts.length < 2) return false;
  return parts.every((p) => LIST_ONLY_PHRASES.has(p) || p.length <= 4);
}

function renderHighlightedContext(ctx) {
  const parts = String(ctx || "").split(/(\[공백\s*\d+칸\]|\[공백\s*누락\])/g);
  return parts.map((part, idx) => {
    if (/^\[공백\s*(?:\d+칸|누락)\]$/.test(part)) {
      return (
        <mark
          key={idx}
          className="mx-0.5 rounded px-1 py-0.5 font-bold"
          style={{
            backgroundColor: "#fecdd3",
            color: "#881337",
            border: "1px solid #fb7185",
          }}
        >
          {part}
        </mark>
      );
    }
    return <React.Fragment key={idx}>{part}</React.Fragment>;
  });
}

// 엑셀에서 날짜가 2027.02.12.처럼 일자 열/줄바꿈으로 잘려 들어오는 현상 보정
function normalizeSplitDatesInText(text) {
  return String(text || "").replace(
    /(\b202\d\.\d{2}\.)\s*\|\s*\[[^\]]+\]\s*(\d{1,2}\.)/g,
    "$1$2"
  );
}

async function extractSpreadsheetPages(file) {
  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, { type: "array" });
  const units = [];
  let detectedMode = "종합일람표";

  wb.SheetNames.forEach((sheetName, sheetIdx) => {
    const rows = XLSX.utils.sheet_to_json(wb.Sheets[sheetName], { header: 1, defval: "" });
    if (!rows.length) return;

    const topFlat = rows
      .slice(0, 12)
      .map((r) => r.map((c) => String(c ?? "").trim()).join(" "))
      .join(" ");

    const subjectTitleMatch = topFlat.match(
      /(영어|과학|실과|도덕|국어|수학|사회|음악|미술|체육)\s*교과\s*성적\s*일람표/
    );
    const isSubjectSheet = Boolean(
      subjectTitleMatch || (/학년-반\/번호/.test(topFlat) && /학년말\s*종합의견/.test(topFlat))
    );

    if (isSubjectSheet) {
      const subjectName = subjectTitleMatch ? subjectTitleMatch[1] : "교발";
      detectedMode = `${subjectName} 교과 일람표`;

      let noColIdx = 1;
      let nameColIdx = 3;
      let opinionColIdx = 4;

      rows.slice(0, 15).forEach((row) => {
        const cells = row.map((c) => String(c ?? "").replace(/\s+/g, " ").trim());
        const nIdx = cells.findIndex((h) => /학년-반\/번호/.test(h));
        const mIdx = cells.findIndex((h) => /^(성명|이름)$/.test(h));
        const oIdx = cells.findIndex((h) => /학년말\s*종합의견|종합의견|세부능력/.test(h));
        if (nIdx !== -1) noColIdx = nIdx;
        if (mIdx !== -1) nameColIdx = mIdx;
        if (oIdx !== -1) opinionColIdx = oIdx;
      });

      rows.forEach((row, rIdx) => {
        const cells = row.map((c) => String(c ?? "").trim());
        const rawNo = cells[noColIdx] ?? "";
        const rawName = cells[nameColIdx] ?? "";
        const rawOpinion = cells[opinionColIdx] ?? "";

        const noMatch = String(rawNo).match(/^(\d{1,2})(?:\.0)?$/);
        if (!noMatch || !rawOpinion) return;
        const normalizedOpinion = rawOpinion.replace(/\s+/g, " ").trim();
        if (
          /^(학년말\s*종합의견|서울아주초등학교|교과\s*성적\s*일람표|학년-반\/번호|성명|이름|비고)$/.test(
            normalizedOpinion
          )
        ) {
          return;
        }

        const studentLabel = rawName
          ? `${Number(noMatch[1])}번 ${rawName}`
          : `${Number(noMatch[1])}번`;
        const rawCellText = stripWatermark(`[${subjectName}] ${rawOpinion}`);
        const text = normalizeCommaSpacing(rawCellText);

        units.push({
          page: `${sheetIdx + 1}(${sheetName})·${rIdx + 1}행`,
          studentLabel,
          hasCreativeHeader: true,
          isSubjectReport: true,
          subjectName,
          rawCellText,
          text,
        });
      });

      return;
    }

    const sheetFlat = rows
      .map((r) => r.map((c) => String(c ?? "").trim()).join(" "))
      .join(" ");
    const hasCreativeHeader =
      /창의적\s*체험활동|자율·자치\/동아리\/진로활동/.test(sheetFlat);

    const headerSearchRows = rows.slice(0, 12);
    let noColIdx = -1;
    let nameColIdx = -1;
    let headerRowIdx = -1;
    const colHeaders = [];

    headerSearchRows.forEach((row, idx) => {
      const cells = row.map((c) => String(c ?? "").replace(/\s+/g, " ").trim());
      const nIdx = cells.findIndex((h) => /^(번호|연번|no\.?)$/i.test(h));
      const mIdx = cells.findIndex((h) => /^(항목\s*)?(성명|이름)$/.test(h));
      if (nIdx !== -1 || mIdx !== -1) {
        headerRowIdx = idx;
        if (nIdx !== -1) noColIdx = nIdx;
        if (mIdx !== -1) nameColIdx = mIdx;
      }
      cells.forEach((h, cIdx) => {
        if (h) colHeaders[cIdx] = `${colHeaders[cIdx] || ""} ${h}`.trim();
      });
    });

    let currentLabel = "번호미상";
    let currentRows = [];

    const flush = (rowNum) => {
      if (!currentRows.length) return;
      const joined = normalizeSplitDatesInText(currentRows.join(" | "));
      const rawCellText = stripWatermark(joined);
      const text = normalizeCommaSpacing(rawCellText);
      units.push({
        page: `${sheetIdx + 1}(${sheetName})·${rowNum}행`,
        studentLabel: currentLabel,
        hasCreativeHeader,
        isSubjectReport: false,
        rawCellText,
        text,
      });
    };

    rows.forEach((row, rIdx) => {
      if (rIdx <= headerRowIdx) return;
      const cells = row.map((c) => String(c ?? "").trim());
      if (!cells.some(Boolean)) return;

      if (
        cells.some((c) =>
          /^(자율·자치\/동아리\/진로활동|봉사활동\s*실적|수업\s*일수|결석\s*일수|지각|조퇴|결과|특기사항|종합일람표|학년-반\/번호|교과학습발달상황|창의적\s*체험활동|행동특성\s*및\s*종합의견|출결\s*상황|비고|서울아주초등학교|\d학년\s*\d반)$/.test(
            c.replace(/\s+/g, " ").trim()
          )
        )
      ) {
        return;
      }

      const rawNo = noColIdx !== -1 ? cells[noColIdx] : cells[0];
      const rawName = nameColIdx !== -1 ? cells[nameColIdx] : "";
      const noMatch = String(rawNo || "").match(/^(\d{1,2})(?:번)?$/);
      const taggedCells = cells
        .map((c, cIdx) => {
          if (!c) return "";
          const tag = detectSectionTag(colHeaders[cIdx] || "", c);
          const headerSubject = SUBJECT_NAMES.find((s) =>
            new RegExp(`(^|\\s)${s}(\\s|$)`).test(colHeaders[cIdx] || "")
          );
          const hasInlineSubject = new RegExp(
            `(?:^|\\s)(${SUBJECT_NAMES.join("|")})\\s*[:：]`
          ).test(c);
          const prefixed =
            tag === "교발" && headerSubject && !hasInlineSubject
              ? `${headerSubject}: ${c}`
              : c;
          return `[${tag}] ${prefixed}`;
        })
        .filter(Boolean);
      const line = taggedCells.join(" | ");

      if (noMatch) {
        flush(rIdx + 1);
        const noStr = `${Number(noMatch[1])}번`;
        currentLabel = rawName ? `${noStr} ${rawName}` : noStr;
        currentRows = [line];
      } else if (currentRows.length > 0) {
        if (rawName && currentLabel && !currentLabel.includes(" ")) {
          currentLabel = `${currentLabel} ${rawName}`;
        }
        currentRows.push(line);
      }
    });
    flush(rows.length);

    if (!hasCreativeHeader && units.some((u) => u.page.startsWith(`${sheetIdx + 1}(${sheetName})`))) {
      units.push({
        page: `${sheetIdx + 1}(${sheetName})`,
        studentLabel: "전체",
        hasCreativeHeader: false,
        isSubjectReport: false,
        rawCellText: "",
        text: "__MISSING_CREATIVE_HEADER__",
      });
    }
  });

  return {
    mode: detectedMode,
    units: units.length
      ? units
      : [
          {
            page: "1(Sheet1)",
            studentLabel: "번호미상",
            hasCreativeHeader: true,
            isSubjectReport: false,
            rawCellText: "",
            text: "",
          },
        ],
  };
}

function inspectPages(pages) {
  const issues = [];
  let hasSportsClubAnywhere = false;
  const isSubjectOnly =
    pages.length > 0 && pages.every((p) => p.isSubjectReport === true);

  pages.forEach(({ page, studentLabel = "번호미상", rawCellText = "", text: rawText }) => {
    if (!rawText) return;

    if (rawText === "__MISSING_CREATIVE_HEADER__") {
      issues.push({
        page,
        section: "창체",
        subject: "",
        studentLabel: "전체",
        type: "창체",
        level: "warn",
        msg: "창의적 체험활동 헤더 미확인",
      });
      return;
    }

    const text = normalizeCommaSpacing(normalizeSplitDatesInText(stripWatermark(rawText)));
    const cellSource = normalizeSplitDatesInText(rawCellText) || text;
    const flatSource = cellSource.replace(/\r?\n+/g, " ");

    const pushIssue = (base) => {
      const section = base.section || "기타";
      const subject =
        section === "교발"
          ? base.subject ||
            findSubjectAtIndex(base._sourceText || text, base._idx ?? 0)
          : "";
      const { _sourceText, _idx, ...clean } = base;
      issues.push({ ...clean, section, subject });
    };

    if (text.includes("스포츠클럽") || text.includes("방과후학교스포츠클럽")) {
      hasSportsClubAnywhere = true;
    }

    const dayMatches = [...text.matchAll(/(?:출석|수업)\s*일수[^\d-]{0,10}(-?\d{1,3})\s*일/g)];
    dayMatches.forEach((m) => {
      const n = Number(m[1]);
      if (n !== RULES.attendanceDays) {
        pushIssue({
          page,
          section: "출결",
          studentLabel,
          type: "출결",
          level: "error",
          msg:
            n < 0 || n === 0
              ? `비정상 출석일수 ${n}일 (필수 수정: 기준 ${RULES.attendanceDays}일)`
              : `출석일수 ${n}일 (필수 수정: 기준 ${RULES.attendanceDays}일)`,
          _sourceText: text,
          _idx: m.index ?? 0,
        });
      }
    });

    // 연도/월/일 마침표 뒤 불필요한 공백 — 필수 수정
    const spacedDateMatches = [
      ...text.matchAll(/\b(202\d)\.\s+(\d{1,2})\.\s*(\d{1,2})\.?/g),
    ];
    spacedDateMatches.forEach((m) => {
      const [, y, mo, d] = m;
      const fixed = `${y}.${mo.padStart(2, "0")}.${d.padStart(2, "0")}.`;
      const idx = m.index ?? 0;
      pushIssue({
        page,
        section: findSectionAtIndex(text, idx),
        studentLabel,
        type: "기간표기",
        level: "error",
        msg: `'${m[0].trim()}' → '${fixed}' (날짜 마침표 뒤 공백 제거)`,
        context: `…${text.slice(Math.max(0, idx - 18), Math.min(text.length, idx + m[0].length + 18)).trim()}…`,
        _sourceText: text,
        _idx: idx,
      });
    });

    // 1학기 시작일 오기 — 필수 수정
    const wrongSemesterStartMatches = [
      ...text.matchAll(/\b2026\.(?:02\.01\.|03\.02\.|2\.1\.|3\.2\.)/g),
    ];
    wrongSemesterStartMatches.forEach((m) => {
      const raw = m[0];
      const idx = m.index ?? 0;
      pushIssue({
        page,
        section: findSectionAtIndex(text, idx),
        studentLabel,
        type: "기간표기",
        level: "error",
        msg: `'${raw}' → '2026.03.01.' (1학기 시작일 01. 확인)`,
        context: `…${text.slice(Math.max(0, idx - 22), Math.min(text.length, idx + raw.length + 22)).trim()}…`,
        _sourceText: text,
        _idx: idx,
      });
    });

    const tildeMatches = [
      ...text.matchAll(/\d{2,4}\.\d{1,2}\.\d{1,2}\.?\s*~\s*\d{0,4}\.?\d{0,2}\.?\d{0,2}\.?/g),
    ];
    if (tildeMatches.length > 0) {
      tildeMatches.forEach((m) => {
        const parts = m[0]
          .split("~")
          .map((p) => p.trim().replace(/\.+$/, ""))
          .filter(Boolean);
        const fixed = parts.map((p) => `${p}.`).join("-");
        const idx = m.index ?? 0;
        pushIssue({
          page,
          section: findSectionAtIndex(text, idx),
          studentLabel,
          type: "기간표기",
          level: "error",
          msg: `'${m[0].trim()}' → '(${fixed})' (~를 -로 수정)`,
          _sourceText: text,
          _idx: idx,
        });
      });
    } else if (text.includes("~")) {
      const tildeCheckText = text.replace(/['"‘“]\s*~[^'"’”]{0,20}['"’”]/g, "");
      if (tildeCheckText.includes("~")) {
        const idx = text.indexOf("~");
        const ctx = text.slice(Math.max(0, idx - 20), Math.min(text.length, idx + 25));
        pushIssue({
          page,
          section: findSectionAtIndex(text, idx),
          studentLabel,
          type: "기간표기",
          level: "warn",
          msg: "물결표(~) 발견 → 기간 표기면 ~를 -로 수정 ((2026.03.01.-2026.08.20.) 형식)",
          context: `…${ctx}…`,
          _sourceText: text,
          _idx: idx,
        });
      }
    }

    // 괄호 날짜 표기 검증 — '|'나 비날짜 괄호·잘린 날짜 오탐 차단
    const dateParenMatches = [
      ...text.matchAll(/\(([^()|]*\d{4}\.\d{1,2}\.\d{1,2}\.?[^()|]*)\)/g),
    ].map((m) => ({ 0: `(${m[1]})`, index: m.index ?? 0 }));

    dateParenMatches.forEach((m) => {
      const raw = m[0];
      if (raw.includes("~")) return;
      if (/\[(?:교발|창체|행발|출결|기타)\]/.test(raw)) return;

      const idx = m.index ?? 0;
      const section = findSectionAtIndex(text, idx);
      const twoDateMatch = raw.match(
        /^\(\s*(\d{4})\.(\d{1,2})\.(\d{1,2})(\.?)\s*-\s*(\d{4})\.(\d{1,2})\.(\d{1,2})(\.?)\s*\)$/
      );

      if (twoDateMatch) {
        const [, y1, mo1, d1, dot1, y2, mo2, d2, dot2] = twoDateMatch;
        const startVal = Number(`${y1}${mo1.padStart(2, "0")}${d1.padStart(2, "0")}`);
        const endVal = Number(`${y2}${mo2.padStart(2, "0")}${d2.padStart(2, "0")}`);
        const isYearError = endVal < startVal;
        const isPadError = mo1.length === 1 || d1.length === 1 || mo2.length === 1 || d2.length === 1;
        const isDotError = !dot1 || !dot2;

        if (
          !isYearError &&
          !isPadError &&
          !isDotError &&
          /^\(\d{4}\.\d{2}\.\d{2}\.-\d{4}\.\d{2}\.\d{2}\.\)$/.test(raw)
        ) {
          return;
        }

        const fixedY2 = isYearError && Number(y2) === Number(y1) ? String(Number(y1) + 1) : y2;
        const fixed = `(${y1}.${mo1.padStart(2, "0")}.${d1.padStart(2, "0")}.-${fixedY2}.${mo2.padStart(2, "0")}.${d2.padStart(2, "0")}.)`;

        const reasons = [];
        if (isYearError) reasons.push(`연도 오류(종료일이 시작일보다 빠름 → ${fixedY2}년 확인)`);
        if (isDotError) reasons.push("일자 뒤에 마침표(.) 추가");
        if (isPadError) reasons.push("월·일 두 자리 표기");

        pushIssue({
          page,
          section,
          studentLabel,
          type: "기간표기",
          level: "error",
          msg: `'${raw}' → '${fixed}' (${reasons.length ? reasons.join(", ") : "형식 수정"})`,
          context: raw,
          _sourceText: text,
          _idx: idx,
        });
        return;
      }

      if (/^\(\d{4}\.\d{2}\.\d{2}\.-\d{4}\.\d{2}\.\d{2}\.\)$/.test(raw)) return;
      if (!/^\([\d.\s-]+\)$/.test(raw)) return;

      pushIssue({
        page,
        section,
        studentLabel,
        type: "기간표기",
        level: "warn",
        msg: `괄호 날짜 표기 확인 (${raw}) → (YYYY.MM.DD.-YYYY.MM.DD.) 형식 권장`,
        context: raw,
        _sourceText: text,
        _idx: idx,
      });
    });

    const matchedReplacementFinds = new Set();
    RULES.replacements.forEach(({ find, replace, level }) => {
      const alreadyCovered = [...matchedReplacementFinds].some(
        (prev) => prev.length > find.length && prev.includes(find)
      );
      if (alreadyCovered) return;
      const idx = text.indexOf(find);
      if (idx !== -1) {
        matchedReplacementFinds.add(find);
        pushIssue({
          page,
          section: findSectionAtIndex(text, idx),
          studentLabel,
          type: "용어",
          level,
          msg: `'${find}' → '${replace}'`,
          _sourceText: text,
          _idx: idx,
        });
      }
    });

    const zoomMatches = [...text.matchAll(ZOOM_PLATFORM_REGEX)];
    if (zoomMatches.length > 0) {
      const firstZoom = zoomMatches[0];
      const idx = firstZoom.index ?? 0;
      const ctx = text.slice(
        Math.max(0, idx - 20),
        Math.min(text.length, idx + firstZoom[0].length + 25)
      );
      pushIssue({
        page,
        section: findSectionAtIndex(text, idx),
        studentLabel,
        type: "용어",
        level: "error",
        msg: `'${firstZoom[0].trim()}' → '화상회의 도구'`,
        context: `…${ctx.trim()}…`,
        _sourceText: text,
        _idx: idx,
      });
    }

    const engMatches = [
      ...new Set(
        [...text.matchAll(/\b[A-Za-z][A-Za-z0-9.+#/-]{1,}\b/g)]
          .map((m) => m[0])
          .filter((tok) => {
            if (/^(kg|mm|cm|km|ml|mL|g|s|min|hr|Hz|kHz|MHz|GHz|zoom)$/i.test(tok)) return false;
            return !RULES.allowedEnglishTerms.some(
              (allowed) => allowed.toLowerCase() === tok.toLowerCase()
            );
          })
      ),
    ];
    if (engMatches.length > 0) {
      const firstIdx = text.indexOf(engMatches[0]);
      pushIssue({
        page,
        section: findSectionAtIndex(text, firstIdx),
        studentLabel,
        type: "용어",
        level: "warn",
        msg: `영문 표기 확인: ${engMatches.slice(0, 5).join(", ")}`,
        context: cellSource.slice(Math.max(0, firstIdx - 25), firstIdx + 115),
        _sourceText: text,
        _idx: firstIdx,
      });
    }

    RULES.typoRules.forEach(({ find, replace, level }) => {
      const idx = text.indexOf(find);
      if (idx !== -1) {
        pushIssue({
          page,
          section: findSectionAtIndex(text, idx),
          studentLabel,
          type: "오타/띄어쓰기",
          level,
          msg: `'${find}' → '${replace}'`,
          _sourceText: text,
          _idx: idx,
        });
      }
    });

    // 조사('로') 탈락 — 필수 수정(error)
    const missingRoMatches = [...text.matchAll(/([가-힣]{2,}적으)(?=\s+[가-힣])/g)];
    missingRoMatches.forEach((m) => {
      const word = m[1];
      const idx = m.index ?? 0;
      const ctx = text.slice(Math.max(0, idx - 15), Math.min(text.length, idx + word.length + 18));
      pushIssue({
        page,
        section: findSectionAtIndex(text, idx),
        studentLabel,
        type: "오타/띄어쓰기",
        level: "error",
        msg: `조사 누락: '${word}' → '${word}로'`,
        context: `…${ctx.trim()}…`,
        _sourceText: text,
        _idx: idx,
      });
    });

    // 음절·어미 탈락 — 필수 수정(error)
    ENDING_TYPO_RULES.forEach(({ pattern, find, replace, level }) => {
      const regex = new RegExp(pattern.source, pattern.flags);
      const matches = [...text.matchAll(regex)];
      if (!matches.length) return;
      const first = matches[0];
      const idx = first.index ?? 0;
      const ctxStart = Math.max(0, idx - 18);
      const ctxEnd = Math.min(text.length, idx + first[0].length + 20);
      pushIssue({
        page,
        section: findSectionAtIndex(text, idx),
        studentLabel,
        type: "오타/띄어쓰기",
        level,
        msg: `'${find}' → '${replace}'`,
        context: `…${text.slice(ctxStart, ctxEnd).trim()}…`,
        _sourceText: text,
        _idx: idx,
      });
    });

    // 인접 단어 반복 — 필수 수정(error)
    const repeatWordMatches = [
      ...text.matchAll(/(?:^|[\s|("‘“])([가-힣]{2,6})\s+\1(?=$|[\s|.,!?)"’”])/g),
    ];
    repeatWordMatches.forEach((m) => {
      const word = m[1];
      const idx = m.index ?? 0;
      const ctxStart = Math.max(0, idx - 15);
      const ctxEnd = Math.min(text.length, idx + m[0].length + 15);
      pushIssue({
        page,
        section: findSectionAtIndex(text, idx),
        studentLabel,
        type: "오타/띄어쓰기",
        level: "error",
        msg: `단어 중복 반복: '${word} ${word}'`,
        context: `…${text.slice(ctxStart, ctxEnd).trim()}…`,
        _sourceText: text,
        _idx: idx,
      });
    });

    // 문장 간 띄어쓰기 누락 (줄바꿈·숫자·약어 제외) — 필수 수정(error)
    const missingSentenceSpaceMatches = [
      ...flatSource.matchAll(
        /(?:(?<![0-9A-Za-z])\.(?=[가-힣“‘(])|[!?](?=[가-힣0-9“‘(]))/g
      ),
    ];
    missingSentenceSpaceMatches.forEach((m) => {
      const idx = m.index ?? 0;
      const punct = m[0];
      const prevChar = flatSource[idx - 1] || "";
      const nextChar = flatSource[idx + punct.length] || "";
      if (punct === "." && /[0-9]/.test(nextChar)) return;
      if (punct === "." && /[A-Za-z]/.test(prevChar)) return;

      const beforeWordMatch = flatSource
        .slice(Math.max(0, idx - 12), idx)
        .match(/[가-힣A-Za-z0-9]+$/);
      const afterWordMatch = flatSource
        .slice(idx + punct.length, Math.min(flatSource.length, idx + punct.length + 12))
        .match(/^[가-힣A-Za-z0-9]+/);
      const leftPart = `${beforeWordMatch ? beforeWordMatch[0] : ""}${punct}`;
      const rightPart = afterWordMatch ? afterWordMatch[0] : "";

      const start = Math.max(0, idx - 18);
      const end = Math.min(flatSource.length, idx + punct.length + 18);
      const beforeCtx = flatSource.slice(start, idx + punct.length).replace(/\s+/g, " ").trim();
      const afterCtx = flatSource
        .slice(idx + punct.length, end)
        .replace(/\s+/g, " ")
        .trim();

      pushIssue({
        page,
        section: findSectionAtIndex(flatSource, idx),
        studentLabel,
        type: "오타/띄어쓰기",
        level: "error",
        msg: `문장 간 띄어쓰기 누락: '${leftPart}'[공백 누락]'${rightPart}'`,
        context: `…${beforeCtx}[공백 누락]${afterCtx}…`,
        _sourceText: flatSource,
        _idx: idx,
      });
    });

    // 쉼표 뒤 띄어쓰기 누락 — [공백 누락] 붉은 배지로 강조
    const missingSpaceCommaMatches = [
      ...cellSource.matchAll(/([가-힣A-Za-z0-9]),([가-힣A-Za-z0-9])/g),
    ];
    if (missingSpaceCommaMatches.length > 0) {
      const first = missingSpaceCommaMatches[0];
      const idx = first.index ?? 0;
      const examples = [
        ...new Set(
          missingSpaceCommaMatches.map((m) => `'${m[1]},'[공백 누락]'${m[2]}'`)
        ),
      ]
        .slice(0, 3)
        .join(", ");
      const ctxStart = Math.max(0, idx - 25);
      const commaIdx = idx + first[1].length + 1;
      const ctxEnd = Math.min(cellSource.length, idx + first[0].length + 25);
      const beforeCtx = cellSource.slice(ctxStart, commaIdx).trim();
      const afterCtx = cellSource.slice(commaIdx, ctxEnd).trim();
      pushIssue({
        page,
        section: findSectionAtIndex(cellSource, idx),
        studentLabel,
        type: "오타/띄어쓰기",
        level: "warn",
        msg: `쉼표 뒤 띄어쓰기 누락 (${examples})`,
        context: `…${beforeCtx}[공백 누락]${afterCtx}…`,
        _sourceText: cellSource,
        _idx: idx,
      });
    }

    const spaceCheckSource = cellSource.replace(/(\d+학년)[ \t]{2,}(\d+반)/g, "$1 $2");
    const doubleSpaceMatches = [
      ...spaceCheckSource.matchAll(/([^\s|]{1,12})([ \t]{2,})([^\s|]{1,12})/g),
    ];
    doubleSpaceMatches.forEach((m) => {
      const leftWord = m[1];
      const spaces = m[2];
      const rightWord = m[3];
      const matchIdx = m.index ?? 0;
      const spaceCount = spaces.length;
      const ctxStart = Math.max(0, matchIdx - 22);
      const ctxEnd = Math.min(spaceCheckSource.length, matchIdx + m[0].length + 22);
      const beforeText = spaceCheckSource.slice(ctxStart, matchIdx + leftWord.length).trimStart();
      const afterText = spaceCheckSource
        .slice(matchIdx + leftWord.length + spaces.length, ctxEnd)
        .trimEnd();
      pushIssue({
        page,
        section: findSectionAtIndex(spaceCheckSource, matchIdx),
        studentLabel,
        type: "오타/띄어쓰기",
        level: "error",
        msg: `연속 공백(${spaceCount}칸): '${leftWord}' [공백 ${spaceCount}칸] '${rightWord}'`,
        context: `…${beforeText}[공백 ${spaceCount}칸]${afterText}…`,
        _sourceText: spaceCheckSource,
        _idx: matchIdx,
      });
    });

    const spacePunctMatches = [...cellSource.matchAll(/([가-힣0-9])\s+([,.)])(?![|])/g)];
    if (spacePunctMatches.length > 0) {
      const firstMatch = spacePunctMatches[0];
      const idx = firstMatch.index ?? 0;
      const examples = [...new Set(spacePunctMatches.map((m) => `${m[1]} ${m[2]}`))]
        .slice(0, 3)
        .join(", ");
      const ctxStart = Math.max(0, idx - 35);
      const ctxEnd = Math.min(cellSource.length, idx + firstMatch[0].length + 35);
      pushIssue({
        page,
        section: findSectionAtIndex(cellSource, idx),
        studentLabel,
        type: "오타/띄어쓰기",
        level: "warn",
        msg: `문장부호 앞 불필요한 공백 (${examples})`,
        context: `…${cellSource.slice(ctxStart, ctxEnd).trim()}…`,
        _sourceText: cellSource,
        _idx: idx,
      });
    }

    if (/\.\.{2,}/.test(text)) {
      const idx = text.indexOf("..");
      pushIssue({
        page,
        section: findSectionAtIndex(text, idx),
        studentLabel,
        type: "오타/띄어쓰기",
        level: "warn",
        msg: "연속 마침표(..) 발견",
        _sourceText: text,
        _idx: idx,
      });
    }

    RULES.realPeople.forEach((person) => {
      const idx = text.indexOf(person);
      if (idx !== -1) {
        pushIssue({
          page,
          section: findSectionAtIndex(text, idx),
          studentLabel,
          type: "인물명",
          level: "error",
          msg: `실존 인물명: '${person}'`,
          _sourceText: text,
          _idx: idx,
        });
      }
    });

    const cleaned = text.replace(/\d{4}[-./]\d{1,2}[-./]\d{1,2}/g, "");
    const fullwidthMatches = [...cleaned.matchAll(/[（）［］｛｝＇＂～．！＠＃＄％＾＆＊]/g)];
    if (fullwidthMatches.length > 0) {
      const firstIdx = fullwidthMatches[0].index ?? 0;
      pushIssue({
        page,
        section: findSectionAtIndex(cleaned, firstIdx),
        studentLabel,
        type: "특수문자",
        level: "error",
        msg: `전각 기호 발견: ${[...new Set(fullwidthMatches.map((m) => m[0]))].join(" ")}`,
        context: cellSource.slice(Math.max(0, firstIdx - 25), firstIdx + 115),
        _sourceText: cleaned,
        _idx: firstIdx,
      });
    }

    const specials = [...cleaned.matchAll(/[°×÷±*=<>@#$%^&`]/g)];
    if (specials.length > 0) {
      const idx = specials[0].index ?? 0;
      pushIssue({
        page,
        section: findSectionAtIndex(cleaned, idx),
        studentLabel,
        type: "특수문자",
        level: "error",
        msg: `특수문자: ${[...new Set(specials.map((m) => m[0]))].join(" ")}`,
        _sourceText: cleaned,
        _idx: idx,
      });
    }

    // (+)극, (-)극 등 전기 극성 표기만 탐지 — 필수 수정(error)
    const signParenMatches = [...cleaned.matchAll(/\(\s*[+＋\-－]\s*\)(?=\s*극)/g)];
    if (signParenMatches.length > 0) {
      const first = signParenMatches[0];
      const idx = first.index ?? 0;
      const examples = [...new Set(signParenMatches.map((m) => m[0]))].join(", ");
      const ctx = cleaned.slice(
        Math.max(0, idx - 18),
        Math.min(cleaned.length, idx + first[0].length + 18)
      );
      pushIssue({
        page,
        section: findSectionAtIndex(cleaned, idx),
        studentLabel,
        type: "특수문자",
        level: "error",
        msg: `극성 기호(${examples}극) → '플러스극', '마이너스극'으로 순화 권장`,
        context: `…${ctx.trim()}…`,
        _sourceText: cleaned,
        _idx: idx,
      });
    }

    const dotTargetText = stripAllowedDotPhrases(cleaned);
    const dotTokenMatches = [
      ...dotTargetText.matchAll(/[^\s|.,()[\]"'“”‘’]*[·ㆍ•∙﹒][^\s|.,()[\]"'“”‘’]*/g),
    ];
    dotTokenMatches.forEach((m) => {
      const token = m[0].trim();
      if (!token) return;
      const idx = m.index ?? 0;
      const start = Math.max(0, idx - 12);
      const end = Math.min(dotTargetText.length, idx + token.length + 12);
      const context = dotTargetText.slice(start, end).trim();
      pushIssue({
        page,
        section: findSectionAtIndex(dotTargetText, idx),
        studentLabel,
        type: "기호",
        level: "error",
        msg: `가운뎃점 필수 수정: '${token}'`,
        context: `…${context}…`,
        _sourceText: dotTargetText,
        _idx: idx,
      });
    });

    // 작은따옴표 사용 탐지 — 필수 수정(error)
    const singleQuoteMatches = [...text.matchAll(/['‘’][^'‘’]{1,30}['‘’]/g)];
    if (singleQuoteMatches.length > 0) {
      const first = singleQuoteMatches[0];
      const idx = first.index ?? 0;
      const examples = [...new Set(singleQuoteMatches.map((m) => m[0]))]
        .slice(0, 3)
        .join(", ");
      const ctx = text.slice(
        Math.max(0, idx - 16),
        Math.min(text.length, idx + first[0].length + 16)
      );
      pushIssue({
        page,
        section: findSectionAtIndex(text, idx),
        studentLabel,
        type: "기호",
        level: "error",
        msg: `작은따옴표 필수 수정(${examples}) → 제거`,
        context: `…${ctx.trim()}…`,
        _sourceText: text,
        _idx: idx,
      });
    }

    text.split(/[.!?|]/).forEach((rawSent) => {
      const sent = rawSent.trim();
      if (!sent || !sent.includes(",")) return;
      if (isSimpleListSentence(sent)) return;

      const clauseMatches = [...sent.matchAll(CLAUSE_COMMA_REGEX)];
      if (clauseMatches.length >= 1) {
        const examples = [...new Set(clauseMatches.map((m) => `${m[1]},`))].join(" ");
        const idx = text.indexOf(sent);
        const endIdx = idx !== -1 ? idx + sent.length : 0;
        pushIssue({
          page,
          section: findSectionAtIndex(text, endIdx),
          studentLabel,
          type: "문체",
          level: "warn",
          msg: `절 연결 쉼표(${examples}) → 쉼표 제거 권장`,
          context: sent,
          _sourceText: text,
          _idx: endIdx,
        });
      }
    });
  });

  const studentUnits = pages.filter((p) => p.text !== "__MISSING_CREATIVE_HEADER__");
  if (!isSubjectOnly && studentUnits.length > 0 && !hasSportsClubAnywhere) {
    const scope =
      studentUnits.length === 1 ? String(studentUnits[0].page) : `1~${studentUnits.length}단위`;
    issues.unshift({
      page: scope,
      section: "창체",
      subject: "",
      studentLabel: "전체",
      type: "창체",
      level: "error",
      msg: "스포츠클럽 기재 누락 (필수 수정)",
    });
  }

  return issues;
}

const TYPE_FILTERS = [
  "전체",
  "기호",
  "오타/띄어쓰기",
  "문체",
  "기간표기",
  "용어",
  "인물명",
  "특수문자",
  "창체",
  "출결",
];

function collapseStudentIssues(items) {
  const map = new Map();
  items.forEach((it) => {
    const section = it.section || "기타";
    const subject = it.subject || "";
    const key = `${it.level}::${it.type}::${section}::${subject}::${it.msg}`;
    if (!map.has(key)) {
      map.set(key, {
        key,
        level: it.level,
        type: it.type,
        section,
        subject,
        msg: it.msg,
        pages: [],
        contexts: [],
        count: 0,
      });
    }
    const entry = map.get(key);
    entry.pages.push(it.page);
    if (it.context) entry.contexts.push(it.context);
    entry.count += 1;
  });
  return [...map.values()];
}

export default function App() {
  const [fileName, setFileName] = useState("샘플 데이터");
  const [docMode, setDocMode] = useState("종합일람표");
  const [pages, setPages] = useState(SAMPLE_PAGES);
  const [query, setQuery] = useState("");
  const [levelFilter, setLevelFilter] = useState("all");
  const [typeFilter, setTypeFilter] = useState("전체");
  const [selectedStudent, setSelectedStudent] = useState("전체");
  const [collapsedStudents, setCollapsedStudents] = useState({});
  const [manualClosedDetails, setManualClosedDetails] = useState({});
  const [checkedStudents, setCheckedStudents] = useState({});
  const [copiedStudent, setCopiedStudent] = useState("");
  const [loading, setLoading] = useState(false);

  const issues = useMemo(() => inspectPages(pages), [pages]);

  const studentOptions = useMemo(() => {
    const set = new Set(issues.map((i) => i.studentLabel));
    return ["전체", ...set];
  }, [issues]);

  const filteredIssues = useMemo(() => {
    const q = query.trim().toLowerCase();
    return issues.filter((it) => {
      if (selectedStudent !== "전체" && it.studentLabel !== selectedStudent) return false;
      if (levelFilter !== "all" && it.level !== levelFilter) return false;
      if (typeFilter !== "전체" && it.type !== typeFilter) return false;
      if (
        q &&
        !`${it.studentLabel} ${it.section || ""} ${it.subject || ""} ${it.page} ${it.type} ${it.msg} ${it.context || ""}`
          .toLowerCase()
          .includes(q)
      ) {
        return false;
      }
      return true;
    });
  }, [issues, selectedStudent, levelFilter, typeFilter, query]);

  const groupedByStudent = useMemo(() => {
    const map = new Map();
    filteredIssues.forEach((it) => {
      if (!map.has(it.studentLabel)) {
        map.set(it.studentLabel, {
          studentLabel: it.studentLabel,
          items: [],
          errorCount: 0,
          warnCount: 0,
        });
      }
      const g = map.get(it.studentLabel);
      g.items.push(it);
      if (it.level === "error") g.errorCount += 1;
      else g.warnCount += 1;
    });
    return [...map.values()].map((g) => ({
      ...g,
      rows: collapseStudentIssues(g.items),
    }));
  }, [filteredIssues]);

  const isDetailOpen = (detailKey) => !manualClosedDetails[detailKey];

  const toggleDetail = (detailKey) => {
    setManualClosedDetails((prev) => ({
      ...prev,
      [detailKey]: !prev[detailKey],
    }));
  };

  const setAllStudentsCollapsed = (collapsed) => {
    const next = {};
    groupedByStudent.forEach((g) => {
      next[g.studentLabel] = collapsed;
    });
    setCollapsedStudents(next);
  };

  const copyStudentSummary = async (group) => {
    const lines = [
      `[${group.studentLabel}] 필수 수정 ${group.errorCount} · 확인 권장 ${group.warnCount}`,
      ...group.rows.map((r) => {
        const area = r.section === "교발" && r.subject ? `${r.section}/${r.subject}` : r.section;
        return `- [${area}/${r.type}] ${r.msg}${r.count > 1 ? ` (×${r.count})` : ""}`;
      }),
    ];
    try {
      await navigator.clipboard.writeText(lines.join("\n"));
      setCopiedStudent(group.studentLabel);
      setTimeout(() => setCopiedStudent(""), 1500);
    } catch {
      // 클립보드 권한 미허용 시 무시
    }
  };

  const onFile = async (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setLoading(true);
    try {
      const { mode, units } = await extractSpreadsheetPages(file);
      setFileName(file.name);
      setDocMode(mode);
      setPages(units);
      setLevelFilter("all");
      setTypeFilter("전체");
      setSelectedStudent("전체");
      setCollapsedStudents({});
      setManualClosedDetails({});
      setCheckedStudents({});
    } finally {
      setLoading(false);
    }
  };

  const downloadCsv = (sourceIssues, suffix) => {
    const rows = [
      ["번호/이름", "영역", "과목", "시트/행", "구분", "심각도", "내용", "문맥"],
      ...sourceIssues.map((i) => [
        i.studentLabel,
        i.section || "기타",
        i.subject || "",
        i.page,
        i.type,
        i.level,
        i.msg,
        i.context || "",
      ]),
    ];
    const csv =
      "\uFEFF" +
      rows.map((r) => r.map((c) => `"${String(c).replace(/"/g, '""')}"`).join(",")).join("\n");
    const blob = new Blob([csv], { type: "text/csv;charset=utf-8;" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = `${fileName.replace(/\.(xlsx|xls|csv)$/i, "")}_${suffix}.csv`;
    a.click();
    URL.revokeObjectURL(url);
  };

  const errorCount = issues.filter((i) => i.level === "error").length;
  const warnCount = issues.filter((i) => i.level === "warn").length;
  const doneCount = groupedByStudent.filter((g) => checkedStudents[g.studentLabel]).length;

  return (
    <div className="min-h-screen bg-gradient-to-b from-slate-50 to-slate-100/90 px-4 py-7 text-slate-900">
      <div className="mx-auto max-w-6xl space-y-5">
        <header className="flex flex-wrap items-start justify-between gap-4 rounded-2xl border border-slate-200/90 bg-white px-6 py-5 shadow-sm">
          <div className="space-y-2">
            <div className="flex flex-wrap items-center gap-2">
              <span className="rounded-full bg-indigo-50 px-2.5 py-0.5 text-xs font-semibold text-indigo-700 ring-1 ring-indigo-200">
                서울아주초등학교
              </span>
              <h1 className="text-xl font-bold tracking-tight text-slate-900">
                생기부·교과 일람표 점검기
              </h1>
              <span className="rounded-full bg-slate-100 px-2.5 py-0.5 text-xs font-semibold text-slate-700 ring-1 ring-slate-200">
                {docMode}
              </span>
            </div>
            <p className="text-xs text-slate-500">
              현재 파일: <span className="font-semibold text-slate-700">{fileName}</span> · 표시{" "}
              {groupedByStudent.length}명 · 확인 완료 {doneCount}/{groupedByStudent.length}명 · 총{" "}
              {filteredIssues.length}건
            </p>
            <div className="flex flex-wrap gap-2 pt-0.5">
              <div className="inline-flex items-center gap-1.5 rounded-xl bg-emerald-50/90 px-3 py-1.5 text-xs font-medium text-emerald-900 ring-1 ring-emerald-200/80">
                <ShieldCheck className="h-4 w-4 shrink-0 text-emerald-600" />
                입력하신 파일과 학생 정보(번호·성명)는 서버에 저장되지 않으며, 선생님 브라우저
                안에서만 안전하게 점검됩니다.
              </div>
              <div className="inline-flex items-center gap-1.5 rounded-xl bg-indigo-50/90 px-3 py-1.5 text-xs font-medium text-indigo-900 ring-1 ring-indigo-200/80">
                <FileSpreadsheet className="h-4 w-4 shrink-0 text-indigo-600" />
                종합일람표와 교과(영어·과학·실과·도덕 등) 성적 일람표 엑셀을 모두 자동 인식합니다.
              </div>
              <div className="inline-flex items-center gap-1.5 rounded-xl bg-amber-50/90 px-3 py-1.5 text-xs font-medium text-amber-900 ring-1 ring-amber-200/90">
                <Info className="h-4 w-4 shrink-0 text-amber-600" />
                이 점검기는 띄어쓰기·특수기호·기간표기·금칙어·출결 등 정해진 규칙만 탐지합니다.
                문맥의 자연스러움이나 내용의 적절성은 확인하지 않으므로, 최종 검토는 직접 읽어보시길
                권장합니다.
              </div>
            </div>
          </div>
          <div className="flex flex-wrap items-center gap-2">
            <label className="flex cursor-pointer items-center gap-1.5 rounded-xl bg-indigo-600 px-4 py-2.5 text-sm font-semibold text-white shadow-sm transition hover:bg-indigo-700">
              <Upload className="h-4 w-4" />
              {loading ? "분석 중..." : "엑셀 업로드"}
              <input type="file" accept=".xlsx,.xls,.csv" onChange={onFile} className="hidden" />
            </label>
            <button
              onClick={() => {
                setFileName("샘플 데이터");
                setDocMode("종합일람표");
                setPages(SAMPLE_PAGES);
                setLevelFilter("all");
                setTypeFilter("전체");
                setSelectedStudent("전체");
                setManualClosedDetails({});
              }}
              className="flex items-center gap-1.5 rounded-xl border border-slate-200 bg-white px-3 py-2 text-sm font-medium text-slate-700 transition hover:bg-slate-50"
            >
              <RotateCcw className="h-4 w-4" /> 샘플
            </button>
            <button
              onClick={() => downloadCsv(filteredIssues, "필터결과")}
              className="flex items-center gap-1.5 rounded-xl border border-slate-200 bg-white px-3 py-2 text-sm font-medium text-slate-700 transition hover:bg-slate-50"
            >
              <Download className="h-4 w-4" /> 필터 CSV
            </button>
            <button
              onClick={() => downloadCsv(issues, "전체결과")}
              className="flex items-center gap-1.5 rounded-xl border border-slate-200 bg-white px-3 py-2 text-sm font-medium text-slate-700 transition hover:bg-slate-50"
            >
              <Download className="h-4 w-4" /> 전체 CSV
            </button>
          </div>
        </header>

        <div className="grid grid-cols-1 gap-3 sm:grid-cols-3">
          <button
            onClick={() => setLevelFilter("all")}
            className={`rounded-2xl border bg-white p-4 text-left shadow-sm transition ${
              levelFilter === "all"
                ? "border-slate-900 ring-2 ring-slate-900/10"
                : "border-slate-200/90 hover:border-slate-300"
            }`}
          >
            <div className="text-xs font-semibold text-slate-500">전체 지적</div>
            <div className="mt-1 text-2xl font-bold text-slate-900">{issues.length}건</div>
          </button>
          <button
            onClick={() => setLevelFilter((v) => (v === "error" ? "all" : "error"))}
            className={`rounded-2xl border bg-white p-4 text-left shadow-sm transition ${
              levelFilter === "error"
                ? "border-rose-600 ring-2 ring-rose-600/15"
                : "border-slate-200/90 hover:border-rose-200"
            }`}
          >
            <div className="text-xs font-semibold text-rose-600">필수 수정(오류)</div>
            <div className="mt-1 text-2xl font-bold text-rose-600">{errorCount}건</div>
          </button>
          <button
            onClick={() => setLevelFilter((v) => (v === "warn" ? "all" : "warn"))}
            className={`rounded-2xl border bg-white p-4 text-left shadow-sm transition ${
              levelFilter === "warn"
                ? "border-amber-500 ring-2 ring-amber-500/15"
                : "border-slate-200/90 hover:border-amber-200"
            }`}
          >
            <div className="text-xs font-semibold text-amber-600">확인 권장(경고)</div>
            <div className="mt-1 text-2xl font-bold text-amber-600">{warnCount}건</div>
          </button>
        </div>

        <section className="rounded-2xl border border-slate-200/90 bg-white p-5 shadow-sm">
          <div className="mb-3.5 flex flex-wrap items-center gap-2.5">
            <div className="flex min-w-[220px] flex-1 items-center gap-2 rounded-xl border border-slate-200 bg-slate-50/60 px-3.5 py-2 focus-within:border-indigo-400 focus-within:bg-white">
              <Search className="h-4 w-4 text-slate-400" />
              <input
                value={query}
                onChange={(e) => setQuery(e.target.value)}
                placeholder="번호·이름, 국어·영어·과학·실과·도덕, 오타 검색..."
                className="w-full bg-transparent text-sm outline-none"
              />
            </div>
            <select
              value={selectedStudent}
              onChange={(e) => setSelectedStudent(e.target.value)}
              className="rounded-xl border border-slate-200 bg-white px-3.5 py-2 text-sm font-medium text-slate-700 outline-none focus:border-indigo-400"
            >
              {studentOptions.map((s) => (
                <option key={s} value={s}>
                  {s === "전체" ? "전체 학생" : s}
                </option>
              ))}
            </select>
            <button
              type="button"
              onClick={() => setAllStudentsCollapsed(false)}
              className="rounded-xl border border-slate-200 bg-white px-3 py-2 text-xs font-semibold text-slate-700 transition hover:bg-slate-50"
            >
              모두 펴기
            </button>
            <button
              type="button"
              onClick={() => setAllStudentsCollapsed(true)}
              className="rounded-xl border border-slate-200 bg-white px-3 py-2 text-xs font-semibold text-slate-700 transition hover:bg-slate-50"
            >
              모두 접기
            </button>
          </div>

          <div className="mb-4 flex flex-wrap gap-1.5">
            {TYPE_FILTERS.map((t) => {
              const active = typeFilter === t;
              return (
                <button
                  key={t}
                  onClick={() => setTypeFilter(t)}
                  className={`rounded-full px-3.5 py-1 text-xs font-semibold transition ${
                    active
                      ? "bg-slate-900 text-white shadow-sm"
                      : "bg-slate-100 text-slate-600 hover:bg-slate-200"
                  }`}
                >
                  {t}
                </button>
              );
            })}
          </div>

          {groupedByStudent.length === 0 ? (
            <div className="flex items-center gap-2 rounded-xl bg-emerald-50/70 px-4 py-10 text-sm font-medium text-emerald-800">
              <CheckCircle2 className="h-5 w-5 text-emerald-600" /> 조건에 맞는 지적 사항이
              없습니다.
            </div>
          ) : (
            <div className="space-y-3">
              {groupedByStudent.map((group) => {
                const isOpen = !collapsedStudents[group.studentLabel];
                const isDone = !!checkedStudents[group.studentLabel];
                const typeSummary = [
                  ...group.rows.reduce((acc, r) => {
                    acc.set(r.type, (acc.get(r.type) || 0) + r.count);
                    return acc;
                  }, new Map()),
                ];

                return (
                  <div
                    key={group.studentLabel}
                    className={`overflow-hidden rounded-2xl border bg-white transition ${
                      isDone
                        ? "border-emerald-200 bg-emerald-50/20 opacity-75"
                        : "border-slate-200/90"
                    }`}
                  >
                    <div className="flex flex-wrap items-center justify-between gap-2.5 border-b border-slate-100 bg-slate-50/80 px-4 py-3">
                      <div className="flex flex-wrap items-center gap-2">
                        <label
                          className="flex cursor-pointer items-center gap-1.5 rounded-lg bg-white px-2.5 py-1 text-xs font-semibold text-slate-700 ring-1 ring-slate-200 transition hover:bg-emerald-50"
                          onClick={(e) => e.stopPropagation()}
                        >
                          <input
                            type="checkbox"
                            checked={isDone}
                            onChange={(e) =>
                              setCheckedStudents((prev) => ({
                                ...prev,
                                [group.studentLabel]: e.target.checked,
                              }))
                            }
                            className="rounded accent-emerald-600"
                          />
                          확인 완료
                        </label>
                        <button
                          type="button"
                          onClick={() =>
                            setCollapsedStudents((prev) => ({
                              ...prev,
                              [group.studentLabel]: !prev[group.studentLabel],
                            }))
                          }
                          className="flex flex-wrap items-center gap-2 text-left"
                        >
                          {isOpen ? (
                            <ChevronDown className="h-4 w-4 text-slate-600" />
                          ) : (
                            <ChevronRight className="h-4 w-4 text-slate-600" />
                          )}
                          <span className="text-sm font-bold text-slate-900">
                            {group.studentLabel}
                          </span>
                          {group.errorCount > 0 && (
                            <span className="rounded-md bg-rose-100 px-2 py-0.5 text-xs font-semibold text-rose-700">
                              필수 수정 {group.errorCount}
                            </span>
                          )}
                          {group.warnCount > 0 && (
                            <span className="rounded-md bg-amber-100 px-2 py-0.5 text-xs font-semibold text-amber-800">
                              확인 권장 {group.warnCount}
                            </span>
                          )}
                        </button>
                      </div>

                      <div className="flex flex-wrap items-center gap-1.5">
                        {typeSummary.map(([type, cnt]) => (
                          <span
                            key={type}
                            className="rounded-full bg-white px-2.5 py-0.5 text-xs font-medium text-slate-600 ring-1 ring-slate-200"
                          >
                            {type} {cnt}
                          </span>
                        ))}
                        <button
                          type="button"
                          onClick={() => copyStudentSummary(group)}
                          className="ml-1 inline-flex items-center gap-1 rounded-lg border border-slate-200 bg-white px-2.5 py-1 text-xs font-semibold text-slate-700 transition hover:bg-slate-50"
                        >
                          {copiedStudent === group.studentLabel ? (
                            <>
                              <Check className="h-3.5 w-3.5 text-emerald-600" /> 복사됨
                            </>
                          ) : (
                            <>
                              <Copy className="h-3.5 w-3.5" /> 복사
                            </>
                          )}
                        </button>
                      </div>
                    </div>

                    {isOpen && (
                      <div className="divide-y divide-slate-100">
                        {group.rows.map((row) => {
                          const isError = row.level === "error";
                          const detailKey = `${group.studentLabel}::${row.key}`;
                          const detailOpen = isDetailOpen(detailKey);
                          const hasCtx = row.contexts.length > 0;
                          const badgeStyle =
                            SECTION_BADGE_INLINE[row.section] || SECTION_BADGE_INLINE.기타;

                          return (
                            <div
                              key={row.key}
                              className={`px-4 py-3 text-sm ${
                                isError ? "bg-rose-50/45" : "bg-amber-50/30"
                              }`}
                            >
                              <div className="flex flex-wrap items-center gap-2">
                                <AlertTriangle
                                  className={`h-4 w-4 shrink-0 ${
                                    isError ? "text-rose-500" : "text-amber-500"
                                  }`}
                                />
                                <span
                                  className="inline-flex min-w-[46px] items-center justify-center rounded-lg px-2.5 py-1 text-xs font-bold tracking-wide shadow-sm"
                                  style={badgeStyle}
                                >
                                  {row.section}
                                  {row.section === "교발" && row.subject && (
                                    <span className="ml-1 rounded bg-white/20 px-1.5 py-0.5 text-[11px]">
                                      {row.subject}
                                    </span>
                                  )}
                                </span>
                                <span
                                  className={`rounded-md px-2 py-0.5 text-xs font-semibold ${
                                    isError
                                      ? "bg-rose-100 text-rose-700"
                                      : "bg-amber-100 text-amber-800"
                                  }`}
                                >
                                  {row.type}
                                </span>
                                <span className="font-medium text-slate-900">
                                  {renderHighlightedContext(row.msg)}
                                </span>
                                {row.count > 1 && (
                                  <span className="rounded bg-slate-200/80 px-1.5 py-0.5 text-xs font-semibold text-slate-700">
                                    ×{row.count}
                                  </span>
                                )}
                                <span className="text-xs text-slate-500">
                                  {[...new Set(row.pages)].slice(0, 2).join(", ")}
                                </span>
                                {hasCtx && (
                                  <button
                                    type="button"
                                    onClick={() => toggleDetail(detailKey)}
                                    className="ml-auto text-xs font-semibold text-indigo-700 hover:underline"
                                  >
                                    {detailOpen ? "문맥 닫기" : "문맥 보기"}
                                  </button>
                                )}
                              </div>
                              {detailOpen && hasCtx && (
                                <div className="mt-2.5 space-y-1.5 pl-6 text-xs text-slate-700">
                                  {row.contexts.slice(0, 8).map((ctx, i) => (
                                    <div
                                      key={i}
                                      className="rounded-lg bg-white px-3 py-2 ring-1 ring-slate-200"
                                    >
                                      <span className="mr-2 font-semibold text-slate-500">
                                        {row.pages[i]}
                                      </span>
                                      {renderHighlightedContext(ctx)}
                                    </div>
                                  ))}
                                </div>
                              )}
                            </div>
                          );
                        })}
                      </div>
                    )}
                  </div>
                );
              })}
            </div>
          )}
        </section>
      </div>
    </div>
  );
}
