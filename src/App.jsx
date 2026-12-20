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
} from "lucide-react";

const RULES = {
  attendanceDays: 191,
  allowedDotPhrases: ["자율·자치/동아리/진로활동", "자율·자치"],
  allowedCenters: ["발명교육센터", "영재교육원"],
  replacements: [
    { find: "아주한마음운동회", replace: "가을 운동회", level: "error" },
    { find: "아주 한마음 운동회", replace: "가을 운동회", level: "error" },
    { find: "책마루 전시회", replace: "책 축제 또는 책 행사", level: "error" },
    { find: "커리어넷", replace: "진로 정보 사이트", level: "error" },
    { find: "롯데월드", replace: "기관/업체명 삭제 또는 순화", level: "error" },
    { find: "스크래치", replace: "블록형 코딩 도구", level: "warn" },
    { find: "엔트리", replace: "블록형 코딩 도구", level: "warn" },
    { find: "유튜브", replace: "동영상 플랫폼", level: "warn" },
    { find: "구글", replace: "포털사이트/검색엔진", level: "warn" },
    { find: "네이버", replace: "포털사이트", level: "warn" },
    { find: "캔바", replace: "디자인 제작 플랫폼", level: "warn" },
    { find: "패들렛", replace: "온라인 협업 도구", level: "warn" },
    { find: "카카오톡", replace: "메신저 서비스", level: "warn" },
    { find: "아이패드", replace: "태블릿PC", level: "warn" },
    { find: "MBTI", replace: "성격유형 검사", level: "warn" },
  ],
  typoRules: [
    { find: "가을운동회", replace: "가을 운동회", level: "warn" },
    { find: "성실히함", replace: "성실히 함", level: "warn" },
    { find: "되엇", replace: "되었", level: "error" },
    { find: "햇다", replace: "했다", level: "error" },
    { find: "헀다", replace: "했다", level: "error" },
    { find: "어떻해", replace: "어떻게", level: "error" },
    { find: "금새", replace: "금세", level: "warn" },
    { find: "몇일", replace: "며칠", level: "warn" },
    { find: "문안하다", replace: "무난하다", level: "warn" },
    { find: "역활", replace: "역할", level: "error" },
    { find: "의사소통능력", replace: "의사소통 능력", level: "warn" },
    { find: "자기주도적", replace: "자기 주도적", level: "warn" },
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

const SAMPLE_PAGES = [
  {
    page: "1(샘플)·2행",
    studentLabel: "1번 홍길동",
    hasCreativeHeader: true,
    rawCellText:
      "(쑥쑥 줄넘기반 : 방과후학교스포츠클럽) | 이상, 이하, 초과, 미만의 뜻을 설명함.  성실히함. 역할 분담을 잘함. 2학기 학급회장(2026.08.21.~2027.02.28.)으로 선출됨. 대응점·대응변·대응각의 성질을 이해하고, 이해하고, 발표함.",
    text: "(쑥쑥 줄넘기반 : 방과후학교스포츠클럽) | 이상, 이하, 초과, 미만의 뜻을 설명함. 성실히함. 역할 분담을 잘함. 2학기 학급회장(2026.08.21.~2027.02.28.)으로 선출됨. 대응점·대응변·대응각의 성질을 이해하고, 이해하고, 발표함.",
  },
];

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

async function extractSpreadsheetPages(file) {
  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, { type: "array" });
  const units = [];

  wb.SheetNames.forEach((sheetName, sheetIdx) => {
    const rows = XLSX.utils.sheet_to_json(wb.Sheets[sheetName], { header: 1, defval: "" });
    if (!rows.length) return;

    const sheetFlat = rows
      .map((r) => r.map((c) => String(c ?? "").trim()).join(" "))
      .join(" ");
    const hasCreativeHeader =
      /창의적\s*체험활동|자율·자치\/동아리\/진로활동/.test(sheetFlat);

    const headerSearchRows = rows.slice(0, 12);
    let noColIdx = -1;
    let nameColIdx = -1;
    let headerRowIdx = -1;

    headerSearchRows.forEach((row, idx) => {
      const cells = row.map((c) => String(c ?? "").replace(/\s+/g, " ").trim());
      const nIdx = cells.findIndex((h) => /^(번호|연번|no\.?)$/i.test(h));
      const mIdx = cells.findIndex((h) => /^(항목\s*)?(성명|이름)$/.test(h));
      if (nIdx !== -1 || mIdx !== -1) {
        headerRowIdx = idx;
        if (nIdx !== -1) noColIdx = nIdx;
        if (mIdx !== -1) nameColIdx = mIdx;
      }
    });

    let currentLabel = "번호미상";
    let currentRows = [];

    const flush = (rowNum) => {
      if (!currentRows.length) return;
      const joined = currentRows.join(" | ");
      const rawCellText = stripWatermark(joined);
      const text = normalizeCommaSpacing(rawCellText);
      units.push({
        page: `${sheetIdx + 1}(${sheetName})·${rowNum}행`,
        studentLabel: currentLabel,
        hasCreativeHeader,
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
          /^(자율·자치\/동아리\/진로활동|봉사활동\s*실적|수업\s*일수|결석\s*일수|지각|조퇴|결과|특기사항)$/.test(
            c.replace(/\s+/g, " ").trim()
          )
        )
      ) {
        return;
      }

      const rawNo = noColIdx !== -1 ? cells[noColIdx] : cells[0];
      const rawName = nameColIdx !== -1 ? cells[nameColIdx] : "";
      const noMatch = String(rawNo || "").match(/^(\d{1,2})(?:번)?$/);
      const line = cells.filter(Boolean).join(" | ");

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
        rawCellText: "",
        text: "__MISSING_CREATIVE_HEADER__",
      });
    }
  });

  return units.length
    ? units
    : [
        {
          page: "1(Sheet1)",
          studentLabel: "번호미상",
          hasCreativeHeader: true,
          rawCellText: "",
          text: "",
        },
      ];
}

function inspectPages(pages) {
  const issues = [];
  let hasSportsClubAnywhere = false;

  pages.forEach(({ page, studentLabel = "번호미상", rawCellText = "", text: rawText }) => {
    if (!rawText) return;

    if (rawText === "__MISSING_CREATIVE_HEADER__") {
      issues.push({
        page,
        studentLabel: "전체",
        type: "창체",
        level: "warn",
        msg: "창의적 체험활동 헤더 미확인",
      });
      return;
    }

    const text = normalizeCommaSpacing(stripWatermark(rawText));
    const cellSource = rawCellText || text;

    if (text.includes("스포츠클럽") || text.includes("방과후학교스포츠클럽")) {
      hasSportsClubAnywhere = true;
    }

    const dayMatches = [...text.matchAll(/(?:출석|수업)\s*일수[^\d-]{0,10}(-?\d{1,3})\s*일/g)];
    dayMatches.forEach((m) => {
      const n = Number(m[1]);
      if (n !== RULES.attendanceDays) {
        issues.push({
          page,
          studentLabel,
          type: "출결",
          level: "error",
          msg:
            n < 0 || n === 0
              ? `비정상 출석일수 ${n}일 (기준 ${RULES.attendanceDays}일)`
              : `출석일수 ${n}일 (기준 ${RULES.attendanceDays}일)`,
        });
      }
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
        issues.push({
          page,
          studentLabel,
          type: "기간표기",
          level: "error",
          msg: `'${m[0].trim()}' → '(${fixed})'로 수정`,
        });
      });
    } else if (text.includes("~")) {
      issues.push({
        page,
        studentLabel,
        type: "기간표기",
        level: "error",
        msg: "물결표(~) 발견 → (2026.03.01.-2026.08.20.) 형식으로 수정",
      });
    }

    RULES.replacements.forEach(({ find, replace, level }) => {
      if (text.includes(find)) {
        issues.push({
          page,
          studentLabel,
          type: "용어",
          level,
          msg: `'${find}' → '${replace}'`,
        });
      }
    });

    RULES.typoRules.forEach(({ find, replace, level }) => {
      if (text.includes(find)) {
        issues.push({
          page,
          studentLabel,
          type: "오타/띄어쓰기",
          level,
          msg: `'${find}' → '${replace}'`,
        });
      }
    });

    const doubleSpaceMatches = [...cellSource.matchAll(/([^\s|]{1,12})[ \t]{2,}([^\s|]{1,12})/g)];
    if (doubleSpaceMatches.length > 0) {
      const first = doubleSpaceMatches[0];
      const examples = [
        ...new Set(doubleSpaceMatches.map((m) => `${m[1]}  ${m[2]}`)),
      ]
        .slice(0, 3)
        .join(", ");
      const ctxStart = Math.max(0, first.index - 30);
      const ctxEnd = Math.min(cellSource.length, first.index + first[0].length + 30);
      issues.push({
        page,
        studentLabel,
        type: "오타/띄어쓰기",
        level: "warn",
        msg: `연속 공백(띄어쓰기 2번 이상): ${examples}`,
        context: `…${cellSource.slice(ctxStart, ctxEnd).trim()}…`,
      });
    }

    const spacePunctMatches = [...cellSource.matchAll(/([가-힣0-9])\s+([,.)])(?![|])/g)];
    if (spacePunctMatches.length > 0) {
      const firstMatch = spacePunctMatches[0];
      const examples = [
        ...new Set(spacePunctMatches.map((m) => `${m[1]} ${m[2]}`)),
      ]
        .slice(0, 3)
        .join(", ");
      const ctxStart = Math.max(0, firstMatch.index - 35);
      const ctxEnd = Math.min(cellSource.length, firstMatch.index + firstMatch[0].length + 35);
      const ctx = `…${cellSource.slice(ctxStart, ctxEnd).trim()}…`;
      issues.push({
        page,
        studentLabel,
        type: "오타/띄어쓰기",
        level: "warn",
        msg: `문장부호 앞 불필요한 공백 (${examples})`,
        context: ctx,
      });
    }

    if (/\.\.{2,}/.test(text)) {
      issues.push({
        page,
        studentLabel,
        type: "오타/띄어쓰기",
        level: "warn",
        msg: "연속 마침표(..) 발견",
      });
    }

    RULES.realPeople.forEach((person) => {
      if (text.includes(person)) {
        issues.push({
          page,
          studentLabel,
          type: "인물명",
          level: "error",
          msg: `실존 인물명: '${person}'`,
        });
      }
    });

    const cleaned = text.replace(/\d{4}[-./]\d{1,2}[-./]\d{1,2}/g, "");
    const specials = cleaned.match(/[°×÷±*=<>@#$%^&`]/g);
    if (specials) {
      issues.push({
        page,
        studentLabel,
        type: "특수문자",
        level: "error",
        msg: `특수문자: ${[...new Set(specials)].join(" ")}`,
      });
    }

    const dotTargetText = stripAllowedDotPhrases(cleaned);
    const dotTokenMatches = [
      ...dotTargetText.matchAll(/[^\s|.,()[\]"'“”‘’]*[·ㆍ•∙﹒][^\s|.,()[\]"'“”‘’]*/g),
    ];
    dotTokenMatches.forEach((m) => {
      const token = m[0].trim();
      if (!token) return;
      const start = Math.max(0, m.index - 12);
      const end = Math.min(dotTargetText.length, m.index + token.length + 12);
      const context = dotTargetText.slice(start, end).trim();
      issues.push({
        page,
        studentLabel,
        type: "기호",
        level: "error",
        msg: `가운뎃점 필수 수정: '${token}'`,
        context: `…${context}…`,
      });
    });

    text.split(/[.!?|]/).forEach((rawSent) => {
      const sent = rawSent.trim();
      if (!sent || !sent.includes(",")) return;
      if (isSimpleListSentence(sent)) return;

      const clauseMatches = [...sent.matchAll(CLAUSE_COMMA_REGEX)];
      if (clauseMatches.length >= 1) {
        const examples = [...new Set(clauseMatches.map((m) => `${m[1]},`))].join(" ");
        issues.push({
          page,
          studentLabel,
          type: "문체",
          level: "warn",
          msg: `절 연결 쉼표(${examples}) → 쉼표 제거 권장`,
          context: sent,
        });
      }
    });
  });

  const studentUnits = pages.filter((p) => p.text !== "__MISSING_CREATIVE_HEADER__");
  if (studentUnits.length > 0 && !hasSportsClubAnywhere) {
    const scope =
      studentUnits.length === 1 ? String(studentUnits[0].page) : `1~${studentUnits.length}단위`;
    issues.unshift({
      page: scope,
      studentLabel: "전체",
      type: "창체",
      level: "warn",
      msg: "스포츠클럽 기재 없음",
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
    const key = `${it.level}::${it.type}::${it.msg}`;
    if (!map.has(key)) {
      map.set(key, {
        key,
        level: it.level,
        type: it.type,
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
  const [pages, setPages] = useState(SAMPLE_PAGES);
  const [query, setQuery] = useState("");
  const [levelFilter, setLevelFilter] = useState("all");
  const [typeFilter, setTypeFilter] = useState("전체");
  const [selectedStudent, setSelectedStudent] = useState("전체");
  const [collapsedStudents, setCollapsedStudents] = useState({});
  const [openDetails, setOpenDetails] = useState({});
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
        !`${it.studentLabel} ${it.page} ${it.type} ${it.msg} ${it.context || ""}`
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
      ...group.rows.map(
        (r) => `- [${r.type}] ${r.msg}${r.count > 1 ? ` (×${r.count})` : ""}`
      ),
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
      const extracted = await extractSpreadsheetPages(file);
      setFileName(file.name);
      setPages(extracted);
      setLevelFilter("all");
      setTypeFilter("전체");
      setSelectedStudent("전체");
      setCollapsedStudents({});
      setOpenDetails({});
      setCheckedStudents({});
    } finally {
      setLoading(false);
    }
  };

  const downloadCsv = (sourceIssues, suffix) => {
    const rows = [
      ["번호/이름", "시트/행", "구분", "심각도", "내용", "문맥"],
      ...sourceIssues.map((i) => [
        i.studentLabel,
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
                생기부 종합일람표 점검기
              </h1>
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
                나이스(NEIS)에서 엑셀(.xlsx, .xls) 파일로 내려받아 올려 주세요.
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
                setPages(SAMPLE_PAGES);
                setLevelFilter("all");
                setTypeFilter("전체");
                setSelectedStudent("전체");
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
                placeholder="번호·이름, 오타·띄어쓰기, 가운뎃점 검색..."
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
                          const detailOpen = !!openDetails[detailKey];
                          const hasCtx = row.contexts.length > 0;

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
                                  className={`rounded-md px-2 py-0.5 text-xs font-semibold ${
                                    isError
                                      ? "bg-rose-100 text-rose-700"
                                      : "bg-amber-100 text-amber-800"
                                  }`}
                                >
                                  {row.type}
                                </span>
                                <span className="font-medium text-slate-900">{row.msg}</span>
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
                                    onClick={() =>
                                      setOpenDetails((prev) => ({
                                        ...prev,
                                        [detailKey]: !detailOpen,
                                      }))
                                    }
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
                                      {ctx}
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
}  ShieldCheck,
  FileSpreadsheet,
  Copy,
  Check,
} from "lucide-react";

const RULES = {
  attendanceDays: 191,
  allowedDotPhrases: ["자율·자치/동아리/진로활동", "자율·자치"],
  allowedCenters: ["발명교육센터", "영재교육원"],
  replacements: [
    { find: "아주한마음운동회", replace: "가을운동회", level: "error" },
    { find: "아주 한마음 운동회", replace: "가을운동회", level: "error" },
    { find: "책마루 전시회", replace: "책 축제 또는 책 행사", level: "error" },
    { find: "커리어넷", replace: "진로 정보 사이트", level: "error" },
    { find: "롯데월드", replace: "기관/업체명 삭제 또는 순화", level: "error" },
    { find: "스크래치", replace: "블록형 코딩 도구", level: "warn" },
    { find: "엔트리", replace: "블록형 코딩 도구", level: "warn" },
    { find: "유튜브", replace: "동영상 플랫폼", level: "warn" },
    { find: "구글", replace: "포털사이트/검색엔진", level: "warn" },
    { find: "네이버", replace: "포털사이트", level: "warn" },
    { find: "캔바", replace: "디자인 제작 플랫폼", level: "warn" },
    { find: "패들렛", replace: "온라인 협업 도구", level: "warn" },
    { find: "카카오톡", replace: "메신저 서비스", level: "warn" },
    { find: "아이패드", replace: "태블릿PC", level: "warn" },
    { find: "MBTI", replace: "성격유형 검사", level: "warn" },
  ],
  typoRules: [
    { find: "성실히함", replace: "성실히 함", level: "warn" },
    { find: "되엇", replace: "되었", level: "error" },
    { find: "햇다", replace: "했다", level: "error" },
    { find: "헀다", replace: "했다", level: "error" },
    { find: "어떻해", replace: "어떻게", level: "error" },
    { find: "금새", replace: "금세", level: "warn" },
    { find: "몇일", replace: "며칠", level: "warn" },
    { find: "문안하다", replace: "무난하다", level: "warn" },
    { find: "역활", replace: "역할", level: "error" },
    { find: "의사소통능력", replace: "의사소통 능력", level: "warn" },
    { find: "자기주도적", replace: "자기 주도적", level: "warn" },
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

const SAMPLE_PAGES = [
  {
    page: "1(샘플)·2행",
    studentLabel: "1번 홍길동",
    hasCreativeHeader: true,
    rawCellText:
      "(쑥쑥 줄넘기반 : 방과후학교스포츠클럽) | 이상, 이하, 초과, 미만의 뜻을 설명함.  성실히함. 역할 분담을 잘함. 2학기 학급회장(2026.08.21.~2027.02.28.)으로 선출됨. 대응점·대응변·대응각의 성질을 이해하고, 이해하고, 발표함.",
    text: "(쑥쑥 줄넘기반 : 방과후학교스포츠클럽) | 이상, 이하, 초과, 미만의 뜻을 설명함. 성실히함. 역할 분담을 잘함. 2학기 학급회장(2026.08.21.~2027.02.28.)으로 선출됨. 대응점·대응변·대응각의 성질을 이해하고, 이해하고, 발표함.",
  },
];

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

async function extractSpreadsheetPages(file) {
  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, { type: "array" });
  const units = [];

  wb.SheetNames.forEach((sheetName, sheetIdx) => {
    const rows = XLSX.utils.sheet_to_json(wb.Sheets[sheetName], { header: 1, defval: "" });
    if (!rows.length) return;

    const sheetFlat = rows
      .map((r) => r.map((c) => String(c ?? "").trim()).join(" "))
      .join(" ");
    const hasCreativeHeader =
      /창의적\s*체험활동|자율·자치\/동아리\/진로활동/.test(sheetFlat);

    const headerSearchRows = rows.slice(0, 12);
    let noColIdx = -1;
    let nameColIdx = -1;
    let headerRowIdx = -1;

    headerSearchRows.forEach((row, idx) => {
      const cells = row.map((c) => String(c ?? "").replace(/\s+/g, " ").trim());
      const nIdx = cells.findIndex((h) => /^(번호|연번|no\.?)$/i.test(h));
      const mIdx = cells.findIndex((h) => /^(항목\s*)?(성명|이름)$/.test(h));
      if (nIdx !== -1 || mIdx !== -1) {
        headerRowIdx = idx;
        if (nIdx !== -1) noColIdx = nIdx;
        if (mIdx !== -1) nameColIdx = mIdx;
      }
    });

    let currentLabel = "번호미상";
    let currentRows = [];

    const flush = (rowNum) => {
      if (!currentRows.length) return;
      const joined = currentRows.join(" | ");
      const rawCellText = stripWatermark(joined);
      const text = normalizeCommaSpacing(rawCellText);
      units.push({
        page: `${sheetIdx + 1}(${sheetName})·${rowNum}행`,
        studentLabel: currentLabel,
        hasCreativeHeader,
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
          /^(자율·자치\/동아리\/진로활동|봉사활동\s*실적|수업\s*일수|결석\s*일수|지각|조퇴|결과|특기사항)$/.test(
            c.replace(/\s+/g, " ").trim()
          )
        )
      ) {
        return;
      }

      const rawNo = noColIdx !== -1 ? cells[noColIdx] : cells[0];
      const rawName = nameColIdx !== -1 ? cells[nameColIdx] : "";
      const noMatch = String(rawNo || "").match(/^(\d{1,2})(?:번)?$/);
      const line = cells.filter(Boolean).join(" | ");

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
        rawCellText: "",
        text: "__MISSING_CREATIVE_HEADER__",
      });
    }
  });

  return units.length
    ? units
    : [
        {
          page: "1(Sheet1)",
          studentLabel: "번호미상",
          hasCreativeHeader: true,
          rawCellText: "",
          text: "",
        },
      ];
}

function inspectPages(pages) {
  const issues = [];
  let hasSportsClubAnywhere = false;

  pages.forEach(({ page, studentLabel = "번호미상", rawCellText = "", text: rawText }) => {
    if (!rawText) return;

    if (rawText === "__MISSING_CREATIVE_HEADER__") {
      issues.push({
        page,
        studentLabel: "전체",
        type: "창체",
        level: "warn",
        msg: "창의적 체험활동 헤더 미확인",
      });
      return;
    }

    const text = normalizeCommaSpacing(stripWatermark(rawText));
    const cellSource = rawCellText || text;

    if (text.includes("스포츠클럽") || text.includes("방과후학교스포츠클럽")) {
      hasSportsClubAnywhere = true;
    }

    const dayMatches = [...text.matchAll(/(?:출석|수업)\s*일수[^\d-]{0,10}(-?\d{1,3})\s*일/g)];
    dayMatches.forEach((m) => {
      const n = Number(m[1]);
      if (n !== RULES.attendanceDays) {
        issues.push({
          page,
          studentLabel,
          type: "출결",
          level: "error",
          msg:
            n < 0 || n === 0
              ? `비정상 출석일수 ${n}일 (기준 ${RULES.attendanceDays}일)`
              : `출석일수 ${n}일 (기준 ${RULES.attendanceDays}일)`,
        });
      }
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
        issues.push({
          page,
          studentLabel,
          type: "기간표기",
          level: "error",
          msg: `'${m[0].trim()}' → '(${fixed})'`,
        });
      });
    } else if (text.includes("~")) {
      issues.push({
        page,
        studentLabel,
        type: "기간표기",
        level: "error",
        msg: "물결표(~) 발견 → (2026.03.01.-2026.08.20.) 형식 권장",
      });
    }

    RULES.replacements.forEach(({ find, replace, level }) => {
      if (text.includes(find)) {
        issues.push({
          page,
          studentLabel,
          type: "용어",
          level,
          msg: `'${find}' → '${replace}'`,
        });
      }
    });

    RULES.typoRules.forEach(({ find, replace, level }) => {
      if (text.includes(find)) {
        issues.push({
          page,
          studentLabel,
          type: "오타/띄어쓰기",
          level,
          msg: `'${find}' → '${replace}'`,
        });
      }
    });

    // 연속 공백(띄어쓰기 2번 이상) 탐지
    const doubleSpaceMatches = [...cellSource.matchAll(/([^\s|]{1,12})[ \t]{2,}([^\s|]{1,12})/g)];
    if (doubleSpaceMatches.length > 0) {
      const first = doubleSpaceMatches[0];
      const examples = [
        ...new Set(doubleSpaceMatches.map((m) => `${m[1]}  ${m[2]}`)),
      ]
        .slice(0, 3)
        .join(", ");
      const ctxStart = Math.max(0, first.index - 30);
      const ctxEnd = Math.min(cellSource.length, first.index + first[0].length + 30);
      issues.push({
        page,
        studentLabel,
        type: "오타/띄어쓰기",
        level: "warn",
        msg: `연속 공백(띄어쓰기 2번 이상): ${examples}`,
        context: `…${cellSource.slice(ctxStart, ctxEnd).trim()}…`,
      });
    }

    const spacePunctMatches = [...cellSource.matchAll(/([가-힣0-9])\s+([,.)])(?![|])/g)];
    if (spacePunctMatches.length > 0) {
      const firstMatch = spacePunctMatches[0];
      const examples = [
        ...new Set(spacePunctMatches.map((m) => `${m[1]} ${m[2]}`)),
      ]
        .slice(0, 3)
        .join(", ");
      const ctxStart = Math.max(0, firstMatch.index - 35);
      const ctxEnd = Math.min(cellSource.length, firstMatch.index + firstMatch[0].length + 35);
      const ctx = `…${cellSource.slice(ctxStart, ctxEnd).trim()}…`;
      issues.push({
        page,
        studentLabel,
        type: "오타/띄어쓰기",
        level: "warn",
        msg: `문장부호 앞 불필요한 공백 (${examples})`,
        context: ctx,
      });
    }

    if (/\.\.{2,}/.test(text)) {
      issues.push({
        page,
        studentLabel,
        type: "오타/띄어쓰기",
        level: "warn",
        msg: "연속 마침표(..) 발견",
      });
    }

    RULES.realPeople.forEach((person) => {
      if (text.includes(person)) {
        issues.push({
          page,
          studentLabel,
          type: "인물명",
          level: "error",
          msg: `실존 인물명: '${person}'`,
        });
      }
    });

    const cleaned = text.replace(/\d{4}[-./]\d{1,2}[-./]\d{1,2}/g, "");
    const specials = cleaned.match(/[°×÷±*=<>@#$%^&`]/g);
    if (specials) {
      issues.push({
        page,
        studentLabel,
        type: "특수문자",
        level: "error",
        msg: `특수문자: ${[...new Set(specials)].join(" ")}`,
      });
    }

    // 가운뎃점 계열: 필수 수정(error)
    const dotTargetText = stripAllowedDotPhrases(cleaned);
    const dotTokenMatches = [
      ...dotTargetText.matchAll(/[^\s|.,()[\]"'“”‘’]*[·ㆍ•∙﹒][^\s|.,()[\]"'“”‘’]*/g),
    ];
    dotTokenMatches.forEach((m) => {
      const token = m[0].trim();
      if (!token) return;
      const start = Math.max(0, m.index - 12);
      const end = Math.min(dotTargetText.length, m.index + token.length + 12);
      const context = dotTargetText.slice(start, end).trim();
      issues.push({
        page,
        studentLabel,
        type: "기호",
        level: "error",
        msg: `가운뎃점 필수 수정: '${token}'`,
        context: `…${context}…`,
      });
    });

    text.split(/[.!?|]/).forEach((rawSent) => {
      const sent = rawSent.trim();
      if (!sent || !sent.includes(",")) return;
      if (isSimpleListSentence(sent)) return;

      const clauseMatches = [...sent.matchAll(CLAUSE_COMMA_REGEX)];
      if (clauseMatches.length >= 1) {
        const examples = [...new Set(clauseMatches.map((m) => `${m[1]},`))].join(" ");
        issues.push({
          page,
          studentLabel,
          type: "문체",
          level: "warn",
          msg: `절 연결 쉼표(${examples}) → 쉼표 제거 권장`,
          context: sent,
        });
      }
    });
  });

  const studentUnits = pages.filter((p) => p.text !== "__MISSING_CREATIVE_HEADER__");
  if (studentUnits.length > 0 && !hasSportsClubAnywhere) {
    const scope =
      studentUnits.length === 1 ? String(studentUnits[0].page) : `1~${studentUnits.length}단위`;
    issues.unshift({
      page: scope,
      studentLabel: "전체",
      type: "창체",
      level: "warn",
      msg: "스포츠클럽 기재 없음",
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
    const key = `${it.level}::${it.type}::${it.msg}`;
    if (!map.has(key)) {
      map.set(key, {
        key,
        level: it.level,
        type: it.type,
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
  const [pages, setPages] = useState(SAMPLE_PAGES);
  const [query, setQuery] = useState("");
  const [levelFilter, setLevelFilter] = useState("all");
  const [typeFilter, setTypeFilter] = useState("전체");
  const [selectedStudent, setSelectedStudent] = useState("전체");
  const [collapsedStudents, setCollapsedStudents] = useState({});
  const [openDetails, setOpenDetails] = useState({});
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
        !`${it.studentLabel} ${it.page} ${it.type} ${it.msg} ${it.context || ""}`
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
      ...group.rows.map(
        (r) => `- [${r.type}] ${r.msg}${r.count > 1 ? ` (×${r.count})` : ""}`
      ),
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
      const extracted = await extractSpreadsheetPages(file);
      setFileName(file.name);
      setPages(extracted);
      setLevelFilter("all");
      setTypeFilter("전체");
      setSelectedStudent("전체");
      setCollapsedStudents({});
      setOpenDetails({});
      setCheckedStudents({});
    } finally {
      setLoading(false);
    }
  };

  const downloadCsv = (sourceIssues, suffix) => {
    const rows = [
      ["번호/이름", "시트/행", "구분", "심각도", "내용", "문맥"],
      ...sourceIssues.map((i) => [
        i.studentLabel,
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
                생기부 종합일람표 점검기
              </h1>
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
                나이스(NEIS)에서 엑셀(.xlsx, .xls) 파일로 내려받아 올려 주세요.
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
                setPages(SAMPLE_PAGES);
                setLevelFilter("all");
                setTypeFilter("전체");
                setSelectedStudent("전체");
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
                placeholder="번호·이름, 오타·띄어쓰기, 가운뎃점 검색..."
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
                          const detailOpen = !!openDetails[detailKey];
                          const hasCtx = row.contexts.length > 0;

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
                                  className={`rounded-md px-2 py-0.5 text-xs font-semibold ${
                                    isError
                                      ? "bg-rose-100 text-rose-700"
                                      : "bg-amber-100 text-amber-800"
                                  }`}
                                >
                                  {row.type}
                                </span>
                                <span className="font-medium text-slate-900">{row.msg}</span>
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
                                    onClick={() =>
                                      setOpenDetails((prev) => ({
                                        ...prev,
                                        [detailKey]: !detailOpen,
                                      }))
                                    }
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
                                      {ctx}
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
