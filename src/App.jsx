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
} from "lucide-react";

const RULES = {
  attendanceDays: 191,
  allowedDotPhrases: ["자율·자치/동아리/진로활동", "자율·자치"],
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
    { find: "성실히함", replace: "성실히 함", level: "warn" },
    { find: "잘함", replace: "잘 함", level: "warn" },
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
    page: "1(샘플)",
    studentLabel: "1번 홍길동",
    text: "이상, 이하, 초과, 미만의 뜻을 설명함. 성실히함. 역활 분담을 잘함. 친구를 돕고, 발표에 참여함. 자율·자치/동아리/진로활동. 2학기 학급회장(2026.08.21.~2027.02.28.)으로 선출됨. 선율·리듬·화음 등 음악적 요소를 익히고 선동열·이승엽 선수를 조사함.",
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

    const headerRow = rows[0].map((c) => String(c ?? "").trim());
    const noColIdx = headerRow.findIndex((h) => /^(번호|연번|no\.?)$/i.test(h));
    const nameColIdx = headerRow.findIndex((h) => /^(성명|이름)$/.test(h));

    let currentLabel = "번호미상";
    let currentRows = [];

    const flush = (rowNum) => {
      if (!currentRows.length) return;
      const text = normalizeCommaSpacing(stripWatermark(currentRows.join(" . ")));
      units.push({
        page: `${sheetIdx + 1}(${sheetName})·${rowNum}행`,
        studentLabel: currentLabel,
        text,
      });
    };

    rows.forEach((row, rIdx) => {
      if (rIdx === 0 && (noColIdx !== -1 || nameColIdx !== -1)) return;
      const cells = row.map((c) => String(c ?? "").trim());
      if (!cells.some(Boolean)) return;

      const rawNo = noColIdx !== -1 ? cells[noColIdx] : cells[0];
      const rawName = nameColIdx !== -1 ? cells[nameColIdx] : "";
      const noMatch = String(rawNo || "").match(/^(\d{1,2})(?:번)?$/);
      const line = cells.filter(Boolean).join(" | ");

      if (noMatch) {
        flush(rIdx + 1);
        const noStr = `${Number(noMatch[1])}번`;
        currentLabel = rawName ? `${noStr} ${rawName}` : noStr;
        currentRows = [line];
      } else {
        if (rawName && currentLabel && !currentLabel.includes(" ")) {
          currentLabel = `${currentLabel} ${rawName}`;
        }
        currentRows.push(line);
      }
    });
    flush(rows.length);
  });

  return units.length ? units : [{ page: "1(Sheet1)", studentLabel: "번호미상", text: "" }];
}

function inspectPages(pages) {
  const issues = [];
  let hasSportsClubAnywhere = false;

  pages.forEach(({ page, studentLabel = "번호미상", text: rawText }) => {
    if (!rawText) return;
    const text = normalizeCommaSpacing(stripWatermark(rawText));

    if (text.includes("스포츠클럽")) {
      hasSportsClubAnywhere = true;
    }

    const dayMatches = [...text.matchAll(/(?:출석|수업)\s*일수[^\d]{0,10}(\d{2,3})\s*일/g)];
    dayMatches.forEach((m) => {
      const n = Number(m[1]);
      if (n !== RULES.attendanceDays) {
        issues.push({
          page,
          studentLabel,
          type: "출결",
          level: "error",
          msg: `출석일수 ${n}일 (기준 ${RULES.attendanceDays}일)`,
        });
      }
    });

    ["자율", "동아리"].forEach((area) => {
      if (!text.includes(area)) {
        issues.push({
          page,
          studentLabel,
          type: "창체",
          level: "warn",
          msg: `창체 '${area}' 항목 미확인`,
        });
      }
    });

    if (text.includes("스포츠클럽") && /(참여함|활동함|노력함|우수|태도)/.test(text)) {
      issues.push({
        page,
        studentLabel,
        type: "창체",
        level: "warn",
        msg: "스포츠클럽에 클럽명 외 서술 내용 포함 가능성",
      });
    }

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

    if (/\s+[,.)]/.test(rawText)) {
      issues.push({
        page,
        studentLabel,
        type: "오타/띄어쓰기",
        level: "warn",
        msg: "문장부호 앞 불필요한 공백 발견",
        context: rawText.slice(0, 120),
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
        level: "warn",
        msg: `'${token}'`,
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

  if (pages.length > 0 && !hasSportsClubAnywhere) {
    const scope = pages.length === 1 ? String(pages[0].page) : `1~${pages.length}단위`;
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
  "오타/띄어쓰기",
  "문체",
  "기간표기",
  "용어",
  "인물명",
  "특수문자",
  "기호",
  "창체",
  "출결",
];

export default function App() {
  const [fileName, setFileName] = useState("샘플 데이터");
  const [pages, setPages] = useState(SAMPLE_PAGES);
  const [query, setQuery] = useState("");
  const [levelFilter, setLevelFilter] = useState("all");
  const [typeFilter, setTypeFilter] = useState("전체");
  const [groupSimilar, setGroupSimilar] = useState(false);
  const [expandedKeys, setExpandedKeys] = useState({});
  const [loading, setLoading] = useState(false);

  const issues = useMemo(() => inspectPages(pages), [pages]);

  const filtered = useMemo(() => {
    const q = query.trim().toLowerCase();
    return issues.filter((it) => {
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
  }, [issues, levelFilter, typeFilter, query]);

  const displayRows = useMemo(() => {
    if (!groupSimilar) {
      return filtered.map((it, idx) => ({
        key: `single-${idx}`,
        level: it.level,
        type: it.type,
        msg: it.msg,
        studentLabels: [it.studentLabel],
        pages: [it.page],
        contexts: it.context ? [it.context] : [],
        count: 1,
      }));
    }
    const map = new Map();
    filtered.forEach((it) => {
      const key = `${it.level}::${it.type}::${it.msg}`;
      if (!map.has(key)) {
        map.set(key, {
          key,
          level: it.level,
          type: it.type,
          msg: it.msg,
          studentLabels: [],
          pages: [],
          contexts: [],
          count: 0,
        });
      }
      const entry = map.get(key);
      entry.studentLabels.push(it.studentLabel);
      entry.pages.push(it.page);
      if (it.context) entry.contexts.push(it.context);
      entry.count += 1;
    });
    return [...map.values()];
  }, [filtered, groupSimilar]);

  const toggleExpand = (key) => {
    setExpandedKeys((prev) => ({ ...prev, [key]: !prev[key] }));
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
      setExpandedKeys({});
    } finally {
      setLoading(false);
    }
  };

  const downloadCsv = () => {
    const rows = [
      ["번호/이름", "시트/행", "구분", "심각도", "내용", "문맥"],
      ...issues.map((i) => [i.studentLabel, i.page, i.type, i.level, i.msg, i.context || ""]),
    ];
    const csv =
      "\uFEFF" +
      rows.map((r) => r.map((c) => `"${String(c).replace(/"/g, '""')}"`).join(",")).join("\n");
    const blob = new Blob([csv], { type: "text/csv;charset=utf-8;" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = `${fileName.replace(/\.(xlsx|xls|csv)$/i, "")}_점검결과.csv`;
    a.click();
    URL.revokeObjectURL(url);
  };

  const errorCount = issues.filter((i) => i.level === "error").length;
  const warnCount = issues.filter((i) => i.level === "warn").length;

  return (
    <div className="min-h-screen bg-slate-100/80 px-4 py-6 text-slate-900">
      <div className="mx-auto max-w-6xl space-y-4">
        <header className="flex flex-wrap items-center justify-between gap-3 rounded-2xl border border-slate-200 bg-white px-5 py-4 shadow-sm">
          <div className="space-y-1.5">
            <h1 className="text-lg font-bold tracking-tight">서울아주초 생기부 종합일람표 점검기</h1>
            <p className="text-xs text-slate-500">
              로컬 브라우저 처리 · <span className="font-medium text-slate-700">{fileName}</span> (
              {pages.length}단위 · 표시 {displayRows.length}건)
            </p>
            <div className="flex flex-wrap gap-1.5">
              <div className="inline-flex items-center gap-1.5 rounded-lg bg-emerald-50 px-2.5 py-1 text-xs font-medium text-emerald-800 ring-1 ring-emerald-200">
                <ShieldCheck className="h-3.5 w-3.5 shrink-0" />
                이름하고 번호는 저장하지 않는다.
              </div>
              <div className="inline-flex items-center gap-1.5 rounded-lg bg-blue-50 px-2.5 py-1 text-xs font-medium text-blue-800 ring-1 ring-blue-200">
                <FileSpreadsheet className="h-3.5 w-3.5 shrink-0" />
                정확한 점검을 위해 나이스(NEIS)에서 엑셀(.xlsx, .xls) 파일로 내려받아 올려주세요.
              </div>
            </div>
          </div>
          <div className="flex flex-wrap gap-2">
            <label className="flex cursor-pointer items-center gap-1.5 rounded-xl bg-blue-600 px-3.5 py-2 text-sm font-medium text-white hover:bg-blue-700">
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
              }}
              className="flex items-center gap-1.5 rounded-xl border border-slate-200 bg-white px-3 py-2 text-sm hover:bg-slate-50"
            >
              <RotateCcw className="h-4 w-4" /> 샘플
            </button>
            <button
              onClick={downloadCsv}
              className="flex items-center gap-1.5 rounded-xl border border-slate-200 bg-white px-3 py-2 text-sm hover:bg-slate-50"
            >
              <Download className="h-4 w-4" /> CSV
            </button>
          </div>
        </header>

        <div className="grid grid-cols-3 gap-3">
          <button
            onClick={() => setLevelFilter("all")}
            className={`rounded-xl border bg-white p-4 text-left shadow-sm transition ${
              levelFilter === "all" ? "border-slate-900 ring-1 ring-slate-900" : "border-slate-200"
            }`}
          >
            <div className="text-xs font-medium text-slate-500">전체 지적</div>
            <div className="mt-1 text-2xl font-bold">{issues.length}건</div>
          </button>
          <button
            onClick={() => setLevelFilter((v) => (v === "error" ? "all" : "error"))}
            className={`rounded-xl border bg-white p-4 text-left shadow-sm transition ${
              levelFilter === "error" ? "border-red-600 ring-1 ring-red-600" : "border-slate-200"
            }`}
          >
            <div className="text-xs font-medium text-red-600">필수 수정(오류)</div>
            <div className="mt-1 text-2xl font-bold text-red-600">{errorCount}건</div>
          </button>
          <button
            onClick={() => setLevelFilter((v) => (v === "warn" ? "all" : "warn"))}
            className={`rounded-xl border bg-white p-4 text-left shadow-sm transition ${
              levelFilter === "warn" ? "border-amber-500 ring-1 ring-amber-500" : "border-slate-200"
            }`}
          >
            <div className="text-xs font-medium text-amber-600">확인 권장(경고)</div>
            <div className="mt-1 text-2xl font-bold text-amber-600">{warnCount}건</div>
          </button>
        </div>

        <section className="rounded-2xl border border-slate-200 bg-white p-4 shadow-sm">
          <div className="mb-3 flex flex-wrap items-center gap-2">
            <div className="flex min-w-[220px] flex-1 items-center gap-2 rounded-xl border border-slate-200 px-3 py-1.5">
              <Search className="h-4 w-4 text-slate-400" />
              <input
                value={query}
                onChange={(e) => setQuery(e.target.value)}
                placeholder="번호·이름, 시트/행, 오타·띄어쓰기, 가운뎃점 검색..."
                className="w-full bg-transparent text-sm outline-none"
              />
            </div>
            <label className="flex cursor-pointer items-center gap-1.5 rounded-xl border border-slate-200 px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50">
              <input
                type="checkbox"
                checked={groupSimilar}
                onChange={(e) => setGroupSimilar(e.target.checked)}
                className="rounded"
              />
              동일 항목 묶기
            </label>
          </div>

          <div className="mb-3 flex flex-wrap gap-1.5">
            {TYPE_FILTERS.map((t) => {
              const active = typeFilter === t;
              return (
                <button
                  key={t}
                  onClick={() => setTypeFilter(t)}
                  className={`rounded-full px-3 py-1 text-xs font-medium transition ${
                    active
                      ? "bg-slate-900 text-white"
                      : "bg-slate-100 text-slate-600 hover:bg-slate-200"
                  }`}
                >
                  {t}
                </button>
              );
            })}
          </div>

          {displayRows.length === 0 ? (
            <div className="flex items-center gap-2 py-10 text-sm text-emerald-700">
              <CheckCircle2 className="h-5 w-5" /> 조건에 맞는 지적 사항이 없습니다.
            </div>
          ) : (
            <div className="overflow-x-auto rounded-xl border border-slate-200">
              <table className="w-full border-collapse text-left text-sm">
                <thead>
                  <tr className="border-b border-slate-200 bg-slate-50 text-xs font-semibold text-slate-600">
                    <th className="w-36 px-3 py-2.5">번호 · 이름</th>
                    <th className="w-36 px-3 py-2.5">위치</th>
                    <th className="w-28 px-3 py-2.5">구분</th>
                    <th className="px-3 py-2.5">점검 내용</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {displayRows.map((row) => {
                    const isError = row.level === "error";
                    const canExpand = row.count > 1 || row.contexts.length > 0;
                    const open = !!expandedKeys[row.key];
                    const uniqueLabels = [...new Set(row.studentLabels)];
                    const uniquePages = [...new Set(row.pages)];
                    const studentText =
                      uniqueLabels.length === 1
                        ? uniqueLabels[0]
                        : uniqueLabels.length <= 2
                        ? uniqueLabels.join(", ")
                        : `${uniqueLabels[0]} 외 ${uniqueLabels.length - 1}명`;
                    const pageText =
                      uniquePages.length === 1 ? uniquePages[0] : `${uniquePages.length}곳`;

                    return (
                      <React.Fragment key={row.key}>
                        <tr
                          className={`align-top ${isError ? "bg-red-50/40" : "bg-amber-50/30"}`}
                        >
                          <td className="px-3 py-2.5 font-semibold text-slate-900">
                            <div className="flex items-center gap-1.5">
                              {canExpand ? (
                                <button
                                  type="button"
                                  onClick={() => toggleExpand(row.key)}
                                  className="inline-flex items-center rounded bg-white px-1 py-0.5 text-xs text-slate-700 ring-1 ring-slate-200 hover:bg-slate-50"
                                  title="상세 펼치기"
                                >
                                  {open ? (
                                    <ChevronDown className="h-3.5 w-3.5" />
                                  ) : (
                                    <ChevronRight className="h-3.5 w-3.5" />
                                  )}
                                </button>
                              ) : (
                                <AlertTriangle
                                  className={`h-4 w-4 shrink-0 ${
                                    isError ? "text-red-500" : "text-amber-500"
                                  }`}
                                />
                              )}
                              <span className="leading-snug">{studentText}</span>
                            </div>
                          </td>
                          <td className="px-3 py-2.5 text-xs text-slate-600">{pageText}</td>
                          <td className="px-3 py-2.5">
                            <span
                              className={`inline-block rounded-md px-2 py-0.5 text-xs font-semibold ${
                                isError
                                  ? "bg-red-100 text-red-700"
                                  : "bg-amber-100 text-amber-800"
                              }`}
                            >
                              {row.type}
                            </span>
                          </td>
                          <td className="px-3 py-2.5 leading-relaxed text-slate-900">
                            <span>{row.msg}</span>
                            {row.count > 1 && (
                              <span className="ml-2 rounded bg-slate-200/80 px-1.5 py-0.5 text-xs font-medium text-slate-700">
                                {row.count}건
                              </span>
                            )}
                          </td>
                        </tr>
                        {canExpand && open && (
                          <tr className="bg-slate-50/80">
                            <td colSpan={4} className="px-4 py-2.5 text-xs text-slate-700">
                              <div className="space-y-1">
                                {row.contexts.length > 0 ? (
                                  row.contexts.slice(0, 12).map((ctx, i) => (
                                    <div
                                      key={i}
                                      className="rounded bg-white px-2.5 py-1.5 ring-1 ring-slate-200"
                                    >
                                      <span className="mr-2 font-semibold text-slate-900">
                                        {row.studentLabels[i]}
                                      </span>
                                      <span className="mr-2 text-slate-500">{row.pages[i]}</span>
                                      {ctx}
                                    </div>
                                  ))
                                ) : (
                                  <div className="flex flex-wrap gap-1.5">
                                    {row.pages.map((p, i) => (
                                      <span
                                        key={i}
                                        className="rounded bg-white px-2 py-1 ring-1 ring-slate-200"
                                      >
                                        <strong className="mr-1 text-slate-900">
                                          {row.studentLabels[i]}
                                        </strong>
                                        {p}
                                      </span>
                                    ))}
                                  </div>
                                )}
                              </div>
                            </td>
                          </tr>
                        )}
                      </React.Fragment>
                    );
                  })}
                </tbody>
              </table>
            </div>
          )}
        </section>
      </div>
    </div>
  );
}
