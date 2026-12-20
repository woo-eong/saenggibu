import React, { useMemo, useState } from "react";
import * as XLSX from "xlsx";
import { Upload, Download, AlertTriangle, CheckCircle2, Search, RotateCcw } from "lucide-react";

const RULES = {
  attendanceDays: 191,
  middleDotWarnThreshold: 1,
  clauseCommaThreshold: 2,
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
  /(하고|하며|면서|고|며|지만|으나|되|하여|해서|으로서|으로써|통해|따라|위해|므로|등으로)\s*,/g;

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
    page: 1,
    text: "2학기 학급회장(2026.08.21.~2027.02.28.)으로 선출됨. 이상, 이하, 초과, 미만의 뜻을 설명함. 서울아주초등학교/2026.12.20 15:31/10.3.***.80/오재영",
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

function isSimpleListSentence(sentence) {
  const parts = sentence
    .split(",")
    .map((p) => p.replace(/(의\s*뜻.*|을\s*설명.*|을\s*구분.*|을\s*파악.*)$/g, "").trim())
    .filter(Boolean);
  if (parts.length < 2) return false;
  return parts.every((p) => LIST_ONLY_PHRASES.has(p) || p.length <= 4);
}

async function extractPdfPages(file) {
  if (!window.pdfjsLib) {
    await new Promise((resolve, reject) => {
      const s = document.createElement("script");
      s.src = "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.min.js";
      s.onload = resolve;
      s.onerror = reject;
      document.head.appendChild(s);
    });
    window.pdfjsLib.GlobalWorkerOptions.workerSrc =
      "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js";
  }
  const buf = await file.arrayBuffer();
  const pdf = await window.pdfjsLib.getDocument({ data: buf }).promise;
  const pages = [];
  for (let i = 1; i <= pdf.numPages; i++) {
    const page = await pdf.getPage(i);
    const content = await page.getTextContent();
    const raw = content.items.map((it) => it.str).join(" ");
    pages.push({ page: i, text: normalizeCommaSpacing(stripWatermark(raw)) });
  }
  return pages;
}

async function extractSpreadsheetPages(file) {
  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, { type: "array" });
  const pages = [];
  wb.SheetNames.forEach((sheetName, idx) => {
    const rows = XLSX.utils.sheet_to_json(wb.Sheets[sheetName], { header: 1, defval: "" });
    const text = rows
      .map((row) => row.map((cell) => String(cell ?? "").trim()).filter(Boolean).join(" | "))
      .filter(Boolean)
      .join(" . ");
    pages.push({
      page: `${idx + 1}(${sheetName})`,
      text: normalizeCommaSpacing(stripWatermark(text)),
    });
  });
  return pages.length ? pages : [{ page: 1, text: "" }];
}

function inspectPages(pages) {
  const issues = [];
  let hasSportsClubAnywhere = false;

  pages.forEach(({ page, text: rawText }) => {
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
          type: "창체",
          level: "warn",
          msg: `창체 '${area}' 항목 미확인`,
        });
      }
    });

    if (text.includes("스포츠클럽") && /(참여함|활동함|노력함|우수|태도)/.test(text)) {
      issues.push({
        page,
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
        const fixed = m[0].replace(/\.?\s*~\s*/g, "-").replace(/\.$/, "");
        issues.push({
          page,
          type: "기간표기",
          level: "error",
          msg: `물결표(~) 사용 금지: '${m[0].trim()}' → '(${fixed})' 형식으로 수정`,
        });
      });
    } else if (text.includes("~")) {
      issues.push({
        page,
        type: "기간표기",
        level: "error",
        msg: "물결표(~) 발견 — 기간은 (2026.03.01-2026.08.20) 형식으로 수정",
      });
    }

    RULES.replacements.forEach(({ find, replace, level }) => {
      if (text.includes(find)) {
        issues.push({
          page,
          type: "용어",
          level,
          msg: `'${find}' → '${replace}'`,
        });
      }
    });

    RULES.realPeople.forEach((person) => {
      if (text.includes(person)) {
        issues.push({
          page,
          type: "인물명",
          level: "error",
          msg: `실존 인물명 확인 필요: '${person}'`,
        });
      }
    });

    const cleaned = text.replace(/\d{4}[-./]\d{1,2}[-./]\d{1,2}/g, "");
    const specials = cleaned.match(/[°×÷±*=<>@#$%^&`]/g);
    if (specials) {
      issues.push({
        page,
        type: "특수문자",
        level: "error",
        msg: `특수문자 발견: ${[...new Set(specials)].join(" ")}`,
      });
    }

    const dotMatches = [...cleaned.matchAll(/[·ㆍ•∙﹒]/g)];
    if (dotMatches.length >= RULES.middleDotWarnThreshold) {
      issues.push({
        page,
        type: "기호",
        level: "warn",
        msg: `가운뎃점 계열 ${dotMatches.length}회 사용 — 지침 기준 확인 필요`,
      });
    }

    text.split(/[.!?]/).forEach((rawSent) => {
      const sent = rawSent.trim();
      if (!sent || !sent.includes(",")) return;
      if (isSimpleListSentence(sent)) return;

      const clauseMatches = [...sent.matchAll(CLAUSE_COMMA_REGEX)];
      const totalCommas = (sent.match(/,/g) || []).length;

      if (
        clauseMatches.length >= RULES.clauseCommaThreshold ||
        (clauseMatches.length >= 1 && totalCommas >= 3)
      ) {
        const patterns = [...new Set(clauseMatches.map((m) => m[0].replace(/\s+/g, "")))].join(" ");
        issues.push({
          page,
          type: "문체",
          level: "warn",
          msg: `절 연결 쉼표 과다(${patterns}, 총 ${totalCommas}개): "${sent.slice(0, 45)}..."`,
        });
      }
    });
  });

  if (pages.length > 0 && !hasSportsClubAnywhere) {
    issues.unshift({
      page: `1~${pages.length}`,
      type: "창체",
      level: "warn",
      msg: "스포츠클럽 없음",
    });
  }

  return issues;
}

export default function App() {
  const [fileName, setFileName] = useState("샘플 데이터");
  const [pages, setPages] = useState(SAMPLE_PAGES);
  const [query, setQuery] = useState("");
  const [loading, setLoading] = useState(false);

  const issues = useMemo(() => inspectPages(pages), [pages]);
  const filtered = useMemo(
    () =>
      issues.filter(
        (it) =>
          !query.trim() ||
          `${it.page} ${it.type} ${it.msg}`.toLowerCase().includes(query.toLowerCase())
      ),
    [issues, query]
  );

  const onFile = async (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setLoading(true);
    try {
      const lower = file.name.toLowerCase();
      const extracted = lower.endsWith(".pdf")
        ? await extractPdfPages(file)
        : await extractSpreadsheetPages(file);
      setFileName(file.name);
      setPages(extracted);
    } finally {
      setLoading(false);
    }
  };

  const downloadCsv = () => {
    const rows = [
      ["페이지/시트", "구분", "심각도", "내용"],
      ...issues.map((i) => [i.page, i.type, i.level, i.msg]),
    ];
    const csv =
      "\uFEFF" +
      rows
        .map((r) => r.map((c) => `"${String(c).replace(/"/g, '""')}"`).join(","))
        .join("\n");
    const blob = new Blob([csv], { type: "text/csv;charset=utf-8;" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = `${fileName.replace(/\.(pdf|xlsx|xls|csv)$/i, "")}_점검결과.csv`;
    a.click();
    URL.revokeObjectURL(url);
  };

  return (
    <div className="min-h-screen bg-slate-50 p-6 text-slate-900">
      <div className="mx-auto max-w-4xl space-y-5">
        <header className="flex flex-wrap items-center justify-between gap-3 rounded-2xl bg-white p-5 shadow-sm">
          <div>
            <h1 className="text-xl font-bold">서울아주초 생기부 종합일람표 점검기</h1>
            <p className="text-sm text-slate-500">
              브라우저에서만 파일을 읽습니다 · 현재: {fileName} ({pages.length}단위)
            </p>
          </div>
          <div className="flex gap-2">
            <label className="flex cursor-pointer items-center gap-2 rounded-xl bg-blue-600 px-4 py-2 text-sm font-medium text-white hover:bg-blue-700">
              <Upload className="h-4 w-4" />
              {loading ? "분석 중..." : "PDF/엑셀 업로드"}
              <input
                type="file"
                accept=".pdf,.xlsx,.xls,.csv,application/pdf"
                onChange={onFile}
                className="hidden"
              />
            </label>
            <button
              onClick={() => {
                setFileName("샘플 데이터");
                setPages(SAMPLE_PAGES);
              }}
              className="flex items-center gap-1.5 rounded-xl border px-3 py-2 text-sm hover:bg-slate-50"
            >
              <RotateCcw className="h-4 w-4" /> 샘플
            </button>
            <button
              onClick={downloadCsv}
              className="flex items-center gap-1.5 rounded-xl border px-3 py-2 text-sm hover:bg-slate-50"
            >
              <Download className="h-4 w-4" /> CSV
            </button>
          </div>
        </header>

        <div className="grid grid-cols-3 gap-3">
          <div className="rounded-xl bg-white p-4 shadow-sm">
            <div className="text-xs text-slate-500">전체 지적</div>
            <div className="mt-1 text-2xl font-bold">{issues.length}건</div>
          </div>
          <div className="rounded-xl bg-white p-4 shadow-sm">
            <div className="text-xs text-red-600">필수 수정(오류)</div>
            <div className="mt-1 text-2xl font-bold text-red-600">
              {issues.filter((i) => i.level === "error").length}건
            </div>
          </div>
          <div className="rounded-xl bg-white p-4 shadow-sm">
            <div className="text-xs text-amber-600">확인 권장(경고)</div>
            <div className="mt-1 text-2xl font-bold text-amber-600">
              {issues.filter((i) => i.level === "warn").length}건
            </div>
          </div>
        </div>

        <div className="rounded-2xl bg-white p-5 shadow-sm">
          <div className="mb-4 flex items-center gap-2 rounded-xl border px-3 py-2">
            <Search className="h-4 w-4 text-slate-400" />
            <input
              value={query}
              onChange={(e) => setQuery(e.target.value)}
              placeholder="시트/쪽수, 창체, 인물명, 행사명 검색..."
              className="w-full text-sm outline-none"
            />
          </div>

          {filtered.length === 0 ? (
            <div className="flex items-center gap-2 py-8 text-sm text-emerald-700">
              <CheckCircle2 className="h-5 w-5" /> 지적 사항이 없습니다.
            </div>
          ) : (
            <ul className="divide-y">
              {filtered.map((it, idx) => (
                <li key={idx} className="flex items-start gap-3 py-3 text-sm">
                  <AlertTriangle
                    className={`mt-0.5 h-4 w-4 shrink-0 ${
                      it.level === "error" ? "text-red-500" : "text-amber-500"
                    }`}
                  />
                  <span className="rounded bg-slate-100 px-2 py-0.5 font-semibold">
                    {it.page}
                  </span>
                  <span className="rounded bg-blue-50 px-2 py-0.5 text-blue-700">
                    {it.type}
                  </span>
                  <span className="text-slate-800">{it.msg}</span>
                </li>
              ))}
            </ul>
          )}
        </div>
      </div>
    </div>
  );
}
