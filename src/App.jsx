import React, { useMemo, useState } from "react";
import { Upload, FileText, Download, AlertTriangle, CheckCircle2, Search, RotateCcw } from "lucide-react";

const RULES = {
  attendanceDays: 191,
  replacements: [
    { find: "아주한마음운동회", replace: "가을운동회", level: "error" },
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
};

const SAMPLE_PAGES = [
  {
    page: 1,
    text: "출석일수 191일. 교과학습발달상황: 수학, 영어 성취를 보임. 창의적 체험활동: 자율, 동아리(독서부 - 책마루 전시회에서 발표함.), 학교스포츠클럽(배드민턴부). 행동특성 및 종합의견: 친구를 잘 도와줌, 성실함, 책임감 있음, 바른 태도.",
  },
  {
    page: 2,
    text: "출석일수 190일. 창의적 체험활동: 자율, 학교스포츠클럽(탁구부 - 매주 열심히 참여함). 아주한마음운동회에 참여함. 커리어넷에서 검사함. 2+2=4 × ÷",
  },
];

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
    const text = content.items.map((it) => it.str).join(" ").replace(/\s+/g, " ").trim();
    pages.push({ page: i, text });
  }
  return pages;
}

function inspectPages(pages) {
  const issues = [];
  pages.forEach(({ page, text }) => {
    if (!text) return;

    // 출석일수 191일 체크 (출석일수/수업일수 언급 시)
    const dayMatches = [...text.matchAll(/(?:출석|수업)\s*일수[^\d]{0,10}(\d{2,3})\s*일/g)];
    dayMatches.forEach((m) => {
      const n = Number(m[1]);
      if (n !== RULES.attendanceDays) {
        issues.push({ page, type: "출결", level: "error", msg: `출석일수 ${n}일 (기준 ${RULES.attendanceDays}일)` }); } });  // 창체 3영역 존재 여부 ["자율", "동아리", "스포츠클럽"].forEach((area) => { if (!text.includes(area)) { issues.push({ page, type: "창체", level: "warn", msg: `창체 '${area}' 항목 미확인` });
      }
    });

    // 스포츠클럽 발달상황/설명 붙었는지 단순 체크
    if (text.includes("스포츠클럽") && /(참여함|활동함|노력함|우수|태도)/.test(text)) {
      issues.push({ page, type: "창체", level: "warn", msg: "스포츠클럽에 클럽명 외 서술 내용 포함 가능성" });
    }

    // 금지/순화 용어
    RULES.replacements.forEach(({ find, replace, level }) => {
      if (text.includes(find)) {
        issues.push({ page, type: "용어", level, msg: `'${find}' → '${replace}'` });
      }
    });

    // 특수문자 (날짜 하이픈/점 제외)
    const cleaned = text.replace(/\d{4}[-./]\d{1,2}[-./]\d{1,2}/g, "");
    const specials = cleaned.match(/[×÷±*/=<>@#$%^&*~`]/g);
    if (specials) {
      issues.push({ page, type: "특수문자", level: "error", msg: `특수문자 발견: ${[...new Set(specials)].join(" ")}` });
    }

    // AI 쉼표 과다 (문장 내 쉼표 3개 이상)
    text.split(/[.!?]/).forEach((sent) => {
      const commas = (sent.match(/,/g) || []).length;
      if (commas >= 3) {
        issues.push({ page, type: "문체", level: "warn", msg: `쉼표 ${commas}개 과다: "${sent.trim().slice(0, 40)}..."` });
      }
    });
  });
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
      const extracted = await extractPdfPages(file);
      setFileName(file.name);
      setPages(extracted);
    } finally {
      setLoading(false);
    }
  };

  const downloadCsv = () => {
    const rows = [["페이지", "구분", "심각도", "내용"], ...issues.map((i) => [i.page, i.type, i.level, i.msg])];
    const csv = "\uFEFF" + rows.map((r) => r.map((c) => `"${String(c).replace(/"/g, '""')}"`).join(",")).join("\n");
    const
