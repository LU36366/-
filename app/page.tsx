"use client";

import { ChangeEvent, DragEvent, useMemo, useRef, useState } from "react";
import * as XLSX from "xlsx";

type DataRow = Record<string, string | number | boolean>;
type DimensionKey =
  | "country"
  | "language"
  | "langCountry"
  | "english"
  | "hours"
  | "education"
  | "experience"
  | "device"
  | "projectCount"
  | "projectType"
  | "businessLine"
  | "dataType"
  | "platform"
  | "role"
  | "skill"
  | "domain";

type Dimension = {
  key: DimensionKey;
  label: string;
  eyebrow: string;
  aliases: string[];
  multi?: boolean;
};

const DIMENSIONS: Dimension[] = [
  {
    key: "country",
    label: "地域分布",
    eyebrow: "Resident Country / Region",
    aliases: ["Resident Country/Region", "Resident Country", "Country/Region", "国家/地区"],
  },
  {
    key: "language",
    label: "语言能力",
    eyebrow: "Native + foreign languages",
    aliases: ["native language(s)", "Native Language", "foreign language skills", "Language Skills", "语种-国家", "语言"],
    multi: true,
  },
  {
    key: "langCountry",
    label: "语种—国家",
    eyebrow: "Language-country combinations",
    aliases: ["语种-国家", "语种—国家", "Language-Country", "Language Country"],
    multi: true,
  },
  {
    key: "english",
    label: "英语等级",
    eyebrow: "English level",
    aliases: ["English level", "English Level", "英语等级", "英语水平"],
  },
  {
    key: "hours",
    label: "每日可用工时",
    eyebrow: "Average daily working hours",
    aliases: ["Average daily working hours", "Daily working hours", "可用工时", "每日工时"],
  },
  {
    key: "education",
    label: "教育背景",
    eyebrow: "Highest degree",
    aliases: ["Highest Degree", "Education", "最高学历", "学历"],
  },
  {
    key: "experience",
    label: "工作经验",
    eyebrow: "Years of work experience",
    aliases: ["Years of work experience", "Work Experience", "工作经验", "经验年限"],
  },
  {
    key: "device",
    label: "可用设备",
    eyebrow: "Work device",
    aliases: ["Work device", "Device", "设备"],
    multi: true,
  },
  {
    key: "projectCount",
    label: "项目参与数量",
    eyebrow: "Number of projects",
    aliases: ["Number of Projects", "Project Count", "项目参与数量", "项目数量"],
  },
  {
    key: "projectType",
    label: "项目类型",
    eyebrow: "Project types",
    aliases: ["Project Types", "Project Type", "项目类型"],
    multi: true,
  },
  {
    key: "businessLine",
    label: "业务线",
    eyebrow: "Business line",
    aliases: ["Business Line", "业务线"],
    multi: true,
  },
  {
    key: "dataType",
    label: "数据类型",
    eyebrow: "Data types",
    aliases: ["Data Types", "Data Type", "数据类型"],
    multi: true,
  },
  {
    key: "platform",
    label: "项目平台",
    eyebrow: "Platform",
    aliases: ["Platform", "项目平台"],
    multi: true,
  },
  {
    key: "role",
    label: "项目角色",
    eyebrow: "Role",
    aliases: ["Role", "项目角色"],
    multi: true,
  },
  {
    key: "skill",
    label: "软件及专业技能",
    eyebrow: "Office & professional skills",
    aliases: ["Office & software skills", "Software Skills", "Professional Skills", "软件技能", "专业技能"],
    multi: true,
  },
  {
    key: "domain",
    label: "Domain 分布",
    eyebrow: "Finance · Medical · Law · Math · Coding",
    aliases: ["Domain", "Major/Specialty", "Specified Major", "专业领域", "领域"],
    multi: true,
  },
];

const REPORT_DIMENSION_KEYS: DimensionKey[] = [
  "hours",
  "english",
  "experience",
  "businessLine",
  "education",
  "country",
  "domain",
];

const PUBLIC_DASHBOARD_URL = "https://lu36366.github.io/-/";

const META_ALIASES = {
  name: ["Name", "Nickname", "姓名", "昵称"],
  account: ["CrowdGen Account", "CrowdGen.Account", "crowdgen account", "Contact Email", "邮箱"],
  english: ["English level", "English Level", "英语水平"],
  timezone: ["Time zone", "Timezone", "时区"],
};

const DEMO_ROWS: DataRow[] = [
  {
    Name: "Talent 001",
    "Resident Country/Region": "Philippines",
    "CrowdGen Account": "talent001@example.com",
    "native language(s)": "Filipino",
    "foreign language skills": "English: C1",
    "Average daily working hours": "4-8 hours",
    "Highest Degree": "Bachelor",
    "Years of work experience": "2-3 Years",
    "Work device": "Laptop; Smartphone",
    "Project Types": "Annotation",
    Platform: "Appen",
    Role: "Annotator",
  },
  {
    Name: "Talent 002",
    "Resident Country/Region": "Indonesia",
    "CrowdGen Account": "talent002@example.com",
    "native language(s)": "Indonesian",
    "foreign language skills": "English: B2",
    "Average daily working hours": "4-8 hours",
    "Highest Degree": "Bachelor",
    "Years of work experience": "1-2 Years",
    "Work device": "Laptop",
    "Project Types": "Data Collection",
    Platform: "CrowdGen",
    Role: "Collector",
  },
  {
    Name: "Talent 003",
    "Resident Country/Region": "France",
    "CrowdGen Account": "talent003@example.com",
    "native language(s)": "French",
    "foreign language skills": "English: C1; Spanish: B1",
    "Average daily working hours": "< 4 hours",
    "Highest Degree": "Master",
    "Years of work experience": "3-5 Years",
    "Work device": "Desktop PC; Laptop",
    "Project Types": "Evaluation",
    Platform: "UHRS",
    Role: "Evaluator",
  },
  {
    Name: "Talent 004",
    "Resident Country/Region": "Germany",
    "CrowdGen Account": "talent004@example.com",
    "native language(s)": "German",
    "foreign language skills": "English: C2; Polish: B2",
    "Average daily working hours": "> 8 hours",
    "Highest Degree": "Master",
    "Years of work experience": "5+ Years",
    "Work device": "Desktop PC",
    "Project Types": "Annotation",
    Platform: "Appen",
    Role: "Reviewer",
  },
  {
    Name: "Talent 005",
    "Resident Country/Region": "Mexico",
    "CrowdGen Account": "talent005@example.com",
    "native language(s)": "Spanish",
    "foreign language skills": "English: B2",
    "Average daily working hours": "4-8 hours",
    "Highest Degree": "Bachelor",
    "Years of work experience": "2-3 Years",
    "Work device": "Laptop; Smartphone",
    "Project Types": "Data Collection",
    Platform: "CrowdGen",
    Role: "Collector",
  },
  {
    Name: "Talent 006",
    "Resident Country/Region": "Japan",
    "CrowdGen Account": "talent006@example.com",
    "native language(s)": "Japanese",
    "foreign language skills": "English: B1",
    "Average daily working hours": "< 4 hours",
    "Highest Degree": "Bachelor",
    "Years of work experience": "1-2 Years",
    "Work device": "Laptop",
    "Project Types": "Evaluation",
    Platform: "UHRS",
    Role: "Evaluator",
  },
  {
    Name: "Talent 007",
    "Resident Country/Region": "Philippines",
    "CrowdGen Account": "talent007@example.com",
    "native language(s)": "Filipino; Cebuano",
    "foreign language skills": "English: C1",
    "Average daily working hours": "4-8 hours",
    "Highest Degree": "Bachelor",
    "Years of work experience": "3-5 Years",
    "Work device": "Laptop; Smartphone",
    "Project Types": "Annotation",
    Platform: "Appen",
    Role: "Annotator; Reviewer",
  },
  {
    Name: "Talent 008",
    "Resident Country/Region": "Brazil",
    "CrowdGen Account": "talent008@example.com",
    "native language(s)": "Portuguese",
    "foreign language skills": "English: B2; Spanish: B1",
    "Average daily working hours": "> 8 hours",
    "Highest Degree": "High School",
    "Years of work experience": "< 1 Year",
    "Work device": "Smartphone",
    "Project Types": "Data Collection",
    Platform: "CrowdGen",
    Role: "Collector",
  },
];

const DEMO_EXTRAS: DataRow[] = [
  { "语种-国家": "tl-PH; en-PH", "English level": "C1", "Number of Projects": "3 or more projects", "Business Line": "Search relevance", "Data Types": "Text; Image", "Office & software skills": "Excel (Advanced); SQL (Intermediate)", "Major/Specialty": "Finance", "Project Types__2": "Evaluation", "Platform__2": "UHRS", "Role__2": "QA" },
  { "语种-国家": "id-ID; en-ID", "English level": "B2", "Number of Projects": "1-2 projects", "Business Line": "Speech", "Data Types": "Audio", "Office & software skills": "Excel (Intermediate); Python (Basic)", "Major/Specialty": "Coding", "Role__2": "Labeler" },
  { "语种-国家": "fr-FR; en-FR; es-FR", "English level": "C1", "Number of Projects": "3 or more projects", "Business Line": "LLM evaluation", "Data Types": "Text", "Office & software skills": "Excel (Advanced); Power BI (Intermediate)", "Major/Specialty": "Literature", "Role__2": "BPO QA" },
  { "语种-国家": "de-DE; en-DE; pl-DE", "English level": "C2", "Number of Projects": "3 or more projects", "Business Line": "Search relevance", "Data Types": "Text; Image", "Office & software skills": "SQL (Advanced); Python (Intermediate)", "Major/Specialty": "Math", "Role__2": "Trainer" },
  { "语种-国家": "es-MX; en-MX", "English level": "B2", "Number of Projects": "1-2 projects", "Business Line": "Data collection", "Data Types": "Audio; Image", "Office & software skills": "Excel (Intermediate)", "Major/Specialty": "Law", "Role__2": "Labeler" },
  { "语种-国家": "ja-JP; en-JP", "English level": "B1", "Number of Projects": "1-2 projects", "Business Line": "Ads evaluation", "Data Types": "Text", "Office & software skills": "Excel (Advanced)", "Major/Specialty": "Medical", "Role__2": "QA" },
  { "语种-国家": "tl-PH; ceb-PH; en-PH", "English level": "C1", "Number of Projects": "3 or more projects", "Business Line": "LLM evaluation", "Data Types": "Text; Audio", "Office & software skills": "Excel (Advanced); SQL (Basic)", "Major/Specialty": "Coding", "Role__2": "Trainer" },
  { "语种-国家": "pt-BR; en-BR; es-BR", "English level": "B2", "Number of Projects": "0 (No project experience)", "Business Line": "Data collection", "Data Types": "Image; Video", "Office & software skills": "Excel (Basic)", "Major/Specialty": "Finance", "Role__2": "Labeler" },
];

function normalize(value: unknown) {
  return String(value ?? "")
    .toLowerCase()
    .replace(/__\d+$/, "")
    .replace(/[\s_\-–—./()[\]{}:：]+/g, "");
}

function headerMatches(header: string, alias: string) {
  const h = normalize(header);
  const a = normalize(alias);
  return h === a || h.includes(a) || a.includes(h);
}

function makeUniqueHeaders(values: unknown[]) {
  const counts = new Map<string, number>();
  return values.map((value, index) => {
    const base = String(value ?? "").trim() || `未命名字段_${index + 1}`;
    const count = counts.get(base) ?? 0;
    counts.set(base, count + 1);
    return count === 0 ? base : `${base}__${count + 1}`;
  });
}

function headersFor(headers: string[], aliases: string[]) {
  return headers.filter((header) => aliases.some((alias) => headerMatches(header, alias)));
}

const CATEGORY_ACRONYMS: Record<string, string> = {
  ai: "AI",
  asr: "ASR",
  bpo: "BPO",
  genai: "GenAI",
  ios: "iOS",
  li: "LI",
  llm: "LLM",
  nlp: "NLP",
  ocr: "OCR",
  qa: "QA",
  rlhf: "RLHF",
  tts: "TTS",
};

const DOMAIN_CATEGORY_RULES: Array<[string, RegExp]> = [
  ["Literature", /literature|文学|foreign languages?|外国语言|linguistics?|语言学|chinese language|中国语言/i],
  ["Management", /management|管理学|business administration|工商管理/i],
  ["Engineering", /engineering|工学/i],
  ["Computer Science", /computer science|计算机科学|computer technology|计算机技术/i],
  ["Finance", /finance|金融/i],
  ["Economics", /economics?|经济学/i],
  ["Medical", /medical|medicine|医学|临床/i],
  ["Law", /\blaw\b|法律|法学/i],
  ["Education", /education|教育学|教育类/i],
  ["Psychology", /psychology|心理学/i],
  ["Architecture", /architecture|建筑学|建筑类/i],
  ["Agriculture", /agriculture|农学|农业/i],
  ["Philosophy", /philosophy|哲学/i],
  ["History", /history|历史学/i],
  ["Mathematics", /\bmath(?:ematics)?\b|数学/i],
  ["Physics / Chemistry / Biology", /physics|chemistry|biology|物理|化学|生物/i],
  ["Web Development", /web development|web developer|网页开发|网站开发/i],
  ["Coding", /\bcoding\b|programming|编程|代码/i],
  ["LLM Experience", /\bllm\b|large language model|大语言模型/i],
  ["TTS", /\btts\b|text[\s-]*to[\s-]*speech|语音合成/i],
  ["PS & Video Editing", /\bps\b|photoshop|video edit|视频剪辑|图像编辑/i],
  ["Business", /\bbusiness\b|商务|商业/i],
  ["Art", /\bart\b|arts|艺术/i],
  ["Science", /\bscience\b|理学/i],
];

function canonicalizeDomainValue(value: string) {
  const normalized = value.normalize("NFKC").trim();
  for (const [label, pattern] of DOMAIN_CATEGORY_RULES) {
    if (pattern.test(normalized)) return label;
  }

  const englishOnly = normalized
    .split(/\s*\/\s*/)[0]
    .replace(/[\u3400-\u9fff]/g, " ")
    .replace(/\b\d{4,}\b/g, " ")
    .replace(/\s+/g, " ")
    .trim();
  if (!englishOnly) return "Other";
  return englishOnly
    .toLocaleLowerCase("en-US")
    .replace(/\b[a-z][a-z0-9]*\b/g, (word) => {
      if (CATEGORY_ACRONYMS[word]) return CATEGORY_ACRONYMS[word];
      return word.charAt(0).toUpperCase() + word.slice(1);
    });
}

function canonicalizeCategoryValue(value: string, key: DimensionKey) {
  const trimmed = value.trim().replace(/\s+/g, " ");
  const lower = trimmed.toLocaleLowerCase("en-US");

  if (key === "domain") {
    return canonicalizeDomainValue(trimmed);
  }

  if (key === "businessLine") {
    if (lower === "evaluation" || lower === "evalution") return "Evaluation";
    if (lower === "llm") return "LLM";
    if (lower === "li" || /^li\s*\(\s*language intelligence\s*\)$/.test(lower)) {
      return "LI";
    }
  }

  if (key === "projectType" || key === "businessLine") {
    return lower.replace(/\b[a-z][a-z0-9]*\b/g, (word) => {
      if (CATEGORY_ACRONYMS[word]) return CATEGORY_ACRONYMS[word];
      return word.charAt(0).toUpperCase() + word.slice(1);
    });
  }

  return trimmed;
}

function categoryKey(value: string, key: DimensionKey) {
  return canonicalizeCategoryValue(value, key)
    .normalize("NFKC")
    .toLocaleLowerCase("en-US")
    .replace(/\s+/g, " ")
    .trim();
}

function labelPreference(label: string) {
  const letters = label.replace(/[^A-Za-z]/g, "");
  if (!letters) return 1;
  if (letters.length <= 5 && letters === letters.toUpperCase()) return 5;
  if (/[A-Z]/.test(letters) && /[a-z]/.test(letters)) return 4;
  if (letters.charAt(0) === letters.charAt(0).toUpperCase()) return 3;
  if (letters === letters.toUpperCase()) return 2;
  return 1;
}

function splitValue(value: unknown, key: DimensionKey) {
  const rawText = String(value ?? "").trim();
  if (!rawText) return [];
  if (key === "domain") {
    const firstPosition = rawText
      .split(/[\r\n;；|]+/g)
      .map((part) => part.trim())
      .find(Boolean);
    return firstPosition
      ? [canonicalizeDomainValue(firstPosition)]
      : [];
  }

  const text = rawText
    .replace(/\s+/g, " ")
    .replace(/(\d)\s*[_~]\s*(\d)/g, "$1–$2");
  if (key === "country" || key === "hours" || key === "education" || key === "experience") {
    return [text];
  }
  const pieces = text.split(/[\n;；|,，]+/g);
  return pieces
    .map((part) => {
      const trimmed = part.trim();
      const withoutLevel =
        key === "language"
          ? trimmed.replace(/\s*[:：]\s*.+$/, "").trim()
          : trimmed;
      return canonicalizeCategoryValue(withoutLevel, key);
    })
    .filter(Boolean);
}

function valuesFor(row: DataRow, headers: string[], dimension: Dimension) {
  const matched = headersFor(headers, dimension.aliases);
  if (dimension.key === "domain") {
    const firstPopulatedHeader = matched.find(
      (header) => String(row[header] ?? "").trim().length > 0,
    );
    return firstPopulatedHeader
      ? splitValue(row[firstPopulatedHeader], dimension.key)
      : [];
  }
  const values = matched.flatMap((header) => splitValue(row[header], dimension.key));
  const unique = new Map<string, string>();
  for (const value of values) {
    const key = categoryKey(value, dimension.key);
    const existing = unique.get(key);
    if (!existing || labelPreference(value) > labelPreference(existing)) {
      unique.set(key, value);
    }
  }
  return [...unique.values()];
}

function aggregate(rows: DataRow[], headers: string[], dimension: Dimension) {
  const counts = new Map<string, { label: string; value: number }>();
  for (const row of rows) {
    for (const value of valuesFor(row, headers, dimension)) {
      const key = categoryKey(value, dimension.key);
      const existing = counts.get(key);
      counts.set(key, {
        label:
          !existing || labelPreference(value) > labelPreference(existing.label)
            ? value
            : existing.label,
        value: (existing?.value ?? 0) + 1,
      });
    }
  }
  return [...counts.values()]
    .sort((a, b) => b.value - a.value || a.label.localeCompare(b.label));
}

function scoreHeaderRow(row: unknown[]) {
  const values = row.map((value) => String(value ?? "").trim()).filter(Boolean);
  const fieldGroups = [
    ...DIMENSIONS.map((dimension) => dimension.aliases),
    ...Object.values(META_ALIASES),
  ];
  // Count recognized field families, not repeated columns. A workbook can contain
  // Project Type / Role columns for several projects, and duplicates must not make
  // a small side table outrank the canonical Survey Pool.
  const recognized = fieldGroups.filter((aliases) =>
    values.some((value) => aliases.some((alias) => headerMatches(value, alias))),
  ).length;
  return recognized * 100 + values.length;
}

function rowsFromSheet(sheet: XLSX.WorkSheet) {
  const matrix = XLSX.utils.sheet_to_json<unknown[]>(sheet, {
    header: 1,
    defval: "",
    raw: false,
  });
  if (!matrix.length) return null;
  const candidates = matrix.slice(0, 12);
  let headerIndex = 0;
  let bestScore = -1;
  candidates.forEach((row, index) => {
    const score = scoreHeaderRow(row);
    if (score > bestScore) {
      bestScore = score;
      headerIndex = index;
    }
  });
  const headers = makeUniqueHeaders(matrix[headerIndex] ?? []);
  const rows: DataRow[] = matrix
    .slice(headerIndex + 1)
    .map((cells) =>
      Object.fromEntries(
        headers.map((header, index) => {
          const value = cells[index];
          return [
            header,
            typeof value === "string" ||
            typeof value === "number" ||
            typeof value === "boolean"
              ? value
              : value == null
                ? ""
                : String(value),
          ];
        }),
      ) as DataRow,
    )
    .filter((row) => Object.values(row).filter((value) => String(value).trim()).length >= 2);
  const recognized = DIMENSIONS.filter(
    (dimension) => headersFor(headers, dimension.aliases).length,
  ).length;
  return { headers, rows, recognized, headerIndex, score: bestScore };
}

function findBestSheet(workbook: XLSX.WorkBook) {
  const canonicalName = workbook.SheetNames.find(
    (name) => normalize(name) === "surveypool",
  );
  if (canonicalName) {
    const canonical = rowsFromSheet(workbook.Sheets[canonicalName]);
    if (canonical && canonical.rows.length) {
      return { name: canonicalName, ...canonical, rank: Number.MAX_SAFE_INTEGER };
    }
  }
  const candidates = workbook.SheetNames.map((name) => {
    const parsed = rowsFromSheet(workbook.Sheets[name]);
    const normalizedName = normalize(name);
    const nameBoost =
      normalizedName === "surveypool"
        ? 10000
        : normalizedName.startsWith("surveypool")
          ? 6000
          : normalizedName.includes("surveypool")
            ? 1800
            : /survey responses|survey result/i.test(name)
              ? 1200
              : 0;
    return parsed
      ? {
          name,
          ...parsed,
          rank: parsed.score + nameBoost + Math.min(parsed.rows.length, 10000) * 0.15,
        }
      : null;
  }).filter(Boolean) as Array<{
    name: string;
    headers: string[];
    rows: DataRow[];
    recognized: number;
    headerIndex: number;
    rank: number;
  }>;
  return candidates.sort((a, b) => b.rank - a.rank)[0];
}

function pct(value: number, total: number) {
  return total ? `${Math.round((value / total) * 100)}%` : "0%";
}

function downloadBlob(blob: Blob, filename: string) {
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = filename;
  link.click();
  URL.revokeObjectURL(url);
}

function escapeHtml(value: unknown) {
  return String(value ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#039;");
}

function encodeBase64Utf8(value: string) {
  const bytes = new TextEncoder().encode(value);
  let binary = "";
  for (let index = 0; index < bytes.length; index += 0x8000) {
    binary += String.fromCharCode(...bytes.subarray(index, index + 0x8000));
  }
  return btoa(binary);
}

function wrapMimeBase64(value: string) {
  return encodeBase64Utf8(value).match(/.{1,76}/g)?.join("\r\n") ?? "";
}

function wrapBase64(value: string) {
  return value.match(/.{1,76}/g)?.join("\r\n") ?? "";
}

function currentWorkWeek() {
  const today = new Date();
  const day = today.getDay() || 7;
  const monday = new Date(today);
  monday.setDate(today.getDate() - day + 1);
  const friday = new Date(monday);
  friday.setDate(monday.getDate() + 4);
  const format = (date: Date) =>
    `${date.getFullYear()}.${String(date.getMonth() + 1).padStart(2, "0")}.${String(date.getDate()).padStart(2, "0")}`;
  return `${format(monday)}-${format(friday)}`;
}

type ReportSectionData = {
  dimension: Dimension;
  rows: { label: string; value: number }[];
  narrative: string;
};

type BilingualReportSectionData = ReportSectionData & {
  englishLabel: string;
  englishEyebrow: string;
  englishNarrative: string;
};

function buildAnalysisHtml({
  fileName,
  sheetName,
  total,
  period,
  occupied,
  newTalent,
  sections,
  chartImages,
  overviewImage,
}: {
  fileName: string;
  sheetName: string;
  total: number;
  period: string;
  occupied: number | null;
  newTalent: number | null;
  sections: ReportSectionData[];
  chartImages: EmailChartImage[];
  overviewImage: EmailOverviewImage;
}) {
  const available = occupied === null ? null : Math.max(total - occupied, 0);
  const occupiedRate = occupied === null || !total ? "待填写" : pct(occupied, total);
  const occupancyComment =
    newTalent === null
      ? "本周新增人数待填写"
      : `本周 Survey Pool 新增 ${newTalent.toLocaleString()} 人`;
  const cards = [
    ["分析人数", total.toLocaleString()],
    ["覆盖国家/地区", sections.find((item) => item.dimension.key === "country")?.rows.length ?? 0],
    ["已占用人数", occupied === null ? "待填写" : occupied.toLocaleString()],
    ["占用率", occupiedRate],
  ];
  const chartByKey = new Map(chartImages.map((chart) => [chart.key, chart]));
  const reportSections = sections
    .map((section, index) => {
      const limit = section.dimension.key === "domain" ? 20 : section.dimension.key === "country" ? 15 : 10;
      const top = section.rows.slice(0, limit);
      const max = Math.max(...top.map((row) => row.value), 1);
      const bars = top
        .map(
          (row) => `
            <div class="bar-row">
              <div class="bar-label">
                <span>${escapeHtml(row.label)}</span>
                <strong>${row.value.toLocaleString()} <small>${pct(row.value, total)}</small></strong>
              </div>
              <div class="bar-track"><i style="width:${Math.max((row.value / max) * 100, 2).toFixed(1)}%"></i></div>
            </div>`,
        )
        .join("");
      const chart = chartByKey.get(section.dimension.key);
      const chartType = ["hours", "english", "education"].includes(
        section.dimension.key,
      )
        ? "环形图"
        : section.dimension.key === "experience"
          ? "柱状图"
          : "横向条形图";
      return `
        <section class="report-section">
          <div class="section-number">${String(index + 1).padStart(2, "0")}</div>
          <div class="section-heading">
            <small>${escapeHtml(section.dimension.eyebrow)}</small>
            <h2>${escapeHtml(section.dimension.label)}</h2>
          </div>
          <figure>
            <figcaption>${escapeHtml(section.dimension.label)} · ${chartType} · 人数及占当前分析样本比例</figcaption>
            ${
              chart
                ? `<img class="chart-image" src="data:image/png;base64,${chart.base64}" alt="${escapeHtml(section.dimension.label)}${chartType}">`
                : `<div class="bars">${bars || '<p class="empty">当前文件未识别到该字段。</p>'}</div>`
            }
          </figure>
          <div class="analysis">
            <strong>数据解读</strong>
            <p>${escapeHtml(section.narrative)}</p>
          </div>
        </section>`;
    })
    .join("");

  return `<!doctype html>
<html lang="zh-CN">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width,initial-scale=1">
  <title>Survey Pool 人才分析报告</title>
  <style>
    :root{--ink:#172a32;--muted:#66777c;--line:#ded9ce;--paper:#f7f4ec;--card:#fffdf9;--accent:#ee6b4d;--teal:#287f76}
    *{box-sizing:border-box}
    body{margin:0;background:var(--paper);color:var(--ink);font-family:"Segoe UI","Microsoft YaHei",Arial,sans-serif}
    main{width:min(980px,calc(100% - 32px));margin:32px auto 72px}
    header{padding:30px;border-bottom:4px solid var(--ink);background:var(--card)}
    header small,.section-heading small{color:var(--accent);font-size:11px;font-weight:800;letter-spacing:.12em;text-transform:uppercase}
    h1{margin:10px 0 8px;font-family:Georgia,"Times New Roman",serif;font-size:42px;font-weight:500;letter-spacing:-.035em}
    header p{margin:0;color:var(--muted);line-height:1.7}
    .meta{display:flex;flex-wrap:wrap;gap:8px 18px;margin-top:18px;color:var(--muted);font-size:12px}
    .kpis{display:grid;grid-template-columns:repeat(4,1fr);gap:10px;margin:14px 0}
    .kpis article{padding:18px;border:1px solid var(--line);background:var(--card)}
    .kpis span{display:block;color:var(--muted);font-size:11px}
    .kpis strong{display:block;margin-top:7px;font-size:25px;font-variant-numeric:tabular-nums}
    .occupancy,.report-section{position:relative;margin-top:14px;padding:22px;border:1px solid var(--line);background:var(--card);break-inside:avoid}
    .occupancy h2,.section-heading h2{margin:5px 0 0;font-size:24px}
    .occupancy table{width:100%;margin-top:16px;border-collapse:collapse;font-size:12px}
    .occupancy th,.occupancy td{padding:10px;border:1px solid var(--line);text-align:left}
    .occupancy th{background:#172a32;color:#fff}
    .section-number{position:absolute;top:19px;right:22px;color:#d8d2c7;font-family:Georgia,serif;font-size:28px}
    figure{margin:18px 0 0;padding:18px;border:1px solid #ebe6dc;background:#fff}
    figcaption{margin-bottom:14px;color:var(--muted);font-size:11px}
    .overview-snapshot{margin:14px 0;padding:18px;border:1px solid var(--line);background:var(--card)}
    .overview-snapshot h2{margin:4px 0 12px;font-size:22px}
    .overview-snapshot img,.chart-image{display:block;width:100%;height:auto;background:#fff}
    .chart-image{max-width:900px;margin:0 auto}
    .bars{display:grid;gap:9px}
    .bar-label{display:flex;justify-content:space-between;gap:16px;margin-bottom:4px;font-size:12px}
    .bar-label span{overflow-wrap:anywhere}
    .bar-label strong{flex:0 0 auto;font-variant-numeric:tabular-nums}
    .bar-label small{color:var(--muted);font-weight:600}
    .bar-track{height:8px;overflow:hidden;background:#ece8df}
    .bar-track i{display:block;height:100%;background:var(--teal)}
    .analysis{margin-top:12px;padding:2px 0;background:transparent}
    .analysis strong{color:var(--accent);font-size:10px;letter-spacing:.12em}
    .analysis p{margin:8px 0 0;font-size:13px;line-height:1.78}
    .source{margin:18px 2px;color:var(--muted);font-size:11px;line-height:1.6}
    .source a{color:var(--teal)}
    @media(max-width:720px){main{width:min(100% - 16px,980px);margin-top:8px}.kpis{grid-template-columns:repeat(2,1fr)}header,.occupancy,.report-section{padding:16px}h1{font-size:32px}.occupancy{overflow:auto}}
    @media print{@page{size:A4 landscape;margin:9mm}body{background:#fff}main{width:100%;margin:0}.report-section,.occupancy{break-inside:avoid;page-break-inside:avoid}.source a{color:inherit;text-decoration:none}}
  </style>
</head>
<body>
  <main>
    <header>
      <small>SURVEY POOL · WEEKLY TALENT UPDATE</small>
      <h1>Survey Pool 人才分析报告</h1>
      <p>面向人才调配与项目匹配的每周资源池快照。</p>
      <div class="meta">
        <span>周报周期：${escapeHtml(period)}</span>
        <span>数据文件：${escapeHtml(fileName)}</span>
        <span>工作表：${escapeHtml(sheetName)}</span>
        <span>生成时间：${escapeHtml(new Date().toLocaleString("zh-CN"))}</span>
      </div>
    </header>
    <section class="overview-snapshot">
      <small>SECTION 1 · LOADED DATA OVERVIEW</small>
      <h2>1、已载入数据的总览</h2>
      <img src="data:image/png;base64,${overviewImage.base64}" alt="已载入 Survey Pool 数据的总览网页快照">
    </section>
    <div class="kpis">${cards
      .map(([label, value]) => `<article><span>${escapeHtml(label)}</span><strong>${escapeHtml(value)}</strong></article>`)
      .join("")}</div>
    <section class="occupancy">
      <small>SECTION 2</small>
      <h2>2、人才库占用报告</h2>
      <table>
        <thead><tr><th>Week</th><th>Total HCs</th><th>Occupied</th><th>Available</th><th>Occupied Rate</th><th>Comment</th></tr></thead>
        <tbody><tr>
          <td>${escapeHtml(period)}</td>
          <td>${total.toLocaleString()}</td>
          <td>${occupied === null ? "待填写" : occupied.toLocaleString()}</td>
          <td>${available === null ? "待填写" : available.toLocaleString()}</td>
          <td>${escapeHtml(occupiedRate)}</td>
          <td>${escapeHtml(occupancyComment)}</td>
        </tr></tbody>
      </table>
    </section>
    <section class="occupancy">
      <small>SECTION 3</small>
      <h2>3、人力画像（Survey Pool）分析报告</h2>
      <p class="source">以下图表均按当前 Survey Pool 与筛选条件自动生成；图表上方为数据分布，下方为对应解读。</p>
    </section>
    ${reportSections}
    <p class="source">在线查看与重新上传数据：<a href="${PUBLIC_DASHBOARD_URL}">${PUBLIC_DASHBOARD_URL}</a></p>
  </main>
</body>
</html>`;
}

type EmailChartImage = {
  key: DimensionKey;
  cid: string;
  filename: string;
  base64: string;
};

const EMAIL_CHART_COLORS = [
  "#287f76",
  "#ee6b4d",
  "#cf9c63",
  "#5b7680",
  "#94a985",
  "#b57873",
];

function fitCanvasLabel(
  context: CanvasRenderingContext2D,
  label: string,
  maxWidth: number,
) {
  if (context.measureText(label).width <= maxWidth) return label;
  let value = label;
  while (value.length > 2 && context.measureText(`${value}…`).width > maxWidth) {
    value = value.slice(0, -1);
  }
  return `${value}…`;
}

function drawEmailChartHeader(
  context: CanvasRenderingContext2D,
  title: string,
  total: number,
) {
  context.fillStyle = "#172a32";
  context.font = '700 28px "Segoe UI","Microsoft YaHei",Arial,sans-serif';
  context.fillText(title, 40, 50);
  context.fillStyle = "#66777c";
  context.font = '400 14px "Segoe UI","Microsoft YaHei",Arial,sans-serif';
  context.fillText(
    `人数及占当前 Survey Pool 样本比例 · n=${total.toLocaleString()}`,
    40,
    76,
  );
}

function collapseEmailChartRows(
  rows: { label: string; value: number }[],
  limit: number,
) {
  if (rows.length <= limit) return rows;
  const visible = rows.slice(0, limit - 1);
  const remainder = rows.slice(limit - 1).reduce((sum, row) => sum + row.value, 0);
  return [...visible, { label: "其他", value: remainder }];
}

function createEmailDonutChart(
  section: ReportSectionData,
  total: number,
): EmailChartImage {
  const rows = collapseEmailChartRows(section.rows, 8);
  const width = 980;
  const height = Math.max(520, 128 + rows.length * 44);
  const canvas = document.createElement("canvas");
  canvas.width = width;
  canvas.height = height;
  const context = canvas.getContext("2d")!;
  context.fillStyle = "#fffdf9";
  context.fillRect(0, 0, width, height);
  drawEmailChartHeader(context, section.dimension.label, total);

  const centerX = 250;
  const centerY = Math.round(height / 2) + 18;
  const radius = 145;
  const innerRadius = 82;
  const sum = rows.reduce((value, row) => value + row.value, 0) || 1;
  let startAngle = -Math.PI / 2;
  rows.forEach((row, index) => {
    const angle = (row.value / sum) * Math.PI * 2;
    context.beginPath();
    context.arc(centerX, centerY, radius, startAngle, startAngle + angle);
    context.arc(centerX, centerY, innerRadius, startAngle + angle, startAngle, true);
    context.closePath();
    context.fillStyle = EMAIL_CHART_COLORS[index % EMAIL_CHART_COLORS.length];
    context.fill();
    startAngle += angle;
  });
  context.fillStyle = "#172a32";
  context.textAlign = "center";
  context.font = '700 27px "Segoe UI","Microsoft YaHei",Arial,sans-serif';
  context.fillText(total.toLocaleString(), centerX, centerY + 1);
  context.fillStyle = "#66777c";
  context.font = '400 13px "Segoe UI","Microsoft YaHei",Arial,sans-serif';
  context.fillText("分析人数", centerX, centerY + 27);

  context.textAlign = "left";
  rows.forEach((row, index) => {
    const y = 126 + index * 44;
    context.fillStyle = EMAIL_CHART_COLORS[index % EMAIL_CHART_COLORS.length];
    context.fillRect(485, y - 12, 16, 16);
    context.fillStyle = "#172a32";
    context.font = '600 16px "Segoe UI","Microsoft YaHei",Arial,sans-serif';
    context.fillText(fitCanvasLabel(context, row.label, 280), 515, y + 1);
    context.fillStyle = "#66777c";
    context.font = '600 14px "Segoe UI","Microsoft YaHei",Arial,sans-serif';
    context.textAlign = "right";
    context.fillText(
      `${row.value.toLocaleString()} · ${pct(row.value, total)}`,
      930,
      y + 1,
    );
    context.textAlign = "left";
  });

  return {
    key: section.dimension.key,
    cid: `survey-pool-${section.dimension.key}@report`,
    filename: `survey-pool-${section.dimension.key}.png`,
    base64: canvas.toDataURL("image/png").split(",")[1],
  };
}

function createEmailColumnChart(
  section: ReportSectionData,
  total: number,
): EmailChartImage {
  const rows = section.rows.slice(0, 8);
  const width = 980;
  const height = 560;
  const canvas = document.createElement("canvas");
  canvas.width = width;
  canvas.height = height;
  const context = canvas.getContext("2d")!;
  context.fillStyle = "#fffdf9";
  context.fillRect(0, 0, width, height);
  drawEmailChartHeader(context, section.dimension.label, total);

  const left = 58;
  const right = 34;
  const top = 120;
  const bottom = 92;
  const chartWidth = width - left - right;
  const chartHeight = height - top - bottom;
  const max = Math.max(...rows.map((row) => row.value), 1);
  const slotWidth = chartWidth / Math.max(rows.length, 1);
  context.strokeStyle = "#d9d4ca";
  context.lineWidth = 1;
  context.beginPath();
  context.moveTo(left, top + chartHeight);
  context.lineTo(width - right, top + chartHeight);
  context.stroke();

  rows.forEach((row, index) => {
    const barWidth = Math.min(slotWidth * 0.62, 86);
    const barHeight = (row.value / max) * chartHeight;
    const x = left + index * slotWidth + (slotWidth - barWidth) / 2;
    const y = top + chartHeight - barHeight;
    context.fillStyle = EMAIL_CHART_COLORS[index % EMAIL_CHART_COLORS.length];
    context.fillRect(x, y, barWidth, barHeight);
    context.fillStyle = "#172a32";
    context.textAlign = "center";
    context.font = '700 13px "Segoe UI","Microsoft YaHei",Arial,sans-serif';
    context.fillText(row.value.toLocaleString(), x + barWidth / 2, Math.max(y - 10, top - 5));
    context.fillStyle = "#66777c";
    context.font = '500 12px "Segoe UI","Microsoft YaHei",Arial,sans-serif';
    const label = fitCanvasLabel(context, row.label, slotWidth - 8);
    context.fillText(label, x + barWidth / 2, top + chartHeight + 24);
    context.font = '500 11px "Segoe UI","Microsoft YaHei",Arial,sans-serif';
    context.fillText(pct(row.value, total), x + barWidth / 2, top + chartHeight + 44);
  });
  context.textAlign = "left";

  return {
    key: section.dimension.key,
    cid: `survey-pool-${section.dimension.key}@report`,
    filename: `survey-pool-${section.dimension.key}.png`,
    base64: canvas.toDataURL("image/png").split(",")[1],
  };
}

function createEmailBarChart(
  section: ReportSectionData,
  total: number,
): EmailChartImage {
  const limit =
    section.dimension.key === "domain"
      ? 20
      : section.dimension.key === "country"
        ? 15
        : 10;
  const rows = section.rows.slice(0, limit);
  const width = 980;
  const rowHeight = 34;
  const height = Math.max(430, 118 + rows.length * rowHeight);
  const canvas = document.createElement("canvas");
  canvas.width = width;
  canvas.height = height;
  const context = canvas.getContext("2d")!;
  context.fillStyle = "#fffdf9";
  context.fillRect(0, 0, width, height);
  drawEmailChartHeader(context, section.dimension.label, total);

  const labelWidth = 265;
  const barLeft = labelWidth + 30;
  const chartRight = 835;
  const max = Math.max(...rows.map((row) => row.value), 1);
  rows.forEach((row, index) => {
    const y = 108 + index * rowHeight;
    const barWidth = Math.max(((chartRight - barLeft) * row.value) / max, 3);
    context.fillStyle = "#172a32";
    context.textAlign = "right";
    context.font = '600 13px "Segoe UI","Microsoft YaHei",Arial,sans-serif';
    context.fillText(fitCanvasLabel(context, row.label, labelWidth - 24), labelWidth, y + 15);
    context.fillStyle = "#ece8df";
    context.fillRect(barLeft, y + 3, chartRight - barLeft, 16);
    context.fillStyle = EMAIL_CHART_COLORS[index % EMAIL_CHART_COLORS.length];
    context.fillRect(barLeft, y + 3, barWidth, 16);
    context.fillStyle = "#172a32";
    context.textAlign = "left";
    context.font = '700 12px "Segoe UI","Microsoft YaHei",Arial,sans-serif';
    context.fillText(
      `${row.value.toLocaleString()} · ${pct(row.value, total)}`,
      chartRight + 14,
      y + 16,
    );
  });
  context.textAlign = "left";

  return {
    key: section.dimension.key,
    cid: `survey-pool-${section.dimension.key}@report`,
    filename: `survey-pool-${section.dimension.key}.png`,
    base64: canvas.toDataURL("image/png").split(",")[1],
  };
}

function createEmailChartImage(
  section: ReportSectionData,
  total: number,
): EmailChartImage {
  if (["hours", "english", "education"].includes(section.dimension.key)) {
    return createEmailDonutChart(section, total);
  }
  if (section.dimension.key === "experience") {
    return createEmailColumnChart(section, total);
  }
  return createEmailBarChart(section, total);
}

type EmailOverviewImage = {
  cid: string;
  filename: string;
  base64: string;
};

function drawRoundedRect(
  context: CanvasRenderingContext2D,
  x: number,
  y: number,
  width: number,
  height: number,
  radius: number,
) {
  const r = Math.min(radius, width / 2, height / 2);
  context.beginPath();
  context.moveTo(x + r, y);
  context.lineTo(x + width - r, y);
  context.quadraticCurveTo(x + width, y, x + width, y + r);
  context.lineTo(x + width, y + height - r);
  context.quadraticCurveTo(x + width, y + height, x + width - r, y + height);
  context.lineTo(x + r, y + height);
  context.quadraticCurveTo(x, y + height, x, y + height - r);
  context.lineTo(x, y + r);
  context.quadraticCurveTo(x, y, x + r, y);
  context.closePath();
}

function createEmailOverviewImage({
  fileName,
  sheetName,
  rowCount,
  filteredCount,
  headerCount,
  updatedAt,
  countryCount,
  languageCount,
  projectPeople,
  completeness,
  countryRows,
  englishRows,
  experienceRows,
}: {
  fileName: string;
  sheetName: string;
  rowCount: number;
  filteredCount: number;
  headerCount: number;
  updatedAt: Date | null;
  countryCount: number;
  languageCount: number;
  projectPeople: number;
  completeness: number;
  countryRows: { label: string; value: number }[];
  englishRows: { label: string; value: number }[];
  experienceRows: { label: string; value: number }[];
}): EmailOverviewImage {
  const width = 1200;
  const height = 760;
  const canvas = document.createElement("canvas");
  canvas.width = width;
  canvas.height = height;
  const context = canvas.getContext("2d")!;
  context.fillStyle = "#f5f2ea";
  context.fillRect(0, 0, width, height);

  context.fillStyle = "#ee6b4d";
  context.font = '800 13px "Segoe UI","Microsoft YaHei",Arial,sans-serif';
  context.fillText("TALENT DATA VIEW", 46, 58);
  context.fillStyle = "#172a32";
  context.font = '500 64px Georgia,"Times New Roman",serif';
  context.fillText("Survey Pool", 46, 130);
  context.fillStyle = "#66777c";
  context.font = '400 16px "Segoe UI","Microsoft YaHei",Arial,sans-serif';
  context.fillText("本次上传数据的总览快照 · 图表、人数与邮件分析使用同一份数据", 48, 166);

  drawRoundedRect(context, 660, 32, 494, 156, 20);
  context.fillStyle = "#fffdf9";
  context.fill();
  context.setLineDash([5, 5]);
  context.strokeStyle = "#aeb7b5";
  context.lineWidth = 1;
  context.stroke();
  context.setLineDash([]);
  drawRoundedRect(context, 694, 68, 54, 54, 14);
  context.fillStyle = "#172a32";
  context.fill();
  context.fillStyle = "#fff";
  context.textAlign = "center";
  context.font = '500 28px "Segoe UI Symbol","Segoe UI",sans-serif';
  context.fillText("↑", 721, 105);
  context.textAlign = "left";
  context.fillStyle = "#172a32";
  context.font = '700 19px "Segoe UI","Microsoft YaHei",Arial,sans-serif';
  context.fillText("已载入 Survey Pool", 772, 87);
  context.fillStyle = "#66777c";
  context.font = '400 13px "Segoe UI","Microsoft YaHei",Arial,sans-serif';
  context.fillText(
    fitCanvasLabel(context, fileName || "Survey Pool", 330),
    772,
    113,
  );
  context.fillText(
    `${sheetName || "survey pool"} · ${rowCount.toLocaleString()} 行 · ${headerCount} 个字段`,
    772,
    137,
  );
  context.fillStyle = "#287f76";
  context.font = '700 12px "Segoe UI","Microsoft YaHei",Arial,sans-serif';
  context.fillText(
    `更新时间 ${updatedAt ? updatedAt.toLocaleTimeString("zh-CN", { hour: "2-digit", minute: "2-digit" }) : "—"}`,
    772,
    161,
  );

  drawRoundedRect(context, 46, 210, 1108, 62, 12);
  context.fillStyle = "#fffdf9";
  context.fill();
  context.strokeStyle = "#ddd9cf";
  context.stroke();
  context.fillStyle = "#46a778";
  context.beginPath();
  context.arc(70, 241, 6, 0, Math.PI * 2);
  context.fill();
  context.fillStyle = "#172a32";
  context.font = '700 15px "Segoe UI","Microsoft YaHei",Arial,sans-serif';
  context.fillText(fitCanvasLabel(context, fileName || "Survey Pool", 420), 91, 247);
  context.fillStyle = "#66777c";
  context.font = '400 12px "Segoe UI","Microsoft YaHei",Arial,sans-serif';
  context.fillText(
    `${sheetName || "survey pool"} · 原始 ${rowCount.toLocaleString()} 行 · 当前分析 ${filteredCount.toLocaleString()} 人`,
    520,
    246,
  );

  const metrics = [
    ["筛选后人才", filteredCount.toLocaleString()],
    ["覆盖国家 / 地区", countryCount.toLocaleString()],
    ["可用语言", languageCount.toLocaleString()],
    ["有项目经验", pct(projectPeople, Math.max(filteredCount, 1))],
    ["核心字段完整度", `${completeness}%`],
  ];
  const cardGap = 12;
  const cardWidth = (1108 - cardGap * 4) / 5;
  metrics.forEach(([label, value], index) => {
    const x = 46 + index * (cardWidth + cardGap);
    drawRoundedRect(context, x, 290, cardWidth, 112, 12);
    context.fillStyle = index === 0 ? "#172a32" : "#fffdf9";
    context.fill();
    context.strokeStyle = "#ddd9cf";
    context.stroke();
    context.fillStyle = index === 0 ? "rgba(255,255,255,.7)" : "#66777c";
    context.font = '700 12px "Segoe UI","Microsoft YaHei",Arial,sans-serif';
    context.fillText(label, x + 18, 321);
    context.fillStyle = index === 0 ? "#fff" : "#172a32";
    context.font = '600 34px "Segoe UI","Microsoft YaHei",Arial,sans-serif';
    context.fillText(value, x + 18, 370);
  });

  const chartY = 422;
  const chartHeight = 292;
  const chartWidth = 354;
  const chartXs = [46, 423, 800];
  chartXs.forEach((x) => {
    drawRoundedRect(context, x, chartY, chartWidth, chartHeight, 14);
    context.fillStyle = "#fffdf9";
    context.fill();
    context.strokeStyle = "#ddd9cf";
    context.stroke();
  });

  context.fillStyle = "#172a32";
  context.font = '700 18px "Segoe UI","Microsoft YaHei",Arial,sans-serif';
  context.fillText("国家 / 地区分布", 66, 458);
  const countryTop = countryRows.slice(0, 5);
  const countryMax = Math.max(...countryTop.map((row) => row.value), 1);
  countryTop.forEach((row, index) => {
    const y = 485 + index * 41;
    context.fillStyle = "#172a32";
    context.font = '600 11px "Segoe UI","Microsoft YaHei",Arial,sans-serif';
    context.fillText(fitCanvasLabel(context, row.label, 105), 66, y + 12);
    context.fillStyle = "#ece8df";
    context.fillRect(174, y, 148, 12);
    context.fillStyle = index === 0 ? "#ee6b4d" : "#287f76";
    context.fillRect(174, y, Math.max((row.value / countryMax) * 148, 3), 12);
    context.fillStyle = "#66777c";
    context.font = '700 10px "Segoe UI","Microsoft YaHei",Arial,sans-serif';
    context.fillText(row.value.toLocaleString(), 330, y + 11);
  });

  context.fillStyle = "#172a32";
  context.font = '700 18px "Segoe UI","Microsoft YaHei",Arial,sans-serif';
  context.fillText("英语等级", 443, 458);
  const englishTop = collapseEmailChartRows(englishRows, 6);
  const englishSum = englishTop.reduce((sum, row) => sum + row.value, 0) || 1;
  let angle = -Math.PI / 2;
  englishTop.forEach((row, index) => {
    const next = angle + (row.value / englishSum) * Math.PI * 2;
    context.beginPath();
    context.arc(512, 575, 70, angle, next);
    context.arc(512, 575, 39, next, angle, true);
    context.closePath();
    context.fillStyle = EMAIL_CHART_COLORS[index % EMAIL_CHART_COLORS.length];
    context.fill();
    angle = next;
  });
  context.fillStyle = "#172a32";
  context.textAlign = "center";
  context.font = '700 17px "Segoe UI","Microsoft YaHei",Arial,sans-serif';
  context.fillText(filteredCount.toLocaleString(), 512, 581);
  context.textAlign = "left";
  englishTop.slice(0, 5).forEach((row, index) => {
    const y = 500 + index * 34;
    context.fillStyle = EMAIL_CHART_COLORS[index % EMAIL_CHART_COLORS.length];
    context.fillRect(610, y, 10, 10);
    context.fillStyle = "#172a32";
    context.font = '600 10px "Segoe UI","Microsoft YaHei",Arial,sans-serif';
    context.fillText(fitCanvasLabel(context, row.label, 120), 630, y + 9);
    context.fillStyle = "#66777c";
    context.fillText(pct(row.value, Math.max(filteredCount, 1)), 740, y + 9);
  });

  context.fillStyle = "#172a32";
  context.font = '700 18px "Segoe UI","Microsoft YaHei",Arial,sans-serif';
  context.fillText("工作经验", 820, 458);
  const experienceTop = experienceRows.slice(0, 6);
  const experienceMax = Math.max(...experienceTop.map((row) => row.value), 1);
  const baseY = 664;
  experienceTop.forEach((row, index) => {
    const slot = 50;
    const barHeight = (row.value / experienceMax) * 140;
    const x = 826 + index * slot;
    context.fillStyle = EMAIL_CHART_COLORS[index % EMAIL_CHART_COLORS.length];
    context.fillRect(x, baseY - barHeight, 32, barHeight);
    context.fillStyle = "#66777c";
    context.textAlign = "center";
    context.font = '600 9px "Segoe UI","Microsoft YaHei",Arial,sans-serif';
    context.fillText(row.value.toLocaleString(), x + 16, baseY - barHeight - 7);
    context.fillText(fitCanvasLabel(context, row.label, 45), x + 16, baseY + 18);
  });
  context.textAlign = "left";

  return {
    cid: "survey-pool-overview@report",
    filename: "survey-pool-loaded-overview.png",
    base64: canvas.toDataURL("image/png").split(",")[1],
  };
}

function BarChart({
  title,
  eyebrow,
  rows,
  total,
  limit = 7,
}: {
  title: string;
  eyebrow: string;
  rows: { label: string; value: number }[];
  total: number;
  limit?: number;
}) {
  const top = rows.slice(0, limit);
  const max = Math.max(...top.map((row) => row.value), 1);
  return (
    <article className="chart-card">
      <div className="chart-title">
        <div>
          <span>{eyebrow}</span>
          <h3>{title}</h3>
        </div>
        <strong>{rows.length} 项</strong>
      </div>
      {top.length ? (
        <div className="bars">
          {top.map((row, index) => (
            <div className="bar-row" key={row.label}>
              <div className="bar-meta">
                <span title={row.label}>{row.label}</span>
                <b>
                  {row.value} <small>{pct(row.value, total)}</small>
                </b>
              </div>
              <div className="bar-track">
                <i
                  style={{
                    width: `${Math.max((row.value / max) * 100, 3)}%`,
                    opacity: 1 - index * 0.075,
                  }}
                />
              </div>
            </div>
          ))}
        </div>
      ) : (
        <div className="chart-empty">
          <span>—</span>
          <p>当前文件未识别到该字段</p>
        </div>
      )}
    </article>
  );
}

const CHART_COLORS = ["#287f76", "#ee6b4d", "#cf9c63", "#5b7680", "#94a985", "#b57873"];

function DonutChart({
  title,
  eyebrow,
  rows,
  total,
  limit = 6,
  collapseRemainder = false,
}: {
  title: string;
  eyebrow: string;
  rows: { label: string; value: number }[];
  total: number;
  limit?: number;
  collapseRemainder?: boolean;
}) {
  const top = collapseRemainder
    ? collapseEmailChartRows(rows, limit)
    : rows.slice(0, limit);
  const sum = top.reduce((value, row) => value + row.value, 0);
  const stops = top.reduce<{ cursor: number; values: string[] }>(
    (state, row, index) => {
      const end = state.cursor + (sum ? (row.value / sum) * 360 : 0);
      return {
        cursor: end,
        values: [
          ...state.values,
          `${CHART_COLORS[index % CHART_COLORS.length]} ${state.cursor}deg ${end}deg`,
        ],
      };
    },
    { cursor: 0, values: [] },
  ).values;
  return (
    <article className="chart-card">
      <div className="chart-title">
        <div><span>{eyebrow}</span><h3>{title}</h3></div>
        <strong>{rows.length} 项</strong>
      </div>
      {top.length ? (
        <div className="donut-layout">
          <div
            className="donut"
            style={{ background: `conic-gradient(${stops.join(",")})` }}
            aria-label={`${title}环形图`}
          >
            <div><strong>{total}</strong><span>人才</span></div>
          </div>
          <div className="donut-legend">
            {top.map((row, index) => (
              <div key={row.label}>
                <i style={{ background: CHART_COLORS[index % CHART_COLORS.length] }} />
                <span title={row.label}>{row.label}</span>
                <b>{pct(row.value, total)}</b>
              </div>
            ))}
          </div>
        </div>
      ) : (
        <div className="chart-empty"><span>—</span><p>当前文件未识别到该字段</p></div>
      )}
    </article>
  );
}

function ColumnChart({
  title,
  eyebrow,
  rows,
}: {
  title: string;
  eyebrow: string;
  rows: { label: string; value: number }[];
}) {
  const top = rows.slice(0, 8);
  const max = Math.max(...top.map((row) => row.value), 1);
  return (
    <article className="chart-card">
      <div className="chart-title">
        <div><span>{eyebrow}</span><h3>{title}</h3></div>
        <strong>{rows.length} 项</strong>
      </div>
      {top.length ? (
        <div className="columns">
          {top.map((row, index) => (
            <div className="column-item" key={row.label}>
              <div className="column-value">{row.value}</div>
              <div className="column-track">
                <i
                  style={{
                    height: `${Math.max((row.value / max) * 100, 6)}%`,
                    background: CHART_COLORS[index % CHART_COLORS.length],
                  }}
                />
              </div>
              <span title={row.label}>{row.label}</span>
            </div>
          ))}
        </div>
      ) : (
        <div className="chart-empty"><span>—</span><p>当前文件未识别到该字段</p></div>
      )}
    </article>
  );
}

function TagCloud({
  title,
  eyebrow,
  rows,
}: {
  title: string;
  eyebrow: string;
  rows: { label: string; value: number }[];
}) {
  const top = rows.slice(0, 22);
  const max = Math.max(...top.map((row) => row.value), 1);
  const min = Math.min(...top.map((row) => row.value), max);
  const logMin = Math.log1p(min);
  const logRange = Math.max(Math.log1p(max) - logMin, 1);
  return (
    <article className="chart-card">
      <div className="chart-title">
        <div><span>{eyebrow}</span><h3>{title}</h3></div>
        <strong>{rows.length} 项</strong>
      </div>
      {top.length ? (
        <div className="tag-cloud" role="list" aria-label={`${title}词云，字号按人数缩放`}>
          {top.map((row, index) => {
            const weight = (Math.log1p(row.value) - logMin) / logRange;
            const fontSize = 12 + Math.sqrt(Math.max(weight, 0)) * 28;
            const fontWeight = Math.round(520 + weight * 260);
            return (
              <span
                key={row.label}
                role="listitem"
                style={{
                  color: CHART_COLORS[index % CHART_COLORS.length],
                  fontSize: `${fontSize.toFixed(1)}px`,
                  fontWeight,
                }}
                title={`${row.label}：${row.value.toLocaleString()} 人`}
                aria-label={`${row.label}，${row.value.toLocaleString()} 人`}
              >
                <span>{row.label}</span>
                <b>{row.value.toLocaleString()}</b>
              </span>
            );
          })}
        </div>
      ) : (
        <div className="chart-empty"><span>—</span><p>当前文件未识别到该字段</p></div>
      )}
    </article>
  );
}

function DimensionChart({
  dimension,
  rows,
  total,
}: {
  dimension: Dimension;
  rows: { label: string; value: number }[];
  total: number;
}) {
  if (["language", "education", "projectType", "platform"].includes(dimension.key)) {
    return <DonutChart title={dimension.label} eyebrow={dimension.eyebrow} rows={rows} total={total} />;
  }
  if (["english", "hours", "experience", "projectCount"].includes(dimension.key)) {
    return <ColumnChart title={dimension.label} eyebrow={dimension.eyebrow} rows={rows} />;
  }
  if (["role", "skill", "domain"].includes(dimension.key)) {
    return <TagCloud title={dimension.label} eyebrow={dimension.eyebrow} rows={rows} />;
  }
  return <BarChart title={dimension.label} eyebrow={dimension.eyebrow} rows={rows} total={total} />;
}

function ReportDimensionChart({
  dimension,
  rows,
  total,
}: {
  dimension: Dimension;
  rows: { label: string; value: number }[];
  total: number;
}) {
  if (["hours", "english", "education"].includes(dimension.key)) {
    return (
      <DonutChart
        title={dimension.label}
        eyebrow={`${dimension.eyebrow} · 环形图`}
        rows={rows}
        total={total}
        limit={8}
        collapseRemainder
      />
    );
  }
  if (dimension.key === "experience") {
    return (
      <ColumnChart
        title={dimension.label}
        eyebrow={`${dimension.eyebrow} · 柱状图`}
        rows={rows}
      />
    );
  }
  const limit =
    dimension.key === "domain"
      ? 20
      : dimension.key === "country"
        ? 15
        : 10;
  return (
    <BarChart
      title={dimension.label}
      eyebrow={`${dimension.eyebrow} · 横向条形图`}
      rows={rows}
      total={total}
      limit={limit}
    />
  );
}

function summarizeTop(
  rows: { label: string; value: number }[],
  total: number,
  limit = 3,
) {
  return rows
    .slice(0, limit)
    .map((row) => `${row.label} ${row.value.toLocaleString()}人（${pct(row.value, total)}）`)
    .join("、");
}

function countMatching(
  rows: { label: string; value: number }[],
  pattern: RegExp,
) {
  return rows
    .filter((row) => pattern.test(row.label))
    .reduce((sum, row) => sum + row.value, 0);
}

function buildNarrative(
  dimension: Dimension,
  rows: { label: string; value: number }[],
  total: number,
) {
  if (!rows.length || !total) return "当前筛选范围内未识别到可用于分析的有效数据。";
  const top = rows[0];
  const topThree = rows.slice(0, 3).reduce((sum, row) => sum + row.value, 0);
  const opening = `当前 Survey Pool 的${dimension.label}中，${top.label}规模最大，共${top.value.toLocaleString()}人（${pct(top.value, total)}）。`;

  if (dimension.key === "country") {
    return `${opening}其后主要为${summarizeTop(rows.slice(1), total, 3)}。前四个国家/地区合计覆盖${pct(rows.slice(0, 4).reduce((sum, row) => sum + row.value, 0), total)}的人才，资源池已覆盖${rows.length}个国家/地区，能够支持多区域及多语言项目的人才匹配。`;
  }
  if (dimension.key === "language") {
    return `${opening}排名靠前的语言包括${summarizeTop(rows, total, 4)}。当前共识别${rows.length}种母语或外语能力，多选语言会分别计数，体现了人才库的多语种覆盖广度。`;
  }
  if (dimension.key === "langCountry") {
    return `${opening}主要语种—国家组合为${summarizeTop(rows, total, 5)}。该维度可直接用于按目标市场定位可调配资源；同一人才拥有多个组合时会分别计数。`;
  }
  if (dimension.key === "hours") {
    const fourPlus = rows
      .filter(
        (row) =>
          !/0\s*[-–]\s*4|<\s*4|less than 4|under 4|below 4|低于4|4小时以下|missing|未填写|n\/a|other/i.test(
            row.label,
          ),
      )
      .reduce((sum, row) => sum + row.value, 0);
    return `${opening}完整分布中，${summarizeTop(rows, total, 4)}。按已填写的工时区间估算，每日可投入4小时及以上的资源约${fourPlus.toLocaleString()}人（${pct(fourPlus, total)}），可作为项目排期与容量评估的主要参考。`;
  }
  if (dimension.key === "english") {
    const b2Plus = countMatching(rows, /native|mother tongue|母语|c2|c1|b2/i);
    const c1Plus = countMatching(rows, /native|mother tongue|母语|c2|c1/i);
    return `${opening}B2及以上英语资源约${b2Plus.toLocaleString()}人（${pct(b2Plus, total)}），其中C1、C2或母语级资源约${c1Plus.toLocaleString()}人（${pct(c1Plus, total)}）。这部分人才可优先匹配对英文沟通和内容理解要求较高的项目。`;
  }
  if (dimension.key === "education") {
    const bachelorPlus = countMatching(rows, /bachelor|master|doctor|phd|本科|硕士|博士/i);
    return `${opening}主要学历层级为${summarizeTop(rows, total, 5)}。本科及以上学历资源约${bachelorPlus.toLocaleString()}人（${pct(bachelorPlus, total)}），能够为常规项目与高复杂度专业项目提供不同层次的人才储备。`;
  }
  if (dimension.key === "experience") {
    const experienced = countMatching(rows, /3\s*[-–]\s*5|5\s*[-–]\s*10|>\s*5|more than 5|5\+|10\+|3 years or more|3年以上/i);
    return `${opening}主要经验区间为${summarizeTop(rows, total, 4)}。明确标注3年以上经验的资源约${experienced.toLocaleString()}人（${pct(experienced, total)}），可作为中高级项目、质检和培训岗位的重点候选池。`;
  }
  if (dimension.key === "projectType" || dimension.key === "businessLine" || dimension.key === "dataType") {
    return `${opening}前三类分别为${summarizeTop(rows, total, 3)}，合计覆盖${pct(topThree, total)}的人才。资源主要集中在头部方向，同时保留${rows.length}个细分类型，可结合项目需求进一步筛选匹配。`;
  }
  if (dimension.key === "role") {
    return `${opening}主要角色包括${summarizeTop(rows, total, 6)}。该分布可用于快速识别 Labeler、QA、BPO QA、Trainer 等不同层级的人才储备，并支持按项目质量要求进行组合配置。`;
  }
  if (dimension.key === "domain") {
    return `${opening}头部专业领域为${summarizeTop(rows, total, 5)}。当前共覆盖${rows.length}个专业方向，技术、语言、人文及业务类背景共同构成多元人才结构，可支撑专业领域项目的定向匹配。`;
  }
  if (dimension.key === "skill") {
    return `${opening}高频技能包括${summarizeTop(rows, total, 6)}。当前共识别${rows.length}项软件或专业技能，可结合 Domain、语言与项目经验筛选复合型人才。`;
  }
  return `${opening}主要分布为${summarizeTop(rows, total, 5)}，前三项合计覆盖${pct(topThree, total)}的人才。该字段可与地域、语言及项目经验联动筛选，用于进一步定位目标人才群体。`;
}

const ENGLISH_REPORT_LABELS: Partial<Record<DimensionKey, string>> = {
  hours: "Working Hours",
  english: "English Level",
  experience: "Years of Work Experience",
  businessLine: "Business Line",
  education: "Education",
  country: "Country / Region",
  domain: "Major / Domain",
};

const ENGLISH_REPORT_EYEBROWS: Partial<Record<DimensionKey, string>> = {
  hours: "WORKING HOURS",
  english: "ENGLISH LEVEL",
  experience: "WORK EXPERIENCE",
  businessLine: "BUSINESS LINE",
  education: "EDUCATION",
  country: "RESIDENT COUNTRY / REGION",
  domain: "MAJOR / DOMAIN",
};

function buildEnglishNarrative(
  dimension: Dimension,
  rows: { label: string; value: number }[],
  total: number,
) {
  if (!rows.length || !total) {
    return `No usable ${ENGLISH_REPORT_LABELS[dimension.key] ?? dimension.label.toLowerCase()} data was identified in the current Survey Pool.`;
  }
  const top = rows[0];
  const topThree = rows.slice(0, 3).reduce((sum, row) => sum + row.value, 0);
  const topItems = rows
    .slice(0, 5)
    .map(
      (row) =>
        `${row.label} (${row.value.toLocaleString()}, ${pct(row.value, total)})`,
    )
    .join(", ");
  const label = ENGLISH_REPORT_LABELS[dimension.key] ?? dimension.label;
  if (dimension.key === "hours") {
    const fourPlus = rows
      .filter(
        (row) =>
          !/0\s*[-–]\s*4|<\s*4|less than 4|under 4|below 4|低于4|4小时以下|missing|未填写|n\/a|other/i.test(
            row.label,
          ),
      )
      .reduce((sum, row) => sum + row.value, 0);
    return `This week, the Talent Pool availability distribution remains stable. ${top.label} is the largest group, accounting for ${top.value.toLocaleString()} people (${pct(top.value, total)}). The leading availability bands are ${topItems}. Overall, approximately ${fourPlus.toLocaleString()} resources (${pct(fourPlus, total)}) have at least 4 hours of daily availability, indicating strong capacity for project allocation and scheduling.`;
  }
  if (dimension.key === "english") {
    const b2Plus = countMatching(rows, /native|mother tongue|母语|c2|c1|b2/i);
    const c1Plus = countMatching(rows, /native|mother tongue|母语|c2|c1/i);
    return `Resources with ${top.label} represent the largest English-level group, totaling ${top.value.toLocaleString()} people (${pct(top.value, total)}). Overall, approximately ${b2Plus.toLocaleString()} resources (${pct(b2Plus, total)}) have B2 or above English proficiency, including about ${c1Plus.toLocaleString()} C1, C2 or native-level resources (${pct(c1Plus, total)}). This provides broad coverage for projects requiring strong English communication and content-understanding skills.`;
  }
  if (dimension.key === "education") {
    const bachelorPlus = countMatching(rows, /bachelor|master|doctor|phd|本科|硕士|博士/i);
    return `${label} is led by ${top.label}, with ${top.value.toLocaleString()} people (${pct(top.value, total)}). The leading education levels are ${topItems}. Approximately ${bachelorPlus.toLocaleString()} resources (${pct(bachelorPlus, total)}) hold a bachelor's degree or above, providing talent coverage for both general operations and complex professional projects.`;
  }
  if (dimension.key === "experience") {
    const experienced = countMatching(rows, /3\s*[-–]\s*5|5\s*[-–]\s*10|>\s*5|more than 5|5\+|10\+|3 years or more|3年以上/i);
    return `${label} is led by ${top.label}, with ${top.value.toLocaleString()} people (${pct(top.value, total)}). The main experience bands are ${topItems}. Approximately ${experienced.toLocaleString()} resources (${pct(experienced, total)}) are explicitly marked with at least three years of experience, forming a strong candidate base for senior delivery, quality assurance and training roles.`;
  }
  const coverage =
    dimension.key === "country"
      ? `The pool currently covers ${rows.length.toLocaleString()} reported countries or regions.`
      : `The analysis identified ${rows.length.toLocaleString()} reported categories in this dimension.`;
  return `${label} is led by ${top.label}, with ${top.value.toLocaleString()} people (${pct(top.value, total)}). The leading categories are ${topItems}. The top three categories represent ${pct(topThree, total)} of the current analysis base. ${coverage} This distribution can be combined with language, location and project-experience filters when selecting candidates for project staffing.`;
}

function buildBilingualClipboardReport({
  sections,
  chartImages,
}: {
  sections: BilingualReportSectionData[];
  chartImages: EmailChartImage[];
}) {
  const chartByKey = new Map(chartImages.map((chart) => [chart.key, chart]));
  const html = sections
    .map((section) => {
      const chart = chartByKey.get(section.dimension.key);
      return `<section style="margin:0 0 20px;color:#000;background:#fff;font-family:Arial,'Microsoft YaHei',sans-serif">
        <h2 style="margin:0 0 8px;color:#000;background:none;font-size:18px;line-height:1.35;font-weight:700">${escapeHtml(section.englishLabel)}</h2>
        ${chart ? `<img src="data:image/png;base64,${chart.base64}" alt="${escapeHtml(section.englishLabel)}" style="display:block;width:100%;max-width:760px;height:auto;margin:0 0 9px">` : ""}
        <p style="margin:0 0 7px;color:#000;background:none;font-size:14px;line-height:1.65">${escapeHtml(section.narrative)}</p>
        <p lang="en" style="margin:0;color:#000;background:none;font-size:14px;line-height:1.65">${escapeHtml(section.englishNarrative)}</p>
      </section>`;
    })
    .join("");
  const plainText = sections
    .map(
      (section) =>
        `${section.englishLabel}\n[图片]\n\n${section.narrative}\n\n${section.englishNarrative}`,
    )
    .join("\n\n");
  return { html, plainText };
}

function buildEnglishTalentProfileHtml({
  total,
  projectExperience,
  countryCoverage,
  strongEnglish,
  sections,
  chartImages,
}: {
  total: number;
  projectExperience: number;
  countryCoverage: number;
  strongEnglish: number;
  sections: ReportSectionData[];
  chartImages: EmailChartImage[];
}) {
  const chartByKey = new Map(chartImages.map((chart) => [chart.key, chart]));
  const sectionHtml = sections
    .map((section, index) => {
      const chart = chartByKey.get(section.dimension.key);
      return `
        <section class="finding">
          <h2><span>${index + 1}.</span> ${escapeHtml(section.dimension.label)}</h2>
          <figure>
            ${
              chart
                ? `<img src="cid:${chart.cid}" alt="${escapeHtml(section.dimension.label)} chart">`
                : '<p class="empty">No usable data was identified for this dimension.</p>'
            }
          </figure>
          <div class="analysis">
            <p>${escapeHtml(section.narrative)}</p>
          </div>
        </section>`;
    })
    .join("");

  return `<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width,initial-scale=1">
  <title>Survey Pool Talent Profile Analysis Report</title>
  <style>
    *{box-sizing:border-box}
    body{margin:0;background:#fff;color:#111;font-family:Arial,"Segoe UI",sans-serif}
    main{width:min(900px,calc(100% - 32px));margin:24px auto 56px}
    .email-intro{margin:0 0 24px;font-size:14px;line-height:1.65}
    .email-intro p{margin:0 0 12px}
    .metrics{display:flex;flex-wrap:wrap;gap:8px 24px;margin-top:18px!important;padding:12px 0;border-top:1px solid #ccc;border-bottom:1px solid #ccc}
    .metrics strong{white-space:nowrap}
    .finding{margin:0 0 24px;break-inside:avoid}
    .finding h2{margin:0 0 9px;font-size:19px;line-height:1.35}
    .finding h2 span{font-variant-numeric:tabular-nums}
    figure{margin:0 0 9px;padding:0;background:#fff}
    figure img{display:block;width:100%;height:auto;max-width:860px}
    .analysis{margin:0;padding:0;background:none}
    .analysis p{margin:0;font-size:14px;line-height:1.7}
    .empty{color:#555}
    @media(max-width:720px){main{width:min(100% - 16px,900px);margin-top:12px}.metrics{display:block}.metrics strong{display:block;margin:4px 0}}
    @media print{@page{size:A4 portrait;margin:11mm}main{width:100%;margin:0}.finding{break-inside:avoid;page-break-inside:avoid}}
  </style>
</head>
<body>
  <main>
    <section class="email-intro">
      <p>Hi all,</p>
      <p>To provide better visibility into the current status and development of our talent pool, I will share a weekly update summarizing the latest resource pool situation. This report includes key information such as headcount, language coverage, experience distribution, and other important trends, aiming to support resource planning and project staffing decisions.</p>
      <p>Please find below the latest talent pool update for this week.</p>
      <p class="metrics">
        <strong>Current Selection ${total.toLocaleString()}</strong>
        <strong>With Project Experience ${projectExperience.toLocaleString()}</strong>
        <strong>Country Coverage ${countryCoverage.toLocaleString()}</strong>
        <strong>Strong English (Above B2 Level) ${strongEnglish.toLocaleString()}</strong>
      </p>
    </section>
    ${sectionHtml}
  </main>
</body>
</html>`;
}

function buildBilingualTalentProfileHtml({
  fileName,
  sheetName,
  total,
  sections,
  chartImages,
}: {
  fileName: string;
  sheetName: string;
  total: number;
  sections: BilingualReportSectionData[];
  chartImages: EmailChartImage[];
}) {
  const chartByKey = new Map(chartImages.map((chart) => [chart.key, chart]));
  const sectionHtml = sections
    .map((section) => {
      const chart = chartByKey.get(section.dimension.key);
      return `
        <section class="finding">
          <h2>${escapeHtml(section.englishLabel)}</h2>
          <figure>
            ${
              chart
                ? `<img src="data:image/png;base64,${chart.base64}" alt="${escapeHtml(section.dimension.label)} / ${escapeHtml(section.englishLabel)}">`
                : '<p class="empty">当前维度暂无可用数据。 / No usable data was identified for this dimension.</p>'
            }
          </figure>
          <div class="analysis">
            <p>${escapeHtml(section.narrative)}</p>
            <p lang="en">${escapeHtml(section.englishNarrative)}</p>
          </div>
        </section>`;
    })
    .join("");

  return `<!doctype html>
<html lang="zh-CN">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width,initial-scale=1">
  <title>Survey Pool 人力画像中英文分析报告</title>
  <style>
    *{box-sizing:border-box}
    body{margin:0;background:#fff;color:#000;font-family:Arial,"Microsoft YaHei",sans-serif}
    main{width:min(820px,calc(100% - 28px));margin:24px auto 48px}
    header{margin:0 0 20px}
    h1{margin:0 0 5px;font-size:24px;line-height:1.35}
    header p,.meta{margin:3px 0;color:#000;font-size:12px;line-height:1.5}
    .meta{display:flex;flex-wrap:wrap;gap:3px 16px}
    .finding{margin:0 0 22px;break-inside:avoid}
    .finding h2{margin:0 0 8px;color:#000;background:none;font-size:18px;line-height:1.35}
    figure{margin:0 0 9px;padding:0;background:#fff}
    figure img{display:block;width:100%;height:auto;max-width:760px}
    .analysis{margin:0;padding:0;background:none}
    .analysis p{margin:0 0 7px;color:#000;background:none;font-size:14px;line-height:1.65}
    .empty{color:#000}
    @media(max-width:720px){main{width:min(100% - 16px,820px);margin-top:12px}h1{font-size:21px}}
    @media print{@page{size:A4 portrait;margin:11mm}main{width:100%;margin:0}.finding{break-inside:avoid;page-break-inside:avoid}}
  </style>
</head>
<body>
  <main>
    <header>
      <h1>03 人力画像（Survey Pool）中英文分析报告</h1>
      <p>Talent Profile Bilingual Analysis Report</p>
      <div class="meta">
        <span>数据文件 / Data file: ${escapeHtml(fileName)}</span>
        <span>工作表 / Worksheet: ${escapeHtml(sheetName)}</span>
        <span>分析人数 / Analysis base: ${total.toLocaleString()}</span>
      </div>
    </header>
    ${sectionHtml}
  </main>
</body>
</html>`;
}

export default function Home() {
  const [rows, setRows] = useState<DataRow[]>([]);
  const [headers, setHeaders] = useState<string[]>([]);
  const [fileName, setFileName] = useState("");
  const [sheetName, setSheetName] = useState("");
  const [uploadedAt, setUploadedAt] = useState<Date | null>(null);
  const [error, setError] = useState("");
  const [dragging, setDragging] = useState(false);
  const [tab, setTab] = useState<"overview" | "talent" | "report" | "bilingual" | "details">("overview");
  const [search, setSearch] = useState("");
  const [country, setCountry] = useState("");
  const [language, setLanguage] = useState("");
  const [projectType, setProjectType] = useState("");
  const [focusDimension, setFocusDimension] = useState<DimensionKey>("country");
  const [reportPeriod, setReportPeriod] = useState(currentWorkWeek);
  const [occupiedHeadcount, setOccupiedHeadcount] = useState("");
  const [weeklyNewTalent, setWeeklyNewTalent] = useState("");
  const [copyStatus, setCopyStatus] = useState("");
  const [copiedChartKey, setCopiedChartKey] = useState<DimensionKey | null>(null);
  const fileInput = useRef<HTMLInputElement>(null);

  const loadRows = (nextRows: DataRow[], nextHeaders: string[], name: string, sheet: string) => {
    setRows(nextRows);
    setHeaders(nextHeaders);
    setFileName(name);
    setSheetName(sheet);
    setUploadedAt(new Date());
    setError("");
    setSearch("");
    setCountry("");
    setLanguage("");
    setProjectType("");
  };

  const parseFile = async (file?: File) => {
    if (!file) return;
    if (!/\.(xlsx|xls|xlsm|csv)$/i.test(file.name)) {
      setError("请上传 .xlsx、.xls、.xlsm 或 .csv 格式的 Survey Pool。");
      return;
    }
    try {
      const workbook = XLSX.read(await file.arrayBuffer(), {
        type: "array",
        cellDates: true,
      });
      const best = findBestSheet(workbook);
      if (!best || !best.rows.length || best.recognized < 2) {
        throw new Error("未找到包含 Survey Pool 固定字段的数据表。");
      }
      loadRows(best.rows, best.headers, file.name, best.name);
    } catch (reason) {
      setError(reason instanceof Error ? reason.message : "文件解析失败，请检查表头与文件格式。");
    }
  };

  const loadDemo = () => {
    const demoRows = DEMO_ROWS.map((row, index) => ({ ...row, ...DEMO_EXTRAS[index] }));
    const demoHeaders = [...new Set(demoRows.flatMap((row) => Object.keys(row)))];
    loadRows(demoRows, demoHeaders, "Survey Pool 示例数据.xlsx", "Survey Pool");
  };

  const dimensionMap = useMemo(
    () =>
      Object.fromEntries(
        DIMENSIONS.map((dimension) => [
          dimension.key,
          aggregate(rows, headers, dimension),
        ]),
      ) as Record<DimensionKey, { label: string; value: number }[]>,
    [rows, headers],
  );

  const filteredRows = useMemo(() => {
    const query = search.trim().toLowerCase();
    return rows.filter((row) => {
      if (query && !Object.values(row).some((value) => String(value).toLowerCase().includes(query))) {
        return false;
      }
      const rules: Array<[DimensionKey, string]> = [
        ["country", country],
        ["language", language],
        ["projectType", projectType],
      ];
      return rules.every(([key, selected]) => {
        if (!selected) return true;
        const dimension = DIMENSIONS.find((item) => item.key === key)!;
        const selectedKey = categoryKey(selected, key);
        return valuesFor(row, headers, dimension).some(
          (value) => categoryKey(value, key) === selectedKey,
        );
      });
    });
  }, [rows, headers, search, country, language, projectType]);

  const filteredDimensionMap = useMemo(
    () =>
      Object.fromEntries(
        DIMENSIONS.map((dimension) => [
          dimension.key,
          aggregate(filteredRows, headers, dimension),
        ]),
      ) as Record<DimensionKey, { label: string; value: number }[]>,
    [filteredRows, headers],
  );

  const analysisSections = useMemo(
    () =>
      REPORT_DIMENSION_KEYS.map((key) => DIMENSIONS.find((dimension) => dimension.key === key)!)
        .filter((dimension) => filteredDimensionMap[dimension.key].length > 0)
        .map((dimension) => ({
          dimension,
          rows: filteredDimensionMap[dimension.key],
          narrative: buildNarrative(
            dimension,
            filteredDimensionMap[dimension.key],
            filteredRows.length,
          ),
        })),
    [filteredDimensionMap, filteredRows.length],
  );

  const bilingualSections = useMemo<BilingualReportSectionData[]>(
    () =>
      analysisSections.map((section) => {
        const englishLabel =
          ENGLISH_REPORT_LABELS[section.dimension.key] ?? section.dimension.label;
        const englishEyebrow =
          ENGLISH_REPORT_EYEBROWS[section.dimension.key] ?? section.dimension.eyebrow;
        const englishDimension = {
          ...section.dimension,
          label: englishLabel,
          eyebrow: englishEyebrow,
        };
        return {
          ...section,
          englishLabel,
          englishEyebrow,
          englishNarrative: buildEnglishNarrative(
            englishDimension,
            section.rows,
            filteredRows.length,
          ),
        };
      }),
    [analysisSections, filteredRows.length],
  );

  const coreKeys: DimensionKey[] = ["country", "language", "hours", "education", "experience"];
  const completeness = rows.length
    ? Math.round(
        (rows.reduce(
          (sum, row) =>
            sum +
            coreKeys.filter((key) => {
              const dimension = DIMENSIONS.find((item) => item.key === key)!;
              return valuesFor(row, headers, dimension).length > 0;
            }).length,
          0,
        ) /
          (rows.length * coreKeys.length)) *
          100,
      )
    : 0;
  const projectPeople = filteredRows.filter((row) => {
    const dimension = DIMENSIONS.find((item) => item.key === "projectType")!;
    return valuesFor(row, headers, dimension).length > 0;
  }).length;

  const detailColumns = useMemo(() => {
    const aliases = [
      ...META_ALIASES.name,
      ...DIMENSIONS.flatMap((dimension) => dimension.aliases),
      ...META_ALIASES.account,
    ];
    const preferred = headers.filter((header) =>
      aliases.some((alias) => headerMatches(header, alias)),
    );
    return (preferred.length ? preferred : headers).slice(0, 12);
  }, [headers]);

  const downloadReport = () => {
    const now = new Date();
    const summary = [
      { 指标: "数据文件", 数值: fileName },
      { 指标: "工作表", 数值: sheetName },
      { 指标: "原始人数", 数值: rows.length },
      { 指标: "筛选后人数", 数值: filteredRows.length },
      { 指标: "覆盖国家/地区", 数值: filteredDimensionMap.country.length },
      { 指标: "识别语言", 数值: filteredDimensionMap.language.length },
      { 指标: "核心字段完整度", 数值: `${completeness}%` },
      { 指标: "生成时间", 数值: now.toLocaleString("zh-CN") },
    ];
    const distribution = DIMENSIONS.flatMap((dimension) =>
      filteredDimensionMap[dimension.key].map((item, index) => ({
        维度: dimension.label,
        排名: index + 1,
        项目: item.label,
        人数: item.value,
        占比: filteredRows.length ? item.value / filteredRows.length : 0,
      })),
    );
    const workbook = XLSX.utils.book_new();
    const summarySheet = XLSX.utils.json_to_sheet(summary);
    const distributionSheet = XLSX.utils.json_to_sheet(distribution);
    const detailSheet = XLSX.utils.json_to_sheet(filteredRows);
    distributionSheet["!cols"] = [
      { wch: 16 },
      { wch: 8 },
      { wch: 28 },
      { wch: 10 },
      { wch: 12 },
    ];
    detailSheet["!cols"] = headers.map((header) => ({
      wch: Math.min(Math.max(header.length + 3, 14), 36),
    }));
    XLSX.utils.book_append_sheet(workbook, summarySheet, "周报摘要");
    XLSX.utils.book_append_sheet(workbook, distributionSheet, "维度分布");
    XLSX.utils.book_append_sheet(workbook, detailSheet, "筛选明细");
    XLSX.writeFile(workbook, `Survey-Pool-看板-${now.toISOString().slice(0, 10)}.xlsx`);
  };

  const downloadCsv = () => {
    const worksheet = XLSX.utils.json_to_sheet(filteredRows);
    const csv = XLSX.utils.sheet_to_csv(worksheet);
    downloadBlob(new Blob(["\uFEFF", csv], { type: "text/csv;charset=utf-8" }), "Survey-Pool-筛选明细.csv");
  };

  const exportOccupancy = occupiedHeadcount.trim()
    ? Math.min(Math.max(Number.parseInt(occupiedHeadcount, 10) || 0, 0), filteredRows.length)
    : null;
  const exportNewTalent = weeklyNewTalent.trim()
    ? Math.max(Number.parseInt(weeklyNewTalent, 10) || 0, 0)
    : null;
  const exportAvailable =
    exportOccupancy === null ? null : Math.max(filteredRows.length - exportOccupancy, 0);
  const exportOccupiedRate =
    exportOccupancy === null || !filteredRows.length
      ? "待填写"
      : pct(exportOccupancy, filteredRows.length);

  const createCurrentOverviewImage = () =>
    createEmailOverviewImage({
      fileName,
      sheetName,
      rowCount: rows.length,
      filteredCount: filteredRows.length,
      headerCount: headers.length,
      updatedAt: uploadedAt,
      countryCount: filteredDimensionMap.country.length,
      languageCount: filteredDimensionMap.language.length,
      projectPeople,
      completeness,
      countryRows: filteredDimensionMap.country,
      englishRows: filteredDimensionMap.english,
      experienceRows: filteredDimensionMap.experience,
    });

  const currentAnalysisHtml = (
    chartImages = analysisSections.map((section) =>
      createEmailChartImage(section, filteredRows.length),
    ),
    overviewImage = createCurrentOverviewImage(),
  ) =>
    buildAnalysisHtml({
      fileName,
      sheetName,
      total: filteredRows.length,
      period: reportPeriod,
      occupied: exportOccupancy,
      newTalent: exportNewTalent,
      sections: analysisSections,
      chartImages,
      overviewImage,
    });

  const downloadAnalysis = () => {
    const content = currentAnalysisHtml();
    downloadBlob(
      new Blob(["\uFEFF", content], { type: "text/html;charset=utf-8" }),
      `Survey-Pool-图文分析报告-${new Date().toISOString().slice(0, 10)}.html`,
    );
  };

  const downloadEnglishTalentProfile = () => {
    const now = new Date();
    const englishSections = analysisSections.map((section) => {
      const dimension = {
        ...section.dimension,
        label:
          ENGLISH_REPORT_LABELS[section.dimension.key] ??
          section.dimension.label,
        eyebrow:
          ENGLISH_REPORT_EYEBROWS[section.dimension.key] ??
          section.dimension.eyebrow,
      };
      return {
        dimension,
        rows: section.rows,
        narrative: buildEnglishNarrative(
          dimension,
          section.rows,
          filteredRows.length,
        ),
      };
    });
    const englishCharts = englishSections.map((section) =>
      createEmailChartImage(section, filteredRows.length),
    );
    const strongEnglish = countMatching(
      filteredDimensionMap.english,
      /native|mother tongue|母语|c2|c1/i,
    );
    const content = buildEnglishTalentProfileHtml({
      total: filteredRows.length,
      projectExperience: projectPeople,
      countryCoverage: filteredDimensionMap.country.length,
      strongEnglish,
      sections: englishSections,
      chartImages: englishCharts,
    });
    const subject = `Talent Pool Weekly Update (${reportPeriod})`;
    const textSections = englishSections
      .map(
        (section, index) =>
          `${index + 1}. ${section.dimension.label}\r\n\r\n${section.narrative}`,
      )
      .join("\r\n\r\n");
    const textBody = [
      "Hi all,",
      "",
      "To provide better visibility into the current status and development of our talent pool, I will share a weekly update summarizing the latest resource pool situation. This report includes key information such as headcount, language coverage, experience distribution, and other important trends, aiming to support resource planning and project staffing decisions.",
      "",
      "Please find below the latest talent pool update for this week.",
      "",
      `Current Selection ${filteredRows.length.toLocaleString()}    With Project Experience ${projectPeople.toLocaleString()}    Country Coverage ${filteredDimensionMap.country.length.toLocaleString()}    Strong English (Above B2 Level) ${strongEnglish.toLocaleString()}`,
      "",
      textSections,
    ].join("\r\n");
    const alternativeBoundary = `survey-pool-en-alt-${now.getTime()}`;
    const relatedBoundary = `survey-pool-en-related-${now.getTime()}`;
    const inlineChartParts = englishCharts.flatMap((chart) => [
      `--${relatedBoundary}`,
      `Content-Type: image/png; name="${chart.filename}"`,
      "Content-Transfer-Encoding: base64",
      `Content-ID: <${chart.cid}>`,
      `Content-Disposition: inline; filename="${chart.filename}"`,
      "",
      wrapBase64(chart.base64),
    ]);
    const message = [
      `Date: ${now.toUTCString()}`,
      `Subject: =?UTF-8?B?${encodeBase64Utf8(subject)}?=`,
      "X-Unsent: 1",
      "MIME-Version: 1.0",
      `Content-Type: multipart/alternative; boundary="${alternativeBoundary}"`,
      "",
      `--${alternativeBoundary}`,
      'Content-Type: text/plain; charset="UTF-8"',
      "Content-Transfer-Encoding: base64",
      "",
      wrapMimeBase64(textBody),
      `--${alternativeBoundary}`,
      `Content-Type: multipart/related; boundary="${relatedBoundary}"`,
      "",
      `--${relatedBoundary}`,
      'Content-Type: text/html; charset="UTF-8"',
      "Content-Transfer-Encoding: base64",
      "",
      wrapMimeBase64(content),
      ...inlineChartParts,
      `--${relatedBoundary}--`,
      `--${alternativeBoundary}--`,
      "",
    ].join("\r\n");
    downloadBlob(
      new Blob([message], { type: "message/rfc822;charset=utf-8" }),
      `Talent-Pool-Weekly-Update-EN-${now.toISOString().slice(0, 10)}.eml`,
    );
  };

  const createBilingualChartImages = async () =>
    Promise.all(
      bilingualSections.map((section) =>
        createEmailChartImage(
          {
            dimension: {
              ...section.dimension,
              label: section.englishLabel,
              eyebrow: section.englishEyebrow,
            },
            rows: section.rows,
            narrative: section.narrative,
          },
          filteredRows.length,
        ),
      ),
    );

  const downloadBilingualTalentProfile = async () => {
    const bilingualCharts = await createBilingualChartImages();
    const content = buildBilingualTalentProfileHtml({
      fileName,
      sheetName,
      total: filteredRows.length,
      sections: bilingualSections,
      chartImages: bilingualCharts,
    });
    downloadBlob(
      new Blob(["\uFEFF", content], { type: "text/html;charset=utf-8" }),
      `Survey-Pool-Talent-Profile-Bilingual-${new Date().toISOString().slice(0, 10)}.html`,
    );
  };

  const copyBilingualTalentProfile = async () => {
    const bilingualCharts = await createBilingualChartImages();
    const content = buildBilingualClipboardReport({
      sections: bilingualSections,
      chartImages: bilingualCharts,
    });
    try {
      if (typeof ClipboardItem !== "undefined" && navigator.clipboard?.write) {
        await navigator.clipboard.write([
          new ClipboardItem({
            "text/html": new Blob([content.html], { type: "text/html" }),
            "text/plain": new Blob([content.plainText], { type: "text/plain" }),
          }),
        ]);
        setCopyStatus("已复制图表与中英文内容，可直接粘贴到邮件");
      } else {
        await navigator.clipboard.writeText(content.plainText);
        setCopyStatus("已复制中英文文字");
      }
    } catch {
      try {
        await navigator.clipboard.writeText(content.plainText);
        setCopyStatus("浏览器未允许复制图片，已复制全部文字");
      } catch {
        setCopyStatus("复制失败，请使用下载报告后复制");
      }
    }
    window.setTimeout(() => setCopyStatus(""), 3200);
  };

  const copyBilingualChartImage = async (
    section: BilingualReportSectionData,
  ) => {
    const chart = createEmailChartImage(
      {
        dimension: {
          ...section.dimension,
          label: section.englishLabel,
          eyebrow: section.englishEyebrow,
        },
        rows: section.rows,
        narrative: section.narrative,
      },
      filteredRows.length,
    );
    try {
      const response = await fetch(`data:image/png;base64,${chart.base64}`);
      const imageBlob = await response.blob();
      await navigator.clipboard.write([
        new ClipboardItem({ "image/png": imageBlob }),
      ]);
      setCopiedChartKey(section.dimension.key);
      window.setTimeout(() => setCopiedChartKey(null), 2200);
    } catch {
      setCopyStatus("图片复制失败，请使用“复制全部内容”");
      window.setTimeout(() => setCopyStatus(""), 3200);
    }
  };

  const downloadWeeklyEmail = () => {
    const now = new Date();
    const newTalentComment =
      exportNewTalent === null
        ? "本周新增人数待填写"
        : `本周 Survey Pool 新增 ${exportNewTalent.toLocaleString()} 人`;
    const subject = `Survey Pool Weekly Report (${reportPeriod})`;
    const inlineCharts = analysisSections.map((section) =>
      createEmailChartImage(section, filteredRows.length),
    );
    const chartByKey = new Map(inlineCharts.map((chart) => [chart.key, chart]));
    const sectionText = analysisSections
      .map((section, index) => {
        const limit =
          section.dimension.key === "domain"
            ? 20
            : section.dimension.key === "country"
              ? 15
              : section.rows.length;
        const tableRows = section.rows
          .slice(0, limit)
          .map(
            (row, rowIndex) =>
              `${rowIndex + 1}\t${row.label}\t${row.value.toLocaleString()}\t${pct(row.value, filteredRows.length)}`,
          )
          .join("\r\n");
        return [
          `${index + 1}、${section.dimension.label}`,
          "排名\t分类\t人数\t占比",
          tableRows,
          "",
          `数据解读：${section.narrative}`,
        ].join("\r\n");
      })
      .join("\r\n\r\n");
    const textBody = [
      "Hi all,",
      "",
      "请查看本周 Survey Pool 人才库占用情况与人力画像分析。",
      "",
      "2、人才库占用报告",
      "Week | Total HCs | Occupied | Available | Occupied Rate | Comment",
      `${reportPeriod} | ${filteredRows.length.toLocaleString()} | ${
        exportOccupancy === null ? "待填写" : exportOccupancy.toLocaleString()
      } | ${exportAvailable === null ? "待填写" : exportAvailable.toLocaleString()} | ${exportOccupiedRate} | ${newTalentComment}`,
      "",
      "3、人力画像（Survey Pool）分析报告",
      sectionText,
      "",
      "Best Regards,",
    ].join("\r\n");
    const sectionHtml = analysisSections
      .map((section, index) => {
        const chart = chartByKey.get(section.dimension.key)!;
        const chartType = ["hours", "english", "education"].includes(
          section.dimension.key,
        )
          ? "环形图"
          : section.dimension.key === "experience"
            ? "柱状图"
            : "横向条形图";
        return `
          <div style="margin:18px 0 0">
            <h3 style="margin:0 0 7px;color:#172a32;font-size:16px">${index + 1}、${escapeHtml(section.dimension.label)}</h3>
            <p style="margin:0 0 8px;color:#66777c;font-size:11px">${chartType} · 图中直接标注人数与占比</p>
            <img src="cid:${chart.cid}" alt="${escapeHtml(section.dimension.label)}${chartType}" width="760" style="display:block;width:100%;max-width:760px;height:auto;margin:0 0 10px;border:1px solid #e4dfd5;background:#fffdf9">
            <div style="margin:10px 0 0;padding:0;background:transparent">
              <strong style="display:block;margin-bottom:6px;color:#b74f38;font-size:11px">数据解读</strong>
              <p style="margin:0;color:#33474f;font-size:13px;line-height:1.75">${escapeHtml(section.narrative)}</p>
            </div>
          </div>`;
      })
      .join("");
    const htmlBody = `<!doctype html><html lang="zh-CN"><body style="margin:0;background:#ffffff;font-family:Arial,'Microsoft YaHei',sans-serif;color:#172a32">
      <div style="max-width:820px;margin:0 auto;padding:28px">
        <div style="padding:28px;background:#ffffff;border-top:5px solid #172a32">
          <p style="margin:0 0 16px">Hi all,</p>
          <p style="margin:0 0 22px;line-height:1.7">请查看本周 Survey Pool 人才库占用情况与人力画像分析。</p>
          <h2 style="margin:0 0 12px;font-size:20px">2、人才库占用报告</h2>
          <table style="width:100%;border-collapse:collapse;font-size:12px">
            <tr style="background:#172a32;color:#fff">
              ${["Week", "Total HCs", "Occupied", "Available", "Occupied Rate", "Comment"]
                .map((label) => `<th style="padding:9px;border:1px solid #d9d4ca;text-align:left">${label}</th>`)
                .join("")}
            </tr>
            <tr>
              <td style="padding:9px;border:1px solid #d9d4ca">${escapeHtml(reportPeriod)}</td>
              <td style="padding:9px;border:1px solid #d9d4ca">${filteredRows.length.toLocaleString()}</td>
              <td style="padding:9px;border:1px solid #d9d4ca">${exportOccupancy === null ? "待填写" : exportOccupancy.toLocaleString()}</td>
              <td style="padding:9px;border:1px solid #d9d4ca">${exportAvailable === null ? "待填写" : exportAvailable.toLocaleString()}</td>
              <td style="padding:9px;border:1px solid #d9d4ca">${escapeHtml(exportOccupiedRate)}</td>
              <td style="padding:9px;border:1px solid #d9d4ca">${escapeHtml(newTalentComment)}</td>
            </tr>
          </table>
          <h2 style="margin:28px 0 8px;font-size:20px">3、人力画像（Survey Pool）分析报告</h2>
          <p style="margin:0;color:#66777c;font-size:12px">基于当前 Survey Pool 共 ${filteredRows.length.toLocaleString()} 条记录自动生成。</p>
          ${sectionHtml}
          <p style="margin:24px 0 0">Best Regards,</p>
        </div>
      </div>
    </body></html>`;
    const alternativeBoundary = `survey-pool-alt-${now.getTime()}`;
    const relatedBoundary = `survey-pool-related-${now.getTime()}`;
    const inlineChartParts = inlineCharts.flatMap((chart) => [
      `--${relatedBoundary}`,
      `Content-Type: image/png; name="${chart.filename}"`,
      "Content-Transfer-Encoding: base64",
      `Content-ID: <${chart.cid}>`,
      `Content-Disposition: inline; filename="${chart.filename}"`,
      "",
      wrapBase64(chart.base64),
    ]);
    const message = [
      `Date: ${now.toUTCString()}`,
      `Subject: =?UTF-8?B?${encodeBase64Utf8(subject)}?=`,
      "X-Unsent: 1",
      "MIME-Version: 1.0",
      `Content-Type: multipart/alternative; boundary="${alternativeBoundary}"`,
      "",
      `--${alternativeBoundary}`,
      'Content-Type: text/plain; charset="UTF-8"',
      "Content-Transfer-Encoding: base64",
      "",
      wrapMimeBase64(textBody),
      `--${alternativeBoundary}`,
      `Content-Type: multipart/related; boundary="${relatedBoundary}"`,
      "",
      `--${relatedBoundary}`,
      'Content-Type: text/html; charset="UTF-8"',
      "Content-Transfer-Encoding: base64",
      "",
      wrapMimeBase64(htmlBody),
      ...inlineChartParts,
      `--${relatedBoundary}--`,
      `--${alternativeBoundary}--`,
      "",
    ].join("\r\n");
    downloadBlob(
      new Blob([message], { type: "message/rfc822;charset=utf-8" }),
      `Survey-Pool-Weekly-Report-${now.toISOString().slice(0, 10)}.eml`,
    );
  };

  const dropFile = (event: DragEvent<HTMLDivElement>) => {
    event.preventDefault();
    setDragging(false);
    void parseFile(event.dataTransfer.files?.[0]);
  };

  const changeFile = (event: ChangeEvent<HTMLInputElement>) => {
    void parseFile(event.target.files?.[0]);
    event.target.value = "";
  };

  const activeFocus = DIMENSIONS.find((item) => item.key === focusDimension)!;
  const hasData = rows.length > 0;

  return (
    <main className="app-shell">
      <header className="topbar">
        <a className="brand" href="#top" aria-label="Survey Pool 数据看板">
          <span className="brand-mark">S</span>
          <span>
            Survey Pool
            <small>Talent Intelligence</small>
          </span>
        </a>
        <nav aria-label="主导航">
          <button className={tab === "overview" ? "active" : ""} onClick={() => setTab("overview")}>
            总览
          </button>
          <button className={tab === "talent" ? "active" : ""} onClick={() => setTab("talent")}>
            人才画像
          </button>
          <button className={tab === "report" ? "active" : ""} onClick={() => setTab("report")}>
            分析报告
          </button>
          <button className={tab === "bilingual" ? "active" : ""} onClick={() => setTab("bilingual")}>
            中英文 Report
          </button>
          <button className={tab === "details" ? "active" : ""} onClick={() => setTab("details")}>
            明细数据
          </button>
        </nav>
        <div className="privacy-pill">
          <i />
          本地解析，不上传数据
        </div>
      </header>

      <section className="hero" id="top">
        <div className="hero-copy">
          <span className="kicker">TALENT DATA VIEW</span>
          <h1>Survey Pool</h1>
          <p>
            上传 Survey Pool，自动生成数据看板、图文分析报告与周报邮件。
          </p>
        </div>
        <div
          className={`upload-card ${dragging ? "dragging" : ""}`}
          onDragOver={(event) => {
            event.preventDefault();
            setDragging(true);
          }}
          onDragLeave={() => setDragging(false)}
          onDrop={dropFile}
        >
          <div className="upload-icon">↥</div>
          <div>
            <strong>{hasData ? "替换 Survey Pool" : "上传 Survey Pool"}</strong>
            <span>支持 XLSX / XLS / XLSM / CSV，自动识别表头行</span>
          </div>
          <button onClick={() => fileInput.current?.click()}>选择文件</button>
          <input
            ref={fileInput}
            type="file"
            accept=".xlsx,.xls,.xlsm,.csv"
            onChange={changeFile}
            hidden
          />
          {!hasData && (
            <button className="demo-link" onClick={loadDemo}>
              先看示例看板 →
            </button>
          )}
          {error && <p className="upload-error">{error}</p>}
        </div>
      </section>

      {hasData ? (
        <>
          <section className="data-status">
            <div>
              <span className="status-dot" />
              <strong>{fileName}</strong>
              <small>
                {sheetName} · {rows.length.toLocaleString()} 行 · {headers.length} 个字段
              </small>
            </div>
            <span>
              更新于 {uploadedAt?.toLocaleTimeString("zh-CN", { hour: "2-digit", minute: "2-digit" })}
            </span>
          </section>

          <section className="filter-bar" aria-label="看板筛选">
            <label className="search-box">
              <span>⌕</span>
              <input
                value={search}
                onChange={(event) => setSearch(event.target.value)}
                placeholder="搜索姓名、邮箱或任意字段"
              />
            </label>
            <label>
              <span>国家 / 地区</span>
              <select value={country} onChange={(event) => setCountry(event.target.value)}>
                <option value="">全部地域</option>
                {dimensionMap.country.map((item) => (
                  <option key={item.label}>{item.label}</option>
                ))}
              </select>
            </label>
            <label>
              <span>语言</span>
              <select value={language} onChange={(event) => setLanguage(event.target.value)}>
                <option value="">全部语言</option>
                {dimensionMap.language.map((item) => (
                  <option key={item.label}>{item.label}</option>
                ))}
              </select>
            </label>
            <label>
              <span>项目类型</span>
              <select value={projectType} onChange={(event) => setProjectType(event.target.value)}>
                <option value="">全部类型</option>
                {dimensionMap.projectType.map((item) => (
                  <option key={item.label}>{item.label}</option>
                ))}
              </select>
            </label>
            {(search || country || language || projectType) && (
              <button
                className="reset-button"
                onClick={() => {
                  setSearch("");
                  setCountry("");
                  setLanguage("");
                  setProjectType("");
                }}
              >
                清除筛选
              </button>
            )}
          </section>

          {tab === "overview" && (
            <>
              <section className="section-heading">
                <div>
                  <span>WEEKLY SNAPSHOT</span>
                  <h2>本周人才池概览</h2>
                </div>
                <div className="actions">
                  <button onClick={() => window.print()}>打印 / PDF</button>
                  <button className="primary" onClick={downloadWeeklyEmail}>导出周报邮件</button>
                </div>
              </section>

              <section className="kpi-grid">
                <article className="kpi-card accent">
                  <span>筛选后人才</span>
                  <strong>{filteredRows.length.toLocaleString()}</strong>
                  <small>原始 Survey Pool 共 {rows.length.toLocaleString()} 人</small>
                </article>
                <article className="kpi-card">
                  <span>覆盖国家 / 地区</span>
                  <strong>{filteredDimensionMap.country.length}</strong>
                  <small>地域字段中的唯一值</small>
                </article>
                <article className="kpi-card">
                  <span>可用语言</span>
                  <strong>{filteredDimensionMap.language.length}</strong>
                  <small>合并母语与外语能力</small>
                </article>
                <article className="kpi-card">
                  <span>有项目经验</span>
                  <strong>{pct(projectPeople, filteredRows.length)}</strong>
                  <small>{projectPeople} 人已填写项目类型</small>
                </article>
                <article className="kpi-card">
                  <span>核心字段完整度</span>
                  <strong>{completeness}%</strong>
                  <small>地域、语言、工时、学历、经验</small>
                </article>
              </section>

              <section className="insight-strip">
                <article>
                  <span>地域集中度</span>
                  <strong>{filteredDimensionMap.country[0]?.label || "待识别"}</strong>
                  <p>
                    {filteredDimensionMap.country[0]
                      ? `第一大人才来源地，占当前人才池 ${pct(filteredDimensionMap.country[0].value, filteredRows.length)}`
                      : "上传含国家/地区字段的 Survey Pool 后自动生成"}
                  </p>
                </article>
                <article>
                  <span>核心语言</span>
                  <strong>{filteredDimensionMap.language[0]?.label || "待识别"}</strong>
                  <p>
                    {filteredDimensionMap.language[0]
                      ? `${filteredDimensionMap.language[0].value} 人具备该语言能力，共识别 ${filteredDimensionMap.language.length} 种语言`
                      : "系统会合并母语与外语能力并拆分多选值"}
                  </p>
                </article>
                <article>
                  <span>主流可用工时</span>
                  <strong>{filteredDimensionMap.hours[0]?.label || "待识别"}</strong>
                  <p>
                    {filteredDimensionMap.hours[0]
                      ? `${filteredDimensionMap.hours[0].value} 人选择该工时区间`
                      : "当前 Survey Pool 未包含每日可用工时字段"}
                  </p>
                </article>
                <article>
                  <span>主要项目类型</span>
                  <strong>{filteredDimensionMap.projectType[0]?.label || "待识别"}</strong>
                  <p>
                    {filteredDimensionMap.projectType[0]
                      ? `${filteredDimensionMap.projectType[0].value} 人填写相关项目经验`
                      : "当前 Survey Pool 未包含项目类型字段"}
                  </p>
                </article>
              </section>

              <section className="charts-grid">
                {DIMENSIONS.map((dimension) => (
                  <DimensionChart
                    key={dimension.key}
                    dimension={dimension}
                    rows={filteredDimensionMap[dimension.key]}
                    total={filteredRows.length}
                  />
                ))}
              </section>
            </>
          )}

          {tab === "talent" && (
            <section className="field-explorer">
              <div className="field-sidebar">
                <span>选择分析字段</span>
                {DIMENSIONS.map((dimension) => (
                  <button
                    key={dimension.key}
                    className={focusDimension === dimension.key ? "active" : ""}
                    onClick={() => setFocusDimension(dimension.key)}
                  >
                    <span>{dimension.label}</span>
                    <b>{filteredDimensionMap[dimension.key].length}</b>
                  </button>
                ))}
              </div>
              <div className="field-main">
                <div className="field-hero">
                  <div>
                    <span>{activeFocus.eyebrow}</span>
                    <h2>{activeFocus.label}</h2>
                    <p>显示当前筛选范围内的完整分布；同一人才的多选字段会拆分后分别计数。</p>
                  </div>
                  <strong>{filteredDimensionMap[focusDimension].length} 个唯一值</strong>
                </div>
                <BarChart
                  title={`${activeFocus.label} · 完整排名`}
                  eyebrow="FULL DISTRIBUTION"
                  rows={filteredDimensionMap[focusDimension].slice(0, 20)}
                  total={filteredRows.length}
                />
              </div>
            </section>
          )}

          {tab === "report" && (
            <section className="report-panel">
              <div className="section-heading report-heading">
                <div>
                  <span>EMAIL-READY WEEKLY REPORT</span>
                  <h2>Survey Pool 周报</h2>
                  <p>
                    仅包含人才库占用报告和人力画像分析；人数、占比与当前筛选条件同步变化。
                  </p>
                </div>
                <div className="actions">
                  <button onClick={downloadAnalysis}>下载图文附件</button>
                  <button onClick={downloadWeeklyEmail}>导出周报邮件</button>
                  <button className="primary" onClick={downloadEnglishTalentProfile}>
                    导出英文邮件（EML）
                  </button>
                </div>
              </div>
              <div className="email-settings">
                <div>
                  <span>EMAIL REPORT SETTINGS</span>
                  <strong>周报邮件信息</strong>
                  <p>邮件正文只包含占用信息、多维数据图与纯文本解读，不附带网页或网站链接。</p>
                </div>
                <label>
                  <span>周报周期</span>
                  <input
                    value={reportPeriod}
                    onChange={(event) => setReportPeriod(event.target.value)}
                    placeholder="2026.07.20-2026.07.24"
                  />
                </label>
                <label>
                  <span>已占用人数</span>
                  <input
                    type="number"
                    min="0"
                    max={filteredRows.length}
                    value={occupiedHeadcount}
                    onChange={(event) => setOccupiedHeadcount(event.target.value)}
                    placeholder="例如：201"
                  />
                </label>
                <label>
                  <span>本周新增人才</span>
                  <input
                    type="number"
                    min="0"
                    value={weeklyNewTalent}
                    onChange={(event) => setWeeklyNewTalent(event.target.value)}
                    placeholder="例如：20"
                  />
                </label>
              </div>
              <div className="report-summary">
                <strong>{filteredRows.length.toLocaleString()}</strong>
                <span>Total HCs</span>
                <i />
                <strong>{exportOccupancy === null ? "—" : exportOccupancy.toLocaleString()}</strong>
                <span>Occupied</span>
                <i />
                <strong>{exportAvailable === null ? "—" : exportAvailable.toLocaleString()}</strong>
                <span>Available</span>
                <i />
                <strong>{exportOccupiedRate === "待填写" ? "—" : exportOccupiedRate}</strong>
                <span>Occupied Rate</span>
              </div>
              <article className="occupancy-report">
                <div>
                  <span>02</span>
                  <div>
                    <small>TALENT POOL OCCUPANCY</small>
                    <h3>人才库占用报告</h3>
                  </div>
                </div>
                <div className="occupancy-table-shell">
                  <table>
                    <thead>
                      <tr>
                        <th>Week</th>
                        <th>Total HCs</th>
                        <th>Occupied</th>
                        <th>Available</th>
                        <th>Occupied Rate</th>
                        <th>Comment</th>
                      </tr>
                    </thead>
                    <tbody>
                      <tr>
                        <td>{reportPeriod || "待填写"}</td>
                        <td>{filteredRows.length.toLocaleString()}</td>
                        <td>{exportOccupancy === null ? "待填写" : exportOccupancy.toLocaleString()}</td>
                        <td>{exportAvailable === null ? "待填写" : exportAvailable.toLocaleString()}</td>
                        <td>{exportOccupiedRate}</td>
                        <td>
                          {exportNewTalent === null
                            ? "本周新增人数待填写"
                            : `本周 Survey Pool 新增 ${exportNewTalent.toLocaleString()} 人`}
                        </td>
                      </tr>
                    </tbody>
                  </table>
                </div>
              </article>
              <div className="report-subheading">
                <span>03</span>
                <div>
                  <small>SURVEY POOL TALENT PROFILE</small>
                  <h3>人力画像（Survey Pool）分析报告</h3>
                </div>
              </div>
              <div className="report-sections">
                {analysisSections.map((section, index) => (
                  <article className="report-section" key={section.dimension.key}>
                    <div className="report-section-title">
                      <span>{String(index + 1).padStart(2, "0")}</span>
                      <div>
                        <small>{section.dimension.eyebrow}</small>
                        <h3>{section.dimension.label}</h3>
                      </div>
                    </div>
                    <div className="report-visual">
                      <ReportDimensionChart
                        dimension={section.dimension}
                        rows={section.rows}
                        total={filteredRows.length}
                      />
                    </div>
                    <div className="report-analysis">
                      <span>数据解读</span>
                      <p>{section.narrative}</p>
                    </div>
                  </article>
                ))}
              </div>
            </section>
          )}

          {tab === "bilingual" && (
            <section className="report-panel bilingual-report-panel">
              <div className="section-heading report-heading">
                <div>
                  <span>BILINGUAL TALENT PROFILE REPORT</span>
                  <h2>中英文 Report</h2>
                  <p>
                    从 03 人力画像分析报告开始，每个维度依次呈现图表、中文解读和英文解读。
                  </p>
                </div>
                <div className="actions">
                  <button onClick={copyBilingualTalentProfile}>
                    {copyStatus || "复制全部内容"}
                  </button>
                  <button className="primary" onClick={downloadBilingualTalentProfile}>
                    下载中英文报告
                  </button>
                </div>
              </div>
              <div className="report-subheading bilingual-subheading">
                <span>03</span>
                <div>
                  <small>SURVEY POOL TALENT PROFILE · BILINGUAL</small>
                  <h3>人力画像（Survey Pool）中英文分析报告</h3>
                  <p>Talent Profile Bilingual Analysis Report</p>
                </div>
              </div>
              <div className="report-sections bilingual-report-sections">
                {bilingualSections.map((section) => (
                  <article className="report-section bilingual-report-section" key={section.dimension.key}>
                    <div className="report-section-title">
                      <h3>{section.englishLabel}</h3>
                      <button
                        className="copy-chart-button"
                        onClick={() => copyBilingualChartImage(section)}
                      >
                        {copiedChartKey === section.dimension.key ? "图片已复制" : "复制图片"}
                      </button>
                    </div>
                    <div className="report-visual">
                      <ReportDimensionChart
                        dimension={{
                          ...section.dimension,
                          label: section.englishLabel,
                          eyebrow: section.englishEyebrow,
                        }}
                        rows={section.rows}
                        total={filteredRows.length}
                      />
                    </div>
                    <div className="bilingual-analysis">
                      <div>
                        <p>{section.narrative}</p>
                      </div>
                      <div lang="en">
                        <p>{section.englishNarrative}</p>
                      </div>
                    </div>
                  </article>
                ))}
              </div>
            </section>
          )}

          {tab === "details" && (
            <section className="details-panel">
              <div className="section-heading compact">
                <div>
                  <span>FILTERED RECORDS</span>
                  <h2>筛选明细</h2>
                  <p>当前显示前 100 行；下载文件包含全部 {filteredRows.length.toLocaleString()} 行。</p>
                </div>
                <div className="actions">
                  <button onClick={downloadCsv}>下载 CSV</button>
                  <button className="primary" onClick={downloadReport}>下载 Excel</button>
                </div>
              </div>
              <div className="table-shell">
                <table>
                  <thead>
                    <tr>
                      <th>#</th>
                      {detailColumns.map((header) => (
                        <th key={header}>{header.replace(/__\d+$/, "")}</th>
                      ))}
                    </tr>
                  </thead>
                  <tbody>
                    {filteredRows.slice(0, 100).map((row, rowIndex) => (
                      <tr key={rowIndex}>
                        <td>{rowIndex + 1}</td>
                        {detailColumns.map((header) => (
                          <td key={header} title={String(row[header] ?? "")}>
                            {String(row[header] ?? "") || "—"}
                          </td>
                        ))}
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </section>
          )}
        </>
      ) : (
        <section className="empty-dashboard">
          <div className="empty-grid">
            {["地域分布", "语言能力", "每日可用工时", "教育背景", "工作经验", "项目类型"].map(
              (title) => (
                <article key={title}>
                  <span>{title}</span>
                  <div />
                  <div />
                  <div />
                </article>
              ),
            )}
          </div>
          <div className="empty-copy">
            <strong>上传后自动生成 {DIMENSIONS.length} 个维度</strong>
            <p>无需整理表头或复制粘贴，系统会自动寻找 Survey Pool 的固定字段。</p>
          </div>
        </section>
      )}

      <footer>
        <div>
          <strong>Survey Pool Talent Intelligence</strong>
          <span>浏览器本地解析 · 数据不会上传至服务器</span>
        </div>
        <span>首版支持固定字段自动识别与多维周报下载</span>
      </footer>
    </main>
  );
}
