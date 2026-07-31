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

function splitValue(value: unknown, key: DimensionKey) {
  const text = String(value ?? "")
    .trim()
    .replace(/\s+/g, " ")
    .replace(/(\d)\s*[_~]\s*(\d)/g, "$1–$2");
  if (!text) return [];
  if (key === "country" || key === "hours" || key === "education" || key === "experience") {
    return [text];
  }
  const pieces = text.split(/[\n;；|,，]+/g);
  return pieces
    .map((part) => {
      const trimmed = part.trim();
      if (key === "language") return trimmed.replace(/\s*[:：]\s*.+$/, "").trim();
      if (key === "projectType") {
        const acronyms: Record<string, string> = {
          ai: "AI",
          asr: "ASR",
          bpo: "BPO",
          genai: "GenAI",
          ios: "iOS",
          llm: "LLM",
          nlp: "NLP",
          ocr: "OCR",
          qa: "QA",
          rlhf: "RLHF",
          tts: "TTS",
        };
        return trimmed
          .toLocaleLowerCase("en-US")
          .replace(/\b[a-z][a-z0-9]*\b/g, (word) => {
            if (acronyms[word]) return acronyms[word];
            return word.charAt(0).toUpperCase() + word.slice(1);
          });
      }
      return trimmed;
    })
    .filter(Boolean);
}

function valuesFor(row: DataRow, headers: string[], dimension: Dimension) {
  const matched = headersFor(headers, dimension.aliases);
  const values = matched.flatMap((header) => splitValue(row[header], dimension.key));
  return [...new Set(values)];
}

function aggregate(rows: DataRow[], headers: string[], dimension: Dimension) {
  const counts = new Map<string, number>();
  for (const row of rows) {
    for (const value of valuesFor(row, headers, dimension)) {
      counts.set(value, (counts.get(value) ?? 0) + 1);
    }
  }
  return [...counts.entries()]
    .map(([label, value]) => ({ label, value }))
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

function BarChart({
  title,
  eyebrow,
  rows,
  total,
}: {
  title: string;
  eyebrow: string;
  rows: { label: string; value: number }[];
  total: number;
}) {
  const top = rows.slice(0, 7);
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
}: {
  title: string;
  eyebrow: string;
  rows: { label: string; value: number }[];
  total: number;
}) {
  const top = rows.slice(0, 6);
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
      .filter((row) => !/(^|[^0-9])<\s*4|less than 4|低于4/i.test(row.label))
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

export default function Home() {
  const [rows, setRows] = useState<DataRow[]>([]);
  const [headers, setHeaders] = useState<string[]>([]);
  const [fileName, setFileName] = useState("");
  const [sheetName, setSheetName] = useState("");
  const [uploadedAt, setUploadedAt] = useState<Date | null>(null);
  const [error, setError] = useState("");
  const [dragging, setDragging] = useState(false);
  const [tab, setTab] = useState<"overview" | "talent" | "report" | "details">("overview");
  const [search, setSearch] = useState("");
  const [country, setCountry] = useState("");
  const [language, setLanguage] = useState("");
  const [projectType, setProjectType] = useState("");
  const [focusDimension, setFocusDimension] = useState<DimensionKey>("country");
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
        return valuesFor(row, headers, dimension).includes(selected);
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
      DIMENSIONS.filter((dimension) => filteredDimensionMap[dimension.key].length > 0).map(
        (dimension) => ({
          dimension,
          rows: filteredDimensionMap[dimension.key],
          narrative: buildNarrative(
            dimension,
            filteredDimensionMap[dimension.key],
            filteredRows.length,
          ),
        }),
      ),
    [filteredDimensionMap, filteredRows.length],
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

  const downloadAnalysis = () => {
    const content = [
      "Survey Pool 人力画像分析报告",
      `数据文件：${fileName}`,
      `工作表：${sheetName}`,
      `分析人数：${filteredRows.length.toLocaleString()}`,
      `生成时间：${new Date().toLocaleString("zh-CN")}`,
      "",
      ...analysisSections.flatMap((section, index) => [
        `${index + 1}. ${section.dimension.label}`,
        section.narrative,
        "",
      ]),
    ].join("\r\n");
    downloadBlob(
      new Blob(["\uFEFF", content], { type: "text/plain;charset=utf-8" }),
      `Survey-Pool-分析报告-${new Date().toISOString().slice(0, 10)}.txt`,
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
          <span className="kicker">SURVEY POOL · EXECUTIVE TALENT VIEW</span>
          <h1>一份 Survey Pool，<br />看清整个人才供给。</h1>
          <p>
            自动识别固定字段，生成地域、语言、工时、教育、经验、设备与项目经验多维看板。
            所有计算都在你的浏览器中完成。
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
                  <button className="primary" onClick={downloadReport}>下载周报 Excel</button>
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
                  <span>AUTO-GENERATED MANAGEMENT BRIEF</span>
                  <h2>人力画像（Survey Pool）分析报告</h2>
                  <p>
                    根据当前筛选后的 {filteredRows.length.toLocaleString()} 条记录自动生成；
                    文字中的人数和占比与上方筛选条件同步变化。
                  </p>
                </div>
                <div className="actions">
                  <button onClick={downloadAnalysis}>下载文字报告</button>
                  <button className="primary" onClick={() => window.print()}>打印 / PDF</button>
                </div>
              </div>
              <div className="report-summary">
                <strong>{filteredRows.length.toLocaleString()}</strong>
                <span>本次分析人才数</span>
                <i />
                <strong>{analysisSections.length}</strong>
                <span>已生成分析维度</span>
                <i />
                <strong>{filteredDimensionMap.country.length}</strong>
                <span>覆盖国家 / 地区</span>
                <i />
                <strong>{filteredDimensionMap.language.length}</strong>
                <span>识别语言</span>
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
                      <DimensionChart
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
