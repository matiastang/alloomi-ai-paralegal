// Contract document builders — one source for every docx variant derived
// from contractDocument.js + live issue state:
//
//   buildOriginalDoc    原始文档（无任何修订）
//   buildSuggestionDoc  建议修改文档（全部 AI 建议以修订形式展示）
//   buildWorkingDoc     处理结果文档（仅已采纳/已编辑的建议写入修订）
//   buildTraceDoc       Execution Trace（AI 处理与人工确认链路）
//
// The first three feed both the in-app preview (DocumentPage) and the
// export package (reviewPackage.js).
import {
  AlignmentType,
  DeletedTextRun,
  Document,
  HeadingLevel,
  InsertedTextRun,
  Packer,
  Paragraph,
  TextRun,
} from "docx";
import {
  contractParagraphs,
  indexById,
  segmentText,
} from "./contractDocument.js";
import { ACCEPTED_STATUSES, AI_ACTOR, HUMAN_ACTOR } from "./issueActions.js";

const SERIF = "宋体";
const SANS = "黑体";

// ---- shared contract paragraph renderers (mirror generate-sample-docx.mjs) ----

export function renderContractParagraph(paragraph, issuesById, decorateSegment) {
  if (paragraph.type === "title") {
    return new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 240 },
      children: [
        new TextRun({ text: paragraph.text, bold: true, size: 40, font: SANS }),
      ],
    });
  }
  if (paragraph.type === "lead") {
    return new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 360 },
      children: [
        new TextRun({ text: paragraph.text, size: 22, font: SERIF, color: "5F6D80" }),
      ],
    });
  }
  if (paragraph.type === "section") {
    return new Paragraph({
      spacing: { before: 280, after: 120 },
      children: [
        new TextRun({ text: paragraph.text, bold: true, size: 28, font: SANS }),
      ],
    });
  }
  return new Paragraph({
    spacing: { after: 120 },
    indent: { firstLine: 480 },
    children: paragraph.segments.flatMap((segment) =>
      decorateSegment(segment, issuesById[segment.issueId], issuesById),
    ),
  });
}

export function plainRun(segment, issuesById) {
  return new TextRun({
    text: segmentText(segment, issuesById),
    size: 24,
    font: SERIF,
  });
}

export function contractDoc({ issues, decorateSegment, comments, title }) {
  const issuesById = indexById(issues);
  return new Document({
    creator: "Alloomi AI Paralegal",
    title,
    styles: { default: { document: { run: { font: SERIF, size: 24 } } } },
    ...(comments ? { comments: { children: comments } } : {}),
    sections: [
      {
        properties: {},
        children: contractParagraphs.map((paragraph) =>
          renderContractParagraph(paragraph, issuesById, decorateSegment),
        ),
      },
    ],
  });
}

// Tracked-change pair: strike the evidence, insert the recommendation.
function changeRuns(issue, changeId, author, insertedText) {
  const date = new Date().toISOString();
  return [
    new DeletedTextRun({
      id: changeId.next++,
      author,
      date,
      text: issue.evidence,
      size: 24,
      font: SERIF,
    }),
    new InsertedTextRun({
      id: changeId.next++,
      author,
      date,
      text: insertedText,
      size: 24,
      font: SERIF,
    }),
  ];
}

// ---- 原始文档: plain text, no tracked changes ----

export function buildOriginalDoc(issues = []) {
  return contractDoc({
    issues,
    title: "SaaS 服务采购合同 原文 V3",
    decorateSegment: (segment, _issue, issuesById) => [
      plainRun(segment, issuesById),
    ],
  });
}

// ---- 建议修改文档: every AI suggestion shown as a tracked change ----

export function buildSuggestionDoc(issues) {
  const changeId = { next: 1 };
  return contractDoc({
    issues,
    title: "SaaS 服务采购合同 建议修改 V3",
    decorateSegment: (segment, issue, issuesById) => {
      if (!segment.issueId || !issue) {
        return [plainRun(segment, issuesById)];
      }
      return changeRuns(issue, changeId, AI_ACTOR, issue.recommendation);
    },
  });
}

// ---- 处理结果文档: tracked changes only for accepted / edited issues ----

export function buildWorkingDoc(issues) {
  const changeId = { next: 1 };
  return contractDoc({
    issues,
    title: "SaaS 服务采购合同 修订版 V3",
    decorateSegment: (segment, issue, issuesById) => {
      if (!segment.issueId || !issue || !ACCEPTED_STATUSES.includes(issue.status)) {
        return [plainRun(segment, issuesById)];
      }
      const author = issue.status === "已编辑" ? HUMAN_ACTOR : AI_ACTOR;
      return changeRuns(issue, changeId, author, issue.recommendation);
    },
  });
}

// ---- Execution Trace: AI 处理与人工确认链路 ----

const ACTION_LABELS = {
  proposed: "AI 提出建议",
  accepted: "采纳修改",
  edited: "编辑后采纳",
  rejected: "驳回建议",
  reopened: "重新打开",
  collaboration_requested: "请求协作",
};

function traceEntryParagraphs(issue, entry) {
  const label = ACTION_LABELS[entry.action] ?? entry.action;
  const lines = [`[${entry.at}] ${entry.actor} · ${label}`];

  if (entry.action === "proposed") {
    lines.push(`建议：${entry.text}（置信度 ${issue.confidence}%）`);
    lines.push(`理由：${issue.reason}`);
  } else if (entry.action === "edited") {
    lines.push(`修改前：${entry.previousText}`);
    lines.push(`修改后：${entry.text}`);
  } else if (entry.fromStatus && entry.toStatus && entry.fromStatus !== entry.toStatus) {
    lines.push(`状态：${entry.fromStatus} → ${entry.toStatus}`);
  }

  return lines.map(
    (text, index) =>
      new Paragraph({
        spacing: { after: 40 },
        indent: { left: index === 0 ? 240 : 480 },
        children: [
          new TextRun({ text, size: 20, font: SERIF, bold: index === 0 }),
        ],
      }),
  );
}

export function buildTraceDoc(issues) {
  const heading = (text) =>
    new Paragraph({
      heading: HeadingLevel.HEADING_2,
      spacing: { before: 240, after: 80 },
      children: [new TextRun({ text, bold: true, size: 28, font: SANS })],
    });

  return new Document({
    creator: "Alloomi AI Paralegal",
    title: "SaaS 服务采购合同 Execution Trace V3",
    styles: { default: { document: { run: { font: SERIF, size: 20 } } } },
    sections: [
      {
        properties: {},
        children: [
          new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: { after: 240 },
            children: [
              new TextRun({
                text: "Execution Trace · AI 处理与人工确认链路",
                bold: true,
                size: 40,
                font: SANS,
              }),
            ],
          }),
          new Paragraph({
            spacing: { after: 160 },
            children: [
              new TextRun({
                text: "合同：云途科技 SaaS 服务采购合同 · 基于版本 V3",
                size: 20,
                font: SERIF,
                color: "5F6D80",
              }),
            ],
          }),
          ...issues.flatMap((issue) => [
            heading(
              `${issue.id}【${issue.severity}风险】${issue.title}（${issue.clause} · 当前状态：${issue.status}）`,
            ),
            ...(issue.history ?? []).flatMap((entry) =>
              traceEntryParagraphs(issue, entry),
            ),
          ]),
          new Paragraph({
            spacing: { before: 240 },
            children: [
              new TextRun({
                text: "本链路记录由 Alloomi AI Paralegal 生成，作为审阅过程的审计依据。",
                size: 20,
                font: SERIF,
                color: "5F6D80",
              }),
            ],
          }),
        ],
      },
    ],
  });
}

// Convenience for the in-app preview: build a variant and pack it.
export async function packVariant(variant, issues) {
  const builders = {
    original: buildOriginalDoc,
    suggestion: buildSuggestionDoc,
    working: buildWorkingDoc,
  };
  const build = builders[variant];
  if (!build) throw new Error(`Unknown contract variant: ${variant}`);
  return Packer.toBlob(build(issues));
}
