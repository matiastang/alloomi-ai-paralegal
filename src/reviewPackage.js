// Builds the real Review Package deliverables for the ExportModal.
// All four documents are generated in the browser with the `docx` library,
// from the shared contract structure (contractDocument.js) plus the live
// issue state, then downloaded directly or zipped when several are selected.
import {
  AlignmentType,
  CommentRangeEnd,
  CommentRangeStart,
  CommentReference,
  DeletedTextRun,
  Document,
  HeadingLevel,
  InsertedTextRun,
  Packer,
  Paragraph,
  Table,
  TableCell,
  TableRow,
  TextRun,
  WidthType,
} from "docx";
import JSZip from "jszip";
import {
  contractParagraphs,
  indexById,
  segmentText,
} from "./contractDocument.js";

const SERIF = "宋体";
const SANS = "黑体";

const PACKAGE_BASENAME = "云途科技_SaaS服务采购合同_Review_Package_V3";
const OWNER_PLACEHOLDER = "法务 Owner"; // issue data model has no owner field yet

const ACCEPTED_STATUSES = ["已采纳", "已编辑"];
const OPEN_STATUSES = ["待处理", "协作中"];

const SEVERITY_ORDER = { 高: 0, 中: 1, 低: 2 };

// ---- shared contract paragraph renderers (mirror generate-sample-docx.mjs) ----

function renderContractParagraph(paragraph, issuesById, decorateSegment) {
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

function plainRun(segment, issuesById) {
  return new TextRun({
    text: segmentText(segment, issuesById),
    size: 24,
    font: SERIF,
  });
}

function contractDoc({ issues, decorateSegment, comments, title }) {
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

// ---- 修订版 Word: real tracked changes (w:ins / w:del) for accepted issues ----

export function buildRedlineDoc(issues) {
  let changeId = 1;
  return contractDoc({
    issues,
    title: "SaaS 服务采购合同 修订版 V3",
    decorateSegment: (segment, issue, issuesById) => {
      if (!segment.issueId || !issue || !ACCEPTED_STATUSES.includes(issue.status)) {
        return [plainRun(segment, issuesById)];
      }
      const author = issue.status === "已编辑" ? OWNER_PLACEHOLDER : "Alloomi AI";
      const date = new Date().toISOString();
      return [
        new DeletedTextRun({
          id: changeId++,
          author,
          date,
          text: issue.evidence,
          size: 24,
          font: SERIF,
        }),
        new InsertedTextRun({
          id: changeId++,
          author,
          date,
          text: issue.recommendation,
          size: 24,
          font: SERIF,
        }),
      ];
    },
  });
}

// ---- 带批注 Word: Word comments anchored at clauses with open issues ----

export function buildCommentsDoc(issues) {
  const openIssues = issues.filter((issue) => OPEN_STATUSES.includes(issue.status));
  const commentIdByIssue = new Map(openIssues.map((issue, index) => [issue.id, index + 1]));

  return contractDoc({
    issues,
    title: "SaaS 服务采购合同 带批注 V3",
    comments: openIssues.map((issue) => ({
      id: commentIdByIssue.get(issue.id),
      author: "Alloomi AI",
      initials: "AI",
      date: new Date(),
      children: [
        new Paragraph({
          children: [
            new TextRun({
              text: `【${issue.severity}风险 · ${issue.status}】${issue.title}`,
              bold: true,
              size: 20,
            }),
          ],
        }),
        new Paragraph({
          children: [new TextRun({ text: `建议：${issue.recommendation}`, size: 20 })],
        }),
        new Paragraph({
          children: [new TextRun({ text: `理由：${issue.reason}`, size: 20 })],
        }),
      ],
    })),
    decorateSegment: (segment, issue, issuesById) => {
      const commentId = issue && commentIdByIssue.get(issue.id);
      if (!segment.issueId || !commentId) {
        return [plainRun(segment, issuesById)];
      }
      return [
        new CommentRangeStart(commentId),
        plainRun(segment, issuesById),
        new CommentRangeEnd(commentId),
        new CommentReference(commentId),
      ];
    },
  });
}

// ---- 审查意见摘要 ----

function nextStepFor(issue) {
  if (ACCEPTED_STATUSES.includes(issue.status)) return "已确认，修改写入修订版合同。";
  if (issue.status === "已驳回") return "已驳回，保留审计记录，无需处理。";
  return "待法务 Owner 确认后写入合同。";
}

export function buildSummaryDoc(issues) {
  const open = issues.filter((issue) => OPEN_STATUSES.includes(issue.status));
  const accepted = issues.filter((issue) => ACCEPTED_STATUSES.includes(issue.status));
  const high = issues.filter((issue) => issue.severity === "高");
  const sorted = [...issues].sort(
    (a, b) => (SEVERITY_ORDER[a.severity] ?? 3) - (SEVERITY_ORDER[b.severity] ?? 3),
  );

  const heading = (text) =>
    new Paragraph({
      heading: HeadingLevel.HEADING_2,
      spacing: { before: 240, after: 80 },
      children: [new TextRun({ text, bold: true, size: 28, font: SANS })],
    });
  const body = (text) =>
    new Paragraph({
      spacing: { after: 80 },
      children: [new TextRun({ text, size: 22, font: SERIF })],
    });

  return new Document({
    creator: "Alloomi AI Paralegal",
    title: "SaaS 服务采购合同 审查意见摘要 V3",
    styles: { default: { document: { run: { font: SERIF, size: 22 } } } },
    sections: [
      {
        properties: {},
        children: [
          new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: { after: 240 },
            children: [
              new TextRun({ text: "审查意见摘要", bold: true, size: 40, font: SANS }),
            ],
          }),
          body("合同：云途科技 SaaS 服务采购合同 · 基于版本 V3"),
          body(
            `共识别 ${issues.length} 项问题：已确认 ${accepted.length} 项，未决 ${open.length} 项；其中高风险 ${high.length} 项。`,
          ),
          ...(open.length > 0
            ? [
                new Paragraph({
                  spacing: { after: 160 },
                  children: [
                    new TextRun({
                      text: `提示：仍有 ${open.length} 项未决问题，本交付文件标记“存在未决问题”。`,
                      bold: true,
                      size: 22,
                      font: SERIF,
                      color: "B45309",
                    }),
                  ],
                }),
              ]
            : []),
          ...sorted.flatMap((issue) => [
            heading(`【${issue.severity}风险】${issue.title}（${issue.clause} · ${issue.status}）`),
            body(`风险与业务影响：${issue.reason}`),
            body(`处理建议：${issue.recommendation}`),
            body(`下一步：${nextStepFor(issue)}`),
          ]),
          new Paragraph({
            spacing: { before: 240 },
            children: [
              new TextRun({
                text: "本文件由 Alloomi AI Paralegal 生成，请由法务 Owner 完成最终确认。",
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

// ---- 完整问题清单 ----

export function buildIssuesDoc(issues) {
  const headerCell = (text) =>
    new TableCell({
      shading: { fill: "EEF2F7" },
      children: [
        new Paragraph({
          children: [new TextRun({ text, bold: true, size: 18, font: SANS })],
        }),
      ],
    });
  const cell = (text) =>
    new TableCell({
      children: [
        new Paragraph({
          children: [new TextRun({ text: String(text ?? ""), size: 18, font: SERIF })],
        }),
      ],
    });

  return new Document({
    creator: "Alloomi AI Paralegal",
    title: "SaaS 服务采购合同 完整问题清单 V3",
    styles: { default: { document: { run: { font: SERIF, size: 20 } } } },
    sections: [
      {
        properties: {
          page: { size: { orientation: "landscape" } },
        },
        children: [
          new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: { after: 200 },
            children: [
              new TextRun({ text: "完整问题清单", bold: true, size: 36, font: SANS }),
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
          new Table({
            width: { size: 100, type: WidthType.PERCENTAGE },
            rows: [
              new TableRow({
                tableHeader: true,
                children: ["ID", "条款", "问题", "风险", "状态", "负责人", "置信度", "证据原文", "处理建议"].map(
                  headerCell,
                ),
              }),
              ...issues.map(
                (issue) =>
                  new TableRow({
                    children: [
                      issue.id,
                      issue.clause,
                      issue.title,
                      issue.severity,
                      issue.status,
                      OWNER_PLACEHOLDER,
                      `${issue.confidence}%`,
                      issue.evidence,
                      issue.recommendation,
                    ].map(cell),
                  }),
              ),
            ],
          }),
        ],
      },
    ],
  });
}

// ---- packaging + download ----

const BUILDERS = {
  redline: { name: "云途科技_SaaS服务采购合同_修订版_V3.docx", build: buildRedlineDoc },
  comments: { name: "云途科技_SaaS服务采购合同_带批注_V3.docx", build: buildCommentsDoc },
  summary: { name: "云途科技_SaaS服务采购合同_审查意见摘要_V3.docx", build: buildSummaryDoc },
  issues: { name: "云途科技_SaaS服务采购合同_完整问题清单_V3.docx", build: buildIssuesDoc },
};

function download(blob, filename) {
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = filename;
  link.click();
  URL.revokeObjectURL(url);
}

// options: { redline, comments, summary, issues } — keys of BUILDERS.
// Returns the number of files generated.
export async function generateReviewPackage(issues, options) {
  const selected = Object.keys(BUILDERS).filter((key) => options[key]);
  if (selected.length === 0) return 0;

  const files = [];
  for (const key of selected) {
    const blob = await Packer.toBlob(BUILDERS[key].build(issues));
    files.push({ name: BUILDERS[key].name, blob });
  }

  if (files.length === 1) {
    download(files[0].blob, files[0].name);
  } else {
    const zip = new JSZip();
    files.forEach((file) => zip.file(file.name, file.blob));
    const blob = await zip.generateAsync({ type: "blob" });
    download(blob, `${PACKAGE_BASENAME}.zip`);
  }

  return files.length;
}
