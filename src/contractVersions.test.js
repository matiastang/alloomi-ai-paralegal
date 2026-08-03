import { Packer } from "docx";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { EVIDENCE, contractParagraphs } from "./contractDocument.js";
import { applyIssueAction, seedIssues } from "./issueActions.js";
import {
  buildOriginalDoc,
  buildSuggestionDoc,
  buildTraceDoc,
  buildWorkingDoc,
} from "./contractVersions.js";

const T0 = "2026-08-03T02:00:00.000Z";
const T1 = "2026-08-03T03:00:00.000Z";

// One fixture issue per evidence entry so every contract segment resolves.
function fixtureIssues(status = "待处理") {
  return seedIssues(
    Object.entries(EVIDENCE).map(([id, evidence], index) => ({
      id,
      title: `问题 ${id}`,
      clause: `第 ${index + 1} 条`,
      section: "测试",
      severity: "中",
      status,
      evidence,
      recommendation: `${id} 的建议修改文本。`,
      reason: `${id} 的修改理由。`,
      confidence: 90,
    })),
    T0,
  );
}

async function documentXml(doc) {
  const buffer = await Packer.toBuffer(doc);
  const zip = await JSZip.loadAsync(buffer);
  return zip.file("word/document.xml").async("string");
}

const countTag = (xml, tag) => xml.split(tag).length - 1;

describe("buildOriginalDoc", () => {
  it("renders plain evidence text with no tracked changes", async () => {
    const xml = await documentXml(buildOriginalDoc(fixtureIssues()));
    expect(countTag(xml, "<w:ins ")).toBe(0);
    expect(countTag(xml, "<w:del ")).toBe(0);
    expect(xml).toContain(EVIDENCE["ISS-001"]);
    expect(xml).not.toContain("ISS-001 的建议修改文本。");
  });
});

describe("buildSuggestionDoc", () => {
  it("marks every issue as a tracked change regardless of status", async () => {
    const issues = fixtureIssues(); // all 待处理
    const xml = await documentXml(buildSuggestionDoc(issues));
    const issueSegmentCount = contractParagraphs
      .flatMap((paragraph) => paragraph.segments ?? [])
      .filter((segment) => segment.issueId).length;
    expect(issueSegmentCount).toBe(Object.keys(EVIDENCE).length);
    expect(countTag(xml, "<w:ins ")).toBe(issueSegmentCount);
    expect(countTag(xml, "<w:del ")).toBe(issueSegmentCount);
    expect(xml).toContain("ISS-011 的建议修改文本。");
  });
});

describe("buildWorkingDoc", () => {
  it("applies tracked changes only for accepted / edited issues", async () => {
    let issues = fixtureIssues();
    issues = issues.map((issue, index) => {
      if (index === 0) return applyIssueAction(issue, "accept", {}, T1);
      if (index === 1)
        return applyIssueAction(
          issue,
          "editAccept",
          { text: "人工改写后的 ISS-002 条款。" },
          T1,
        );
      if (index === 2) return applyIssueAction(issue, "reject", {}, T1);
      return issue;
    });
    const xml = await documentXml(buildWorkingDoc(issues));

    // exactly two resolved-with-change issues -> two ins + two del
    expect(countTag(xml, "<w:ins ")).toBe(2);
    expect(countTag(xml, "<w:del ")).toBe(2);
    // accepted issue: AI recommendation inserted
    expect(xml).toContain("ISS-001 的建议修改文本。");
    // edited issue: human text inserted, not the AI draft
    expect(xml).toContain("人工改写后的 ISS-002 条款。");
    expect(xml).not.toContain("ISS-002 的建议修改文本。");
    // rejected issue: original evidence stays, recommendation absent
    expect(xml).toContain(EVIDENCE["ISS-003"]);
    expect(xml).not.toContain("ISS-003 的建议修改文本。");
    // pending issue: original evidence stays as well
    expect(xml).toContain(EVIDENCE["ISS-004"]);
  });

  it("renders no tracked changes when nothing is resolved", async () => {
    const xml = await documentXml(buildWorkingDoc(fixtureIssues()));
    expect(countTag(xml, "<w:ins ")).toBe(0);
    expect(countTag(xml, "<w:del ")).toBe(0);
  });
});

describe("buildTraceDoc", () => {
  it("records the full AI -> human pipeline for every issue", async () => {
    let issues = fixtureIssues();
    issues = issues.map((issue, index) => {
      if (index === 0) return applyIssueAction(issue, "accept", {}, T1);
      if (index === 3)
        return applyIssueAction(
          issue,
          "editAccept",
          { text: "人工改写后的 ISS-004 条款。" },
          T1,
        );
      if (index === 4) return applyIssueAction(issue, "reject", {}, T1);
      return issue;
    });
    const xml = await documentXml(buildTraceDoc(issues));

    // every issue appears in the trace
    for (const id of Object.keys(EVIDENCE)) {
      expect(xml).toContain(id);
    }
    // AI proposal events
    expect(xml).toContain("AI 提出建议");
    // human decisions with labels
    expect(xml).toContain("采纳修改");
    expect(xml).toContain("编辑后采纳");
    expect(xml).toContain("驳回建议");
    // edit trail keeps before/after text
    expect(xml).toContain("ISS-004 的建议修改文本。");
    expect(xml).toContain("人工改写后的 ISS-004 条款。");
    // timestamps are rendered
    expect(xml).toContain(T1);
  });
});
