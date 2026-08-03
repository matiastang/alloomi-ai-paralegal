import { describe, expect, it } from "vitest";
import {
  ACCEPTED_STATUSES,
  AI_ACTOR,
  HUMAN_ACTOR,
  OPEN_STATUSES,
  applyIssueAction,
  seedIssues,
} from "./issueActions.js";

const baseIssue = {
  id: "ISS-001",
  title: "责任限制条款过宽",
  clause: "第 8.2 条",
  section: "责任限制",
  severity: "高",
  status: "待处理",
  evidence: "8.2 原文证据。",
  recommendation: "建议修改后的条款。",
  reason: "修改理由。",
  confidence: 94,
};

const T0 = "2026-08-03T02:00:00.000Z";
const T1 = "2026-08-03T03:00:00.000Z";
const T2 = "2026-08-03T04:00:00.000Z";

describe("seedIssues", () => {
  it("attaches an initial AI proposed event to every issue", () => {
    const seeded = seedIssues([baseIssue], T0);
    expect(seeded).toHaveLength(1);
    expect(seeded[0].history).toEqual([
      {
        at: T0,
        actor: AI_ACTOR,
        action: "proposed",
        text: baseIssue.recommendation,
      },
    ]);
    // original fields preserved
    expect(seeded[0].evidence).toBe(baseIssue.evidence);
  });

  it("does not mutate the input issues", () => {
    const input = [{ ...baseIssue }];
    seedIssues(input, T0);
    expect(input[0].history).toBeUndefined();
  });
});

describe("applyIssueAction", () => {
  it("accept moves 待处理 -> 已采纳 and records the human actor", () => {
    const issue = seedIssues([baseIssue], T0)[0];
    const next = applyIssueAction(issue, "accept", {}, T1);
    expect(next.status).toBe("已采纳");
    expect(next.history).toHaveLength(2);
    expect(next.history[1]).toMatchObject({
      at: T1,
      actor: HUMAN_ACTOR,
      action: "accepted",
      fromStatus: "待处理",
      toStatus: "已采纳",
    });
  });

  it("editAccept replaces the recommendation and records before/after text", () => {
    const issue = seedIssues([baseIssue], T0)[0];
    const next = applyIssueAction(
      issue,
      "editAccept",
      { text: "人工编辑后的条款。" },
      T1,
    );
    expect(next.status).toBe("已编辑");
    expect(next.recommendation).toBe("人工编辑后的条款。");
    expect(next.history[1]).toMatchObject({
      action: "edited",
      fromStatus: "待处理",
      toStatus: "已编辑",
      previousText: "建议修改后的条款。",
      text: "人工编辑后的条款。",
    });
    // evidence stays untouched
    expect(next.evidence).toBe(baseIssue.evidence);
  });

  it("reject moves to 已驳回 without touching the recommendation", () => {
    const issue = seedIssues([baseIssue], T0)[0];
    const next = applyIssueAction(issue, "reject", {}, T1);
    expect(next.status).toBe("已驳回");
    expect(next.recommendation).toBe(baseIssue.recommendation);
    expect(next.history[1]).toMatchObject({
      action: "rejected",
      toStatus: "已驳回",
    });
  });

  it("reopen moves a resolved issue back to 待处理", () => {
    const issue = seedIssues([{ ...baseIssue, status: "已驳回" }], T0)[0];
    const next = applyIssueAction(issue, "reopen", {}, T1);
    expect(next.status).toBe("待处理");
    expect(next.history[1]).toMatchObject({
      action: "reopened",
      fromStatus: "已驳回",
      toStatus: "待处理",
    });
  });

  it("requestCollaboration moves to 协作中", () => {
    const issue = seedIssues([baseIssue], T0)[0];
    const next = applyIssueAction(issue, "requestCollaboration", {}, T1);
    expect(next.status).toBe("协作中");
    expect(next.history[1].action).toBe("collaboration_requested");
  });

  it("accumulates a full pipeline across sequential actions", () => {
    let issue = seedIssues([baseIssue], T0)[0];
    issue = applyIssueAction(issue, "reject", {}, T1);
    issue = applyIssueAction(issue, "reopen", {}, T2);
    issue = applyIssueAction(issue, "accept", {}, "2026-08-03T05:00:00.000Z");
    expect(issue.status).toBe("已采纳");
    expect(issue.history.map((entry) => entry.action)).toEqual([
      "proposed",
      "rejected",
      "reopened",
      "accepted",
    ]);
    expect(issue.history[3].fromStatus).toBe("待处理");
  });

  it("does not mutate the original issue", () => {
    const issue = seedIssues([baseIssue], T0)[0];
    applyIssueAction(issue, "accept", {}, T1);
    expect(issue.status).toBe("待处理");
    expect(issue.history).toHaveLength(1);
  });

  it("rejects an unknown action", () => {
    const issue = seedIssues([baseIssue], T0)[0];
    expect(() => applyIssueAction(issue, "destroy", {}, T1)).toThrow();
  });

  it("rejects editAccept with empty text", () => {
    const issue = seedIssues([baseIssue], T0)[0];
    expect(() => applyIssueAction(issue, "editAccept", { text: "" }, T1)).toThrow();
    expect(() => applyIssueAction(issue, "editAccept", {}, T1)).toThrow();
  });
});

describe("status groups", () => {
  it("accepted and open groups cover the resolve outcomes", () => {
    expect(ACCEPTED_STATUSES).toEqual(["已采纳", "已编辑"]);
    expect(OPEN_STATUSES).toEqual(["待处理", "协作中"]);
  });
});
