// Issue resolution state machine + decision audit trail.
//
// Every issue carries a `history` array describing its full pipeline:
// the initial AI proposal followed by each human decision (accept /
// edit-accept / reject / reopen / collaboration request). The history is
// the data source for the Execution Trace export (contractVersions.js).
//
// All functions are pure: they never mutate the issue they receive.

export const AI_ACTOR = "Alloomi AI";
export const HUMAN_ACTOR = "法务 Owner"; // single-user prototype, no identity yet

export const ACCEPTED_STATUSES = ["已采纳", "已编辑"];
export const OPEN_STATUSES = ["待处理", "协作中"];

// action -> { toStatus, event } — event names are stable, they are stored
// in history and rendered by the Execution Trace builder.
const ACTIONS = {
  accept: { toStatus: "已采纳", event: "accepted" },
  editAccept: { toStatus: "已编辑", event: "edited" },
  reject: { toStatus: "已驳回", event: "rejected" },
  reopen: { toStatus: "待处理", event: "reopened" },
  requestCollaboration: { toStatus: "协作中", event: "collaboration_requested" },
};

// Attach the initial AI proposal event to issues loaded from the seed data.
export function seedIssues(issues, at = new Date().toISOString()) {
  return issues.map((issue) => ({
    ...issue,
    history: issue.history ?? [
      { at, actor: AI_ACTOR, action: "proposed", text: issue.recommendation },
    ],
  }));
}

// Apply a human decision. `payload.text` is required for "editAccept".
// `at` is injectable for deterministic tests; defaults to now.
export function applyIssueAction(
  issue,
  action,
  payload = {},
  at = new Date().toISOString(),
) {
  const spec = ACTIONS[action];
  if (!spec) {
    throw new Error(`Unknown issue action: ${action}`);
  }

  const entry = {
    at,
    actor: HUMAN_ACTOR,
    action: spec.event,
    fromStatus: issue.status,
    toStatus: spec.toStatus,
  };

  const next = {
    ...issue,
    status: spec.toStatus,
    history: [...(issue.history ?? []), entry],
  };

  if (action === "editAccept") {
    if (typeof payload.text !== "string" || payload.text.length === 0) {
      throw new Error("editAccept requires a non-empty payload.text");
    }
    entry.previousText = issue.recommendation;
    entry.text = payload.text;
    next.recommendation = payload.text;
  }

  return next;
}
