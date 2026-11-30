import { projectScheduleStatus } from "./project-dates.js";

export const PORTFOLIO_KEY = "am2r-research-portfolio-v1";
export const PROJECT_KEY = "am2r-projects-v1";
export const DECISIONS = ["Continue", "Accelerate", "Re-scope", "Pause", "Close"];

export const list = value => Array.isArray(value) ? value : [];

export function reviewDate() {
  return new Intl.DateTimeFormat("sv-SE", { timeZone: "Asia/Riyadh", dateStyle: "short" }).format();
}

export function readProjects(record) {
  if (!record) return [];
  const data = JSON.parse(record.value);
  if (!Array.isArray(data) || data.some(project => !project || project.id == null)) {
    throw new Error("Nyx project records could not be read safely.");
  }
  return data;
}

export function readPortfolio(record) {
  if (!record) return { goals: [], reviews: [] };
  const data = JSON.parse(record.value);
  if (!data || !Array.isArray(data.goals) || !Array.isArray(data.reviews)
    || data.goals.some(goal => !goal || typeof goal.id !== "string")
    || data.reviews.some(review => !review || typeof review.projectId !== "string")) {
    throw new Error("Saved portfolio records could not be read safely.");
  }
  return data;
}

export function upsert(items, value, key) {
  const existing = items.some(item => item[key] === value[key]);
  return existing ? items.map(item => item[key] === value[key] ? value : item) : [...items, value];
}

export function summarizePortfolio(projects, portfolio, today = reviewDate()) {
  const reviews = new Map(portfolio.reviews.map(review => [review.projectId, review]));
  const goals = new Map(portfolio.goals.map(goal => [goal.id, goal]));
  return projects.map(project => {
    const id = String(project.id);
    const review = reviews.get(id);
    const packages = list(project.workPackages).filter(Boolean);
    const tasks = packages.flatMap(packet => list(packet.tasks).filter(Boolean));
    const status = projectScheduleStatus(project, today.slice(0, 7));
    const open = !/^(completed|closed|archived|cancelled|canceled|scheduled)$/i.test(status);
    const owner = [project.projectLead, project.pi].find(value => typeof value === "string" && value.trim())?.trim() || "";
    const evidence = list(project.evidence).filter(Boolean).length;
    const overdue = open ? packages.filter(packet => {
      const packetTasks = list(packet.tasks).filter(Boolean);
      const finished = packetTasks.length ? packetTasks.every(task => task.done) : Boolean(packet.completed);
      const date = packet.dueDate;
      return !finished && /^\d{4}-\d{2}-\d{2}$/.test(date || "") && date < today;
    }).length : 0;
    const goal = goals.get(review?.goalId);
    const issues = [];
    if (overdue) issues.push(`${overdue} overdue work package${overdue === 1 ? "" : "s"}`);
    if (status === "Past planned end") issues.push("Past planned end");
    if (open && !owner) issues.push("Owner missing");
    if (open && !goal) issues.push("Goal not linked");
    if (open && !evidence) issues.push("Evidence not linked");
    if (open && review?.due && review.due < today && review.action) issues.push("Portfolio action overdue");
    if (open && !review?.action) issues.push("Next action missing");
    return {
      id, title: project.title || "Untitled project", number: project.projectNumber || "",
      owner, status, open, taskCount: tasks.length, completedTasks: tasks.filter(task => task.done).length,
      evidence, overdue, issues, goalId: goal?.id || "", goalTitle: goal?.title || "",
      review: review || null,
    };
  }).sort((a, b) => Number(b.open) - Number(a.open) || b.overdue - a.overdue
    || b.issues.length - a.issues.length || a.title.localeCompare(b.title));
}

export function exportSnapshot(rows, goals, includeNotes, today = reviewDate()) {
  return {
    schema: "nyx-research-portfolio-v1", snapshotDate: today,
    coverage: "Projects recorded in the signed-in Nyx account and explicit portfolio goals.",
    goals,
    projects: rows.map(({ review, owner, ...row }) => ({
      ...row, ownerRecorded: Boolean(owner),
      decision: review?.decision || "",
      actionDue: review?.due || "",
      reviewedOn: review?.reviewedOn || "",
      ...(includeNotes && review ? { nextAction: review.action, reviewNote: review.note } : {}),
    })),
  };
}
