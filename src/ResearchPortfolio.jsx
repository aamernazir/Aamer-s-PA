import React, { createContext, useEffect, useRef, useState } from "react";
import { ArrowLeft, Download, Plus } from "lucide-react";
import {
  DECISIONS, PORTFOLIO_KEY, PROJECT_KEY, exportSnapshot, readPortfolio,
  readProjects, reviewDate, summarizePortfolio, upsert,
} from "./research-portfolio.js";
import "./research-portfolio.css";

export const PortfolioNavigation = createContext(null);

const emptyGoal = { id: "", title: "", horizon: "", success: "" };
const emptyReview = { goalId: "", decision: "", action: "", due: "", note: "" };

export default function ResearchPortfolio({ onBack }) {
  const [data, setData] = useState(null);
  const [error, setError] = useState("");
  const [message, setMessage] = useState("");
  const [busy, setBusy] = useState(false);
  const [goalDraft, setGoalDraft] = useState(null);
  const [editing, setEditing] = useState("");
  const [reviewDraft, setReviewDraft] = useState(emptyReview);
  const running = useRef(false);
  const reviewForm = useRef(null);
  useEffect(() => {
    if (editing) reviewForm.current?.focus();
  }, [editing]);
  useEffect(() => {
    let active = true;
    Promise.all([window.storage.get(PROJECT_KEY), window.storage.get(PORTFOLIO_KEY)])
      .then(([projects, portfolio]) => {
        if (active) setData({ projects: readProjects(projects), portfolio: readPortfolio(portfolio) });
      })
      .catch(() => { if (active) setError("Nyx could not load the portfolio. Check cloud sync and reopen this view."); });
    return () => { active = false; };
  }, []);

  const rows = data ? summarizePortfolio(data.projects, data.portfolio) : [];
  const goals = data?.portfolio.goals || [];
  const open = rows.filter(row => row.open);
  const flagged = open.filter(row => row.issues.length);
  const completed = rows.filter(row => row.status === "Completed");
  const withEvidence = rows.filter(row => row.evidence);
  const current = rows.find(row => row.id === editing);

  async function save(portfolio, finish) {
    if (running.current) return;
    running.current = true;
    setBusy(true);
    setError("");
    setMessage("");
    try {
      await window.storage.set(PORTFOLIO_KEY, JSON.stringify(portfolio));
      setData(previous => ({ ...previous, portfolio }));
      finish();
      setMessage("Saved in Nyx.");
    } catch {
      setError("The change could not be saved. Your draft is still open.");
    } finally {
      running.current = false;
      setBusy(false);
    }
  }

  function saveGoal(event) {
    event.preventDefault();
    if (!goalDraft.title.trim() || busy) return;
    const goal = { ...goalDraft, id: goalDraft.id || crypto.randomUUID(),
      title: goalDraft.title.trim(), success: goalDraft.success.trim() };
    save({ ...data.portfolio, goals: upsert(goals, goal, "id") }, () => setGoalDraft(null));
  }

  function saveReview(event) {
    event.preventDefault();
    if (!current || busy) return;
    const review = { ...reviewDraft, projectId: current.id, reviewedOn: reviewDate(),
      action: reviewDraft.action.trim(), note: reviewDraft.note.trim() };
    save({ ...data.portfolio, reviews: upsert(data.portfolio.reviews, review, "projectId") }, () => setEditing(""));
  }

  function exportReview(includeNotes) {
    const blob = new Blob([JSON.stringify(exportSnapshot(rows, goals, includeNotes), null, 2)], { type: "application/json" });
    const href = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = href;
    link.download = `am2r-portfolio-${reviewDate()}.json`;
    link.click();
    setTimeout(() => URL.revokeObjectURL(href), 1000);
  }

  return <main className="rp">
    <button className="rp-back" onClick={onBack}><ArrowLeft size={17} /> Nyx Home</button>
    <header className="rp-header">
      <div><p className="rp-label">aM²r · Research strategy</p><h1>Research Portfolio</h1>
        <p>Connect projects to long-term goals and decide where to focus next.</p></div>
      {data && <details className="rp-export">
        <summary><Download size={17} /> Export for review</summary>
        <p>Review the export before sharing it. It contains project titles and goal text.</p>
        <button type="button" onClick={() => exportReview(false)}>Export overview</button>
        <button type="button" onClick={() => exportReview(true)}>Include review notes</button>
      </details>}
    </header>
    {error && <p role="alert" className="rp-error">{error}</p>}
    {message && <p role="status" className="rp-status">{message}</p>}
    {!data && !error && <p role="status">Loading portfolio…</p>}
    {data && <>
      <section className="rp-split" aria-label="Portfolio review">
        <article><h2>Progress recorded</h2>
          <p><strong>{completed.length}</strong> completed projects · <strong>{withEvidence.length}</strong> with evidence linked</p>
          <p className="rp-muted">From the Project Dashboard. Check goal outcomes in the linked evidence.</p></article>
        <article><h2>Needs a decision</h2>
          <p><strong>{flagged.length}</strong> of {open.length} open projects have outstanding items</p>
          <ul>{flagged.slice(0, 3).map(row => <li key={row.id}><button disabled={busy} onClick={() => {
            setEditing(row.id); setReviewDraft({ ...emptyReview, ...row.review });
          }}>{row.title}</button><span>{row.issues[0]}</span></li>)}</ul>
          {!flagged.length && <p className="rp-muted">Open projects are checked for deadlines, ownership, goals, evidence and next actions.</p>}</article>
      </section>
      <section className="rp-goals">
        <div className="rp-section-title"><h2>Long-term goals</h2><button onClick={() => setGoalDraft(emptyGoal)} disabled={busy}><Plus size={15} /> Add goal</button></div>
        {!goals.length && !goalDraft && <p className="rp-muted">Add an approved goal and describe the evidence that would show it was achieved.</p>}
        {goalDraft && <form onSubmit={saveGoal} className="rp-form">
          <label>Goal<input required value={goalDraft.title} onChange={event => setGoalDraft({ ...goalDraft, title: event.target.value })} /></label>
          <label>Target date<input type="date" value={goalDraft.horizon} onChange={event => setGoalDraft({ ...goalDraft, horizon: event.target.value })} /></label>
          <label className="rp-full">Evidence of success<textarea rows={2} value={goalDraft.success} onChange={event => setGoalDraft({ ...goalDraft, success: event.target.value })} /></label>
          <div className="rp-actions rp-full"><button disabled={busy} type="submit">Save goal</button><button disabled={busy} type="button" onClick={() => setGoalDraft(null)}>Cancel</button></div>
        </form>}
        {goals.length > 0 && <div className="rp-goal-list">{goals.map(goal => {
          const linked = rows.filter(row => row.goalId === goal.id);
          return <article key={goal.id}><div><h3>{goal.title}</h3><p>{goal.success || "Define evidence of success."}</p>
            <small>{linked.length} linked · {linked.filter(row => row.status === "Completed").length} complete{goal.horizon ? ` · Target ${goal.horizon}` : ""}</small></div>
            <button onClick={() => setGoalDraft(goal)} disabled={busy}>Edit</button></article>;
        })}</div>}
      </section>
      <section className="rp-projects" id="portfolio-projects">
        <div className="rp-section-title"><h2>Project review</h2><span className="rp-muted">{rows.length} projects from Nyx</span></div>
        {current && <form ref={reviewForm} tabIndex={-1} onSubmit={saveReview} className="rp-form">
          <h3 className="rp-full">{current.title}</h3>
          <label>Primary goal<select value={reviewDraft.goalId} onChange={event => setReviewDraft({ ...reviewDraft, goalId: event.target.value })}>
            <option value="">Choose a goal</option>{goals.map(goal => <option key={goal.id} value={goal.id}>{goal.title}</option>)}
          </select></label>
          <label>Decision<select value={reviewDraft.decision} onChange={event => setReviewDraft({ ...reviewDraft, decision: event.target.value })}>
            <option value="">Pending decision</option>{DECISIONS.map(decision => <option key={decision}>{decision}</option>)}
          </select></label>
          <label>Next action<input value={reviewDraft.action} onChange={event => setReviewDraft({ ...reviewDraft, action: event.target.value })} /></label>
          <label>Action due<input type="date" value={reviewDraft.due} onChange={event => setReviewDraft({ ...reviewDraft, due: event.target.value })} /></label>
          <label className="rp-full">Decision rationale or evidence reference<textarea rows={2} value={reviewDraft.note} onChange={event => setReviewDraft({ ...reviewDraft, note: event.target.value })} /></label>
          <div className="rp-actions rp-full"><button disabled={busy} type="submit">Save review</button><button disabled={busy} type="button" onClick={() => setEditing("")}>Cancel</button></div>
        </form>}
        {rows.length ? <div className="rp-scroll"><table>
          <thead><tr><th>Project</th><th>Goal / decision</th><th>Progress evidence</th><th>Needs attention</th><th>Next action</th><th><span className="rp-sr">Edit review</span></th></tr></thead>
          <tbody>{rows.map(row => <tr key={row.id}>
            <td><strong>{row.title}</strong><small>{[row.number, row.owner, row.status].filter(Boolean).join(" · ")}</small></td>
            <td>{row.goalTitle || "Goal not linked"}<small>{row.review?.decision || "Decision pending"}</small></td>
            <td>{row.taskCount ? `${row.completedTasks}/${row.taskCount} tasks` : "No task counts"}<small>{row.evidence} evidence links</small></td>
            <td>{row.issues.length ? <ul>{row.issues.map(issue => <li key={issue}>{issue}</li>)}</ul> : "—"}</td>
            <td>{row.review?.action || "—"}{row.review?.due && <small>Due {row.review.due}</small>}</td>
            <td><button aria-label={`Review ${row.title}`} onClick={() => { setEditing(row.id); setReviewDraft({ ...emptyReview, ...row.review }); }} disabled={busy}>Review</button></td>
          </tr>)}</tbody>
        </table></div> : <p className="rp-muted">Add projects in the Project Dashboard to review them here.</p>}
      </section>
    </>}
  </main>;
}
