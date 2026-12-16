"""Streamlit workspace for BidReady tender reviews."""
import os
from datetime import date, datetime
from hashlib import sha256
from html import escape
from uuid import uuid4

import pandas as pd
import streamlit as st
import backend as b

TITLE = "BidReady"
st.set_page_config(page_title=TITLE, layout="wide", initial_sidebar_state="expanded")
st.markdown("""
<style>
.stApp, header[data-testid="stHeader"] {background:white;color:#182f49}
[data-testid="stSidebar"] {background:#f3f6fa;color:#182f49}
.block-container {max-width:1420px;padding-top:3.6rem;padding-bottom:5rem}
.block-container h1,.block-container h2,.block-container h3 {
 color:#112f53;line-height:1.23;margin:0;
}
.block-container h1 {font-size:clamp(2rem,4vw,2.6rem)!important;font-weight:750;letter-spacing:-.04em;
 padding:.15rem 0 .25rem!important}
.block-container h2 {font-size:1.58rem!important;font-weight:700;letter-spacing:-.025em;
 padding:1.3rem 0 .35rem!important}
.block-container h3 {font-size:1.15rem!important;font-weight:650;letter-spacing:-.01em;
 padding:.55rem 0 .2rem!important}
[data-testid="stSidebar"] h3 {color:#112f53;font-size:1.25rem!important;font-weight:700;
 line-height:1.25;padding:.15rem 0 .35rem!important}
button[kind="primary"] {background:#123e70;border-color:#123e70}
button[kind="primary"]:hover {background:#20558c;border-color:#20558c}
.subtitle {color:#536c85;margin-bottom:1rem}
[data-testid="stMetric"] {padding:15px;border:1px solid #dae3ec;border-radius:10px}
.results {overflow:auto;border:1px solid #dbe3ed;border-radius:9px;max-height:570px}
.results table {width:100%;font-size:13px;line-height:1.48;color:#20384f}
.results td,.results th {border:none;border-bottom:1px solid #e2e9ef;padding:13px 10px;
 vertical-align:top;min-width:100px;overflow-wrap:anywhere;text-align:left}
.results th {background:#f1f5fa;position:sticky;top:0;color:#294966}
.results td:nth-child(1),.results td:nth-child(4),.results td:nth-child(6){min-width:180px}
.results span {display:inline-block;border-radius:6px;padding:4px 8px;font-weight:600;white-space:nowrap}
.s0 {background:#dcf5e8;color:#116440}.s1 {background:#fff1bf;color:#785300}
.s2 {background:#ffe4e4;color:#a52929}

.profile-grid {display:grid;grid-template-columns:repeat(auto-fit,minmax(220px,1fr));gap:12px}
.profile-card {border:1px solid #dbe5ef;border-radius:12px;background:#f7faff;padding:18px}
.profile-card strong {display:block;color:#112f53;font-size:1.08rem}
.profile-card small,.profile-label {color:#476580;font-size:.85rem}
.profile-header {display:flex;align-items:center;gap:16px;margin:.3rem 0 1rem}
.profile-avatar {display:grid;place-items:center;width:70px;height:70px;flex:none;
 border-radius:50%;background:#e5effc;color:#174577;font-size:1.55rem;font-weight:700}
.profile-name {color:#112f53;font-size:1.55rem;font-weight:700}
</style>""", unsafe_allow_html=True)

def internal_profiles():
    st.header("Internal Qualifications")
    st.caption("ABC Securities • Simulated Data")
    team_tab, company_tab = st.tabs(["Team profiles", "Company qualifications"])
    with team_tab:
        member = st.pills("Choose a team member", [p["name"] for p in b.TEAM],
                          default=b.TEAM[0]["name"], key="team_member")
        if member is None:
            st.info("Select a team member to see their qualifications.")
        else:
            person = next(p for p in b.TEAM if p["name"] == member)
            avatar = escape(person["name"][:2].upper())
            st.html(f"""
                <div class="profile-header">
                    <div class="profile-avatar" aria-hidden="true">{avatar}</div>
                    <div><div class="profile-name">{escape(member)}</div>
                    <div class="profile-label">{escape(person["rank"])} · ABC Securities</div></div>
                </div>
            """)
            st.text(person["focus"])
            special = {True: "Recorded", False: "Not held", None: "Needs verification"}[person["special"]]
            projects = str(person["projects"]) if person["projects"] is not None else "Not updated"
            items = [("Total work experience", f'{person["years"]} years'),
                     ("Bond business experience", f'{person["bond_years"]} years'),
                     ("Bond projects", projects), ("Specialized bond execution", special)]
            st.html('<div class="profile-grid">' + "".join(
                f'<div class="profile-card"><small>{label}</small><strong>{value}</strong></div>'
                for label, value in items
            ) + '</div>')
            with st.container(border=True):
                st.subheader("Qualifications and credentials")
                st.dataframe(pd.DataFrame([
                    {"Credential": b.CERTIFICATE_NAMES[cert["name"]],
                     "Evidence check": "Verified (simulated)" if cert["verified"] else "Needs verification",
                     "Evidence record": cert["evidence"],
                     "Valid through": cert["valid_through"] or "Unconfirmed"}
                    for cert in person["credentials"]
                ]), hide_index=True, width="stretch")
                st.caption("The evidence check and credential validity are tracked separately.")
            with st.container(border=True):
                st.subheader("Bond experience by product")
                st.text("Business skills  ·  " + " · ".join(person["experience"]))
                st.dataframe(pd.DataFrame([
                    {"Bond product": work["product"],
                     "Projects": str(work["count"]) if work["count"] is not None else "Not updated",
                     "Projects led": work["led"],
                     "Role": work["role"], "Responsibilities": work["responsibilities"]}
                    for work in person["bond_experience"]
                ]), hide_index=True, width="stretch")
                st.caption("Corporate bonds = 公司债 · Enterprise bonds = 企业债 · MTN and CP = 中期票据及短期融资券")
                if person["projects"] is None:
                    st.caption("Project counts are incomplete. Listed responsibilities describe recorded experience.")
    with company_tab:
        columns = st.columns(3)
        columns[0].metric("Credit rating", b.COMPANY["Credit rating"])
        columns[1].metric("Bond deals · last 3 years", b.COMPANY["Bond deals (3 years)"])
        columns[2].metric("Bond underwriting · last 3 years",
                          f'CNY {b.COMPANY["Bond volume (3 years, CNY)"] / 10**9:g}B')
        st.dataframe(pd.DataFrame([
            {"Company field": k, "Value": "Unverified" if v is None else
             "Yes" if v is True else "No" if v is False else f"{v:,}" if type(v) is int else str(v)}
            for k, v in b.COMPANY.items()
        ]), hide_index=True, width="stretch")
        st.subheader("Historical tender reference")
        st.caption("Yancheng bond underwriting case • Simulated Data")
        st.dataframe(pd.DataFrame([{"Year": year, "Simulated CSRC classification": grade}
                                   for year, grade in b.CSRC_RESULTS.items()]),
                     hide_index=True, width="stretch")
        coverage = b.CASE_CLEARANCE
        st.caption(f'Historical compliance coverage · {coverage["from"]} to {coverage["through"]}')
        st.dataframe(pd.DataFrame([{"Compliance record": label, "Recorded count": coverage[field]}
                                   for field, label in b.COMPLIANCE_FIELDS.items()]),
                     hide_index=True, width="stretch")


def local_time(value):
    return datetime.fromisoformat(value).astimezone().strftime("%Y-%m-%d %H:%M")


def timeline_controls(entry, key_prefix):
    plan = entry.get("plan") or {}
    deadline = plan.get("deadline")
    official_date = date.fromisoformat(deadline["date"]) if deadline else None
    st.subheader("Staffing and bid timeline")
    if deadline:
        when = " ".join(value for value in (deadline["date"], deadline["time"], deadline["zone"]) if value)
        st.text(f'Official submission cutoff  /  {when}  ·  {deadline["source"]}')
        with st.expander("View deadline source"):
            st.text(deadline["quote"])
    elif plan.get("conflicts"):
        st.warning("The document contains conflicting submission cutoffs. Confirm the latest notice before scheduling.")
        for item in plan["conflicts"]:
            st.text(f'{item["source"]}  /  {item["quote"]}')
    else:
        st.caption("No dated submission clause is recorded. Set a planning date to build a timeline.")
    if plan:
        if "assignments" not in plan:
            if st.button("Update staffing recommendation", key=key_prefix + "_refresh_staffing"):
                updated = dict(plan, **b.staffing_plan(plan.get("products", []), entry["rows"]))
                b.save_staffing_plan(entry["id"], updated)
                st.rerun()
        label = "Provisional lead" if plan.get("lead") and plan.get("review_needed") else "Suggested lead"
        staff = plan.get("assignments") or {}
        lead_col, backup_col = st.columns(2)
        lead_col.metric(label, plan.get("lead") or "Unassigned")
        if plan.get("rationale"):
            lead_col.caption(plan["rationale"])
        backup = plan.get("backup")
        backup_col.metric("Backup lead", backup["name"] if backup else "Unassigned")
        if backup:
            backup_col.caption(backup["rationale"] + (" · Needs verification" if backup["pending"] else ""))
        if staff:
            st.dataframe(pd.DataFrame([
                {"Workstream": text, "Suggested owner": staff.get(role) or "Unassigned"}
                for role, text in (("execution", "Execution"), ("diligence", "Due diligence"),
                                   ("support", "Research support"), ("review", "Independent review"))
            ]), hide_index=True, width="stretch")
        if plan.get("review_needed"):
            st.caption("Confirm the lead’s qualification evidence and availability before assigning the role.")
    target = st.date_input("Planning target", value=official_date, min_value=date(2000, 1, 1),
                           max_value=date(2100, 12, 31), key=key_prefix + "_plan_target")
    if target is None:
        return
    st.caption("The schedule counts back on weekdays. Confirm public holidays, staff availability and sign-off capacity.")
    if target != official_date:
        st.caption("This custom planning target does not change the official submission cutoff.")
    proposed = b.planned_timeline(plan, target, entry["rows"])
    if target >= date.today() and date.fromisoformat(proposed[0]["due_date"]) < date.today():
        st.warning("The available lead time is shorter than the suggested schedule. Review the earliest tasks first.")
    with st.expander("Preview proposed timeline", expanded=True):
        st.dataframe(pd.DataFrame([
            {"Due": t["due_date"], "Priority": t["priority"], "Task": t["title"],
             "Suggested owner": t["owner"] or "Unassigned"}
            for t in proposed
        ]), hide_index=True, width="stretch")
    if st.button("Apply timeline to To-do List", type="primary", key=key_prefix + "_apply_timeline"):
        count = b.add_planned_tasks(entry["id"], proposed, fill_schedule=True)
        st.session_state[key_prefix + "_task_message"] = f"{count} tasks added or scheduled. Existing dates and owners were kept."
        st.rerun()


def task_planner(entry, key_prefix):
    st.header("To-do List")
    if "created_at" not in entry:
        st.caption("Tasks become available once the analysis is saved to History.")
        return []
    entry_id = entry["id"]
    try:
        timeline_controls(entry, key_prefix)
        tasks = b.list_tasks(entry_id)
    except b.ReviewError as err:
        st.error(str(err))
        return []

    today = date.today().isoformat()
    active = [task for task in tasks if task["status"] != "Done"]
    overdue = sum(task["due_date"] is not None and task["due_date"] < today for task in active)
    due_today = sum(task["due_date"] == today for task in active)
    for col, label, value in zip(st.columns(4), ("Open", "Due today", "Overdue", "Done"),
                                 (len(active), due_today, overdue, len(tasks) - len(active))):
        col.metric(label, value)

    linked = {task["requirement_id"] for task in tasks}
    suggestions = [row for row in entry["rows"] if b.status(row) != b.MATCH
                   and row["requirement_id"] not in linked]
    if st.button(f"Add review follow-ups ({len(suggestions)})", disabled=not suggestions,
                 key=key_prefix + "_add_followups"):
        try:
            count = b.add_followup_tasks(entry_id, suggestions)
            st.session_state[key_prefix + "_task_message"] = f"{count} follow-up task(s) added."
            st.rerun()
        except b.ReviewError as err:
            st.error(str(err))
    message = st.session_state.pop(key_prefix + "_task_message", None)
    if message:
        st.success(message)

    if tasks:
        view = st.radio("Show tasks", ["Open", "All", "Done"], horizontal=True,
                        key=key_prefix + "_task_view")
        shown = tasks if view == "All" else [t for t in tasks if (t["status"] == "Done") == (view == "Done")]
        if shown:
            st.dataframe(pd.DataFrame([
                {"Task": t["title"], "Requirement": t["requirement_id"]
                 if t["requirement_id"] and not t["requirement_id"].startswith("@") else "—",
                 "Owner": t["owner"] or "Unassigned", "Due": t["due_date"] or "Unscheduled",
                 "Priority": t["priority"], "Status": t["status"],
                 "Timing": ("Overdue" if t["due_date"] < today else "Due today" if t["due_date"] == today else "")
                 if t["due_date"] and t["status"] != "Done" else ""}
                for t in shown
            ]), hide_index=True, width="stretch")
        else:
            st.caption("No tasks in this view.")
    else:
        st.caption("Add a review follow-up or create your own task.")

    by_id = {task["id"]: task for task in tasks}
    with st.expander("Add or edit a task", expanded=not tasks):
        selected = st.selectbox("Task to edit", [None, *by_id],
                                format_func=lambda value: (
                                    f'{by_id[value]["title"]} · {value[:6]}' if value else "New task"),
                                key=key_prefix + "_edit_task")
        task = by_id.get(selected, {})
        with st.form(key_prefix + "_task_" + (selected or "new"), clear_on_submit=selected is None):
            title = st.text_input("Task title", value=task.get("title", ""))
            owner_col, date_col = st.columns(2)
            owner = owner_col.text_input("Owner", value=task.get("owner", ""),
                                         placeholder="Name or business team")
            due = date_col.date_input("Due date",
                                      value=date.fromisoformat(task["due_date"]) if task.get("due_date") else None,
                                      min_value=date(2000, 1, 1), max_value=date(2100, 12, 31))
            priority_col, status_col = st.columns(2)
            priority = priority_col.selectbox("Priority", b.TASK_PRIORITIES,
                                             index=b.TASK_PRIORITIES.index(task.get("priority", "Normal")))
            task_status = status_col.selectbox("Task status", b.TASK_STATUSES,
                                                index=b.TASK_STATUSES.index(task.get("status", "To do")))
            if st.form_submit_button("Save task", type="primary"):
                try:
                    b.save_task(entry_id, title, owner, due, priority, task_status, selected)
                    st.session_state[key_prefix + "_task_message"] = "Task saved."
                    st.rerun()
                except b.ReviewError as err:
                    st.warning(str(err))
    return tasks


state = st.session_state
entry = None
with st.sidebar:
    st.subheader(TITLE)
    page = st.radio("Navigation", ["Tender Analysis", "Internal Qualifications", "History"])
    if page == "History":
        st.caption("Saved on this computer")
        removed = state.pop("history_delete_message", None)
        if removed:
            st.success(removed)
        try:
            entries = {item["id"]: item for item in b.list_analyses()}
            if state.get("history_selection") not in entries:
                state.pop("history_selection", None)
            if entries:
                selected = st.selectbox(
                    "Saved analyses", list(entries), key="history_selection",
                    format_func=lambda entry_id: (
                        f'{local_time(entries[entry_id]["created_at"])} · {entries[entry_id]["filename"]}'
                        f' · {entry_id[:6]}'
                    ),
                )
                entry = b.load_analysis(selected)
                if state.get("delete_analysis_id") != selected:
                    state.pop("delete_analysis_id", None)
                if st.button("Delete selected analysis", icon=":material/delete_outline:",
                             key="request_analysis_delete"):
                    state.delete_analysis_id = selected
                if state.get("delete_analysis_id") == selected:
                    st.warning("This permanently removes the analysis, review notes, timeline and tasks.")
                    st.text(entry["filename"])
                    confirm, cancel = st.columns(2)
                    if cancel.button("Cancel", key="cancel_analysis_delete"):
                        state.pop("delete_analysis_id", None)
                        st.rerun()
                    if confirm.button("Confirm delete", type="primary", key="confirm_analysis_delete"):
                        deleted = b.delete_analysis(selected)
                        if state.get("result") and state.result[1]["id"] == selected:
                            state.pop("result")
                        state.pop("delete_analysis_id", None)
                        state.history_delete_message = (
                            "Analysis deleted." if deleted else "This analysis was already removed."
                        )
                        st.rerun()
            else:
                state.pop("delete_analysis_id", None)
                st.caption("Completed analyses will appear here.")
        except b.ReviewError as err:
            st.error(str(err))
    else:
        state.pop("delete_analysis_id", None)
    st.divider()
    with st.expander("Model settings", expanded=page == "Tender Analysis"):
        st.caption(b.BASE)
        st.caption("Extraction v4 · verified references and coverage review")
        key = st.text_input("API key", type="password",
                            placeholder="Use environment key" if os.getenv("LLM_API_KEY") else "Enter a subscription key").strip() or os.getenv("LLM_API_KEY", "")
        if st.button("List available models", icon=":material/refresh:"):
            try:
                state.available = b.models(key)
            except b.ReviewError as err:
                st.error(str(err))
        if state.get("available"):
            st.text("\n".join(state.available))
        model = st.text_input("Chat model", os.getenv("LLM_MODEL", "gpt-4.1-mini")).strip()
        embedding = st.text_input("Embedding model", os.getenv("EMBEDDING_MODEL", "text-embedding-3-small")).strip()
    st.caption("Use public or synthetic tenders only. Analysis sends extracted text and simulated experience data to the configured API. Local history includes extracted quotes and review notes.")

st.title(TITLE)
if page == "Internal Qualifications":
    internal_profiles()
    st.stop()
if page == "History":
    st.header("Analysis History")
    if entry is None:
        st.info("Completed tender analyses will be available here.")
        st.stop()
    st.text(f'{entry["filename"]}  ·  {local_time(entry["created_at"])}')
else:
    st.markdown('<div class="subtitle">Automated Requirement Extraction &amp; Qualification Matching</div>', unsafe_allow_html=True)
    st.header("Tender Document Upload")
    with st.container(border=True):
        upload = st.file_uploader("Searchable PDF or DOCX • 20 MB maximum • Do not upload sensitive information",
                                  type=["pdf", "docx"])
        if upload:
            identity = (upload.name, sha256(upload.getvalue()).hexdigest())
            if identity != state.get("last_upload"):
                state.sample = False
            state.last_upload = identity
        else:
            state.last_upload = None
        left, mid, right = st.columns([1, 1, 1.4])
        if left.button("Load Sample Tender", icon=":material/description:", width="stretch"):
            state.sample = True
        if upload and state.get("sample") and right.button("Use uploaded file"):
            state.sample = False
        sample = state.get("sample", False)
        source = "sample" if sample else state.last_upload
        filename = "Harbor Transit • Simulated Data" if sample else upload.name if upload else ""
        if source:
            st.text("Selected document  /  " + filename)
        if sample:
            with st.expander("View sample tender"):
                st.text(b.SAMPLE)
        run = mid.button("Run Analysis", type="primary", disabled=not source, width="stretch", icon=":material/play_arrow:")
        plan_only = right.button("Plan from document", disabled=not source, width="stretch")
        if plan_only:
            try:
                parts = b.SAMPLE_DOC if sample else b.parse(filename, upload.getvalue())
                previous = state.get("result")
                if previous and previous[0] == source and previous[1].get("plan"):
                    st.info("The current document already has a timeline below.")
                else:
                    draft = b.save_analysis(filename, filename, [], b.tender_plan(parts, []))
                    state.result = (source, draft)
            except b.ReviewError as err:
                st.error(str(err))
        if run:
            try:
                with st.status("Reading tender…") as progress:
                    parts = b.SAMPLE_DOC if sample else b.parse(filename, upload.getvalue())
                    title, rows = b.analyze(parts, key, model, embedding, lambda label: progress.update(label=label))
                    plan = b.tender_plan(parts, rows)
                    draft = dict(id=uuid4().hex, title=title, filename=filename, rows=rows, plan=plan)
                    try:
                        previous = state.get("result")
                        if previous and previous[0] == source and not previous[1]["rows"]:
                            draft = b.complete_planned_analysis(previous[1]["id"], title, rows, plan)
                        else:
                            draft = b.save_analysis(title, filename, rows, plan)
                    except b.ReviewError as err:
                        st.warning(f"{err} This result is available in the current session.")
                    state.result = (source, draft)
                    progress.update(label="Review ready", state="complete")
            except b.ReviewError as err:
                st.error(f"{err} (Extraction v4)")
                if state.get("result") and state.result[0] == source:
                    st.warning("The previous successful analysis is still shown below.")

    if state.get("result") and state.result[0] == source:
        entry = state.result[1]
        if "created_at" in entry:
            try:
                entry = b.load_analysis(entry["id"])
            except b.ReviewError as err:
                st.warning(str(err))

if entry is not None and not entry["rows"]:
    task_planner(entry, page + entry["id"])
    st.info("Planning draft. Run Analysis on the tender to add the qualification review and report downloads.")
    st.stop()

st.header("Qualification Analysis")
ready = entry is not None
if ready:
    title, filename, rows = entry["title"], entry["filename"], entry["rows"]
    uid = page + entry["id"]
    st.text(title)
else:
    rows = []
counts = [len(rows)] + [sum(b.status(r)==s for r in rows) for s in b.STATUSES]
for col, label, count in zip(st.columns(4), ["Total Requirements", "Matched", "Needs Verification", "Gaps Identified"], counts):
    col.metric(label, count if ready else "—")
if not ready:
    st.caption("Select a document and run analysis to see requirements, evidence and source references.")
    st.header("To-do List")
    st.caption("Save an analysis to plan and track follow-up work.")
    st.header("Review & Download")
    st.caption("Manual review and report downloads become available after analysis.")
    st.stop()

st.subheader("Mandatory Requirements Summary")
st.info(b.summary(rows) + "　•　Decision support only. Check for omitted or linked clauses before bidding.")
coverage = [r["source_location"] for r in rows if r["category"] == b.COVERAGE_CATEGORY and b.status(r) != b.MATCH]
if coverage:
    st.warning("Partial extraction. Review these areas against the original tender: " + ", ".join(coverage))
c1, c2 = st.columns(2)
status_filter = c1.selectbox("Status", ["All statuses", *b.STATUSES])
type_filter = c2.selectbox("Requirement type", ["All types", *b.TYPES])
visible = [r for r in rows if status_filter in ("All statuses", b.status(r))
           and type_filter in ("All types", r["requirement_type"])]
headers = ["Requirement", "Category", "Mandatory / Scoring", "Internal Evidence", "Status", "Recommended Action", "Source Reference"]
table = "<div class='results'><table><thead><tr>" + "".join(f"<th>{h}</th>" for h in headers) + "</tr></thead><tbody>"
for r in visible:
    values = [r["requirement_id"] + " · " + r["requirement_description"], r["category"],
              r["requirement_type"], r["evidence"], b.status(r), b.next_action(r), r["source_location"]]
    cells = [escape(v) for v in values]
    cells[4] = f'<span class="s{b.STATUSES.index(cells[4])}">{cells[4]}</span>'
    table += "<tr>" + "".join(f"<td>{v}</td>" for v in cells) + "</tr>"
if visible:
    st.html(table + "</tbody></table></div>")
else:
    st.caption("No requirements match these filters.")

tasks = task_planner(entry, uid)
st.header("Review & Download")
st.caption("Table filters do not affect review or downloads. Saved edits appear in History.")
with st.container(border=True):
    selection = st.selectbox("Inspect source and record a review", range(len(rows)),
        format_func=lambda i: rows[i]["requirement_id"] + " · " + rows[i]["requirement_description"], key=uid)
    row = rows[selection]
    st.text(row["source_location"] + "  /  " + (row["source_text"] or "No verified source quote"))
    st.text("Original AI assessment  /  " + row["ai"] + "\n" + row["evidence"] + "\n" + row["action"])
    options = ["Not reviewed", *b.STATUSES]
    with st.form(uid + str(selection)):
        decision = st.selectbox("Human review", options, index=options.index(row["review"] or options[0]))
        note = st.text_area("Review notes and supporting evidence", value=row["notes"])
        if st.form_submit_button("Save review", type="primary"):
            if decision in b.STATUSES and decision != row["ai"] and not note.strip():
                st.warning("Document the evidence for a changed assessment.")
            else:
                review = "" if decision == options[0] else decision
                try:
                    if "created_at" in entry:
                        entry["rows"] = b.save_review(entry["id"], row["requirement_id"], review, note.strip())
                        if state.get("result") and state.result[1]["id"] == entry["id"]:
                            state.result = (state.result[0], entry)
                    else:
                        updated_rows = list(rows)
                        updated_rows[selection] = dict(row, review=review, notes=note.strip())
                        saved = b.save_analysis(title, filename, updated_rows, entry.get("plan"))
                        state.result = (state.result[0], saved)
                    st.rerun()
                except b.ReviewError as err:
                    st.error(str(err))
    st.caption("Saved assessment · " + (row["review"] or "Not reviewed"))
csv_data, markdown = b.reports(title, filename, rows)
pdf_column, csv_column, markdown_column = st.columns([1.3, 1, 1])
with pdf_column:
    try:
        pdf = b.pdf_report(title, filename, rows, entry.get("created_at"), tasks=tasks, plan=entry.get("plan"))
        st.download_button("Download PDF Report", pdf, "BidReady-Tender-Review.pdf",
                           "application/pdf", type="primary", icon=":material/picture_as_pdf:",
                           width="stretch", on_click="ignore")
    except (b.ReviewError, RuntimeError, ValueError):
        st.error("The PDF could not be generated. CSV and Markdown downloads are available.")
csv_column.download_button("Download CSV", csv_data, "tender-review.csv", "text/csv", width="stretch")
markdown_column.download_button("Download Markdown", markdown, "tender-review.md", "text/markdown", width="stretch")
