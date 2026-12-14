# import pandas as pd
# import streamlit as st
# from google import genai
# from google.genai import types
# from sklearn.linear_model import LogisticRegression
# from sklearn.metrics import accuracy_score, recall_score
# from sklearn.model_selection import train_test_split
# from sklearn.pipeline import make_pipeline
# from sklearn.preprocessing import StandardScaler

# MODEL = "gemini-3.5-flash-lite"  

# st.set_page_config(page_title="HR Analytics Chatbot", page_icon="📊")
# st.title("📊 HR Analytics Chatbot")


# @st.cache_data
# def analyse():
#     df = pd.read_csv("hr_data.csv")
#     y = (df["Attrition"] == "Yes").astype(int)

#     # Summary figures, calculated by pandas (not guessed by the AI)
#     facts = [f"Employees: {len(df)}", f"Overall attrition: {y.mean():.1%}"]
#     for col in ["Department", "JobRole", "OverTime", "Gender", "MaritalStatus"]:
#         rates = y.groupby(df[col]).mean().mul(100).round(1)
#         facts.append(f"Attrition % by {col}: {rates.to_dict()}")
#     for col in ["Age", "MonthlyIncome", "YearsAtCompany", "JobSatisfaction"]:
#         means = df[col].groupby(df["Attrition"]).mean().round(2)
#         facts.append(f"Average {col} by attrition: {means.to_dict()}")

#     # The model you train yourself: predicts attrition
#     X = pd.get_dummies(df.drop(columns=["Attrition", "EmployeeNumber"],
#                                errors="ignore"), drop_first=True)
#     X_train, X_test, y_train, y_test = train_test_split(
#         X, y, test_size=0.2, stratify=y, random_state=42)
#     model = make_pipeline(
#         StandardScaler(),
#         LogisticRegression(max_iter=2000, class_weight="balanced"))
#     model.fit(X_train, y_train)
#     pred = model.predict(X_test)
#     accuracy = accuracy_score(y_test, pred)
#     recall = recall_score(y_test, pred)

#     weights = pd.Series(model[-1].coef_[0], index=X.columns)
#     top = weights.sort_values(key=abs, ascending=False).head(8).round(2)
#     facts.append(f"Logistic regression test accuracy {accuracy:.1%}, "
#                  f"recall {recall:.1%}")
#     facts.append(f"Strongest factors (positive = more likely to leave, "
#                  f"association only): {top.to_dict()}")
#     return "\n".join(facts), accuracy, recall


# facts, accuracy, recall = analyse()
# st.sidebar.metric("Model accuracy", f"{accuracy:.1%}")
# st.sidebar.metric("Leavers correctly found (recall)", f"{recall:.1%}")

# instructions = f"""You are a helpful AI assistant with expertise in HR Analytics.
# Answer any question, on any topic, clearly and helpfully, using your general
# knowledge. Use the dataset summary below only when the question is about
# this dataset, its employees or the model. Don't mention IBM or the dataset
# otherwise. If a dataset figure isn't listed below, say so and don't invent it.
# If you're unsure or a question needs live information, say so.

# {facts}"""

# if "chat" not in st.session_state:
#     st.session_state.client = genai.Client(api_key=st.secrets["GEMINI_API_KEY"])
#     st.session_state.chat = st.session_state.client.chats.create(
#         model=MODEL,
#         config=types.GenerateContentConfig(system_instruction=instructions))
#     st.session_state.history = []

# for role, text in st.session_state.history:
#     st.chat_message(role).write(text)

# if question := st.chat_input("Ask an HR question"):
#     st.chat_message("user").write(question)
#     try:
#         answer = st.session_state.chat.send_message(question).text
#         st.session_state.history += [("user", question), ("assistant", answer)]
#         st.chat_message("assistant").write(answer)
#     except Exception as e:
#         st.error(f"Could not get an answer: {e}")

import csv
import re
import docx
import pandas as pd
import streamlit as st
from google import genai
from google.genai import types

MODEL = "gemini-3.5-flash-lite"

st.set_page_config(page_title="Performance Review Assistant", page_icon="🏦",
                   layout="wide")
st.markdown("""<style>
.stApp {background:#f3f6f9; color:#10243f}
.banner {background:#10243f; color:#fff; border-radius:20px; padding:26px 32px;
  display:flex; justify-content:space-between; flex-wrap:wrap; gap:12px;
  margin-bottom:14px}
.banner h2 {color:#fff; margin:0; padding:0}
.tag {background:#e0f3f0; color:#0d766e; border-radius:20px; padding:6px 14px;
  font-weight:700; height:fit-content}
[data-testid="stMetric"] {background:#fff; border:1px solid #e1e8ef;
  border-radius:14px; padding:14px}
.stButton button {border-radius:22px; border:1px solid #cfdbe6;
  background:#fff; color:#10243f; width:100%}
.stButton button:hover {border-color:#0d766e; color:#0d766e}
[data-testid="stChatMessage"] {background:#fff; border-radius:16px}
</style>
<div class="banner"><div><h2>🏦 Performance Review Assistant</h2>
Aarohan Commercial Bank Ltd. · HR Analytics Capstone · Group 05</div>
<div class="tag">Working prototype · FY2025-26</div></div>""",
            unsafe_allow_html=True)


@st.cache_data
def load_report():
    """Real figures: the dashboard CSV and the Word report."""
    with open("Aarohan_data.csv", encoding="cp1252") as f:
        rows = [[c for c in r if c] for r in csv.reader(f) if any(r)]

    def after(first):
        return next(i for i, r in enumerate(rows) if r[0] == first)

    cards = []
    for label in ["Employees in sample", "Self-assessment completion"]:
        i = after(label)
        cards += list(zip(rows[i], rows[i + 1]))
    i = after("Evidence band")
    bands = pd.DataFrame(rows[i + 1:i + 5], columns=rows[i])
    i = after("Department")
    depts = pd.DataFrame(rows[i + 1:i + 9], columns=rows[i])

    d = docx.Document("hra.docx")
    tables = []
    for t in d.tables:
        raw = pd.DataFrame([[c.text for c in r.cells] for r in t.rows])
        table = raw.iloc[1:].fillna("")
        table.columns = [f"{h} " + " " * n for n, h in
                         enumerate(raw.iloc[0].fillna(""))]
        tables.append(table)
    text = "\n".join(p.text for p in d.paragraphs if p.text.strip())
    text += "\n" + "\n".join(t.to_csv(index=False) for t in tables)
    text += "\n" + "\n".join(" | ".join(r) for r in rows)
    return cards, bands, depts, tables, text


@st.cache_data
def load():
    emp = pd.read_csv("employees.csv", encoding="utf-8-sig")
    kpi = pd.read_csv("kpi_data.csv", encoding="utf-8-sig")
    policy = pd.read_csv("policy.csv", encoding="utf-8-sig").fillna("")
    for t in (emp, kpi):
        for c in t.columns:
            if c.endswith("(%)") and c != "Weight (%)":
                t[c] = (t[c] * 100).round(1)
    kpi["Weighted Contribution"] = (kpi["Weighted Contribution"] * 100).round(1)
    return emp, kpi, policy


cards, bands, depts, tables, report = load_report()
emp, kpi, policy = load()

for half in (cards[:4], cards[4:]):
    for col, (label, value) in zip(st.columns(4), half):
        col.metric(label, value)


@st.dialog("Data table", width="large")
def show(title, table):
    st.subheader(title)
    st.dataframe(table, hide_index=True, width="stretch")


panels = {
    "Departments": depts,
    "All employees": emp,
    "All KPI records": kpi,
    "Appraisal policy": policy,
    "Achievement bands": bands,
    "KRA and KPI library": tables[0],
    "Evidence by department": tables[2],
    "Strongest KPIs": tables[3],
    "Weakest KPIs": tables[4],
    "Data limitations": tables[5],
}
st.markdown("#### Explore the data")
for n, (col, name) in enumerate(zip(st.columns(5) + st.columns(5), panels)):
    if col.button(name, key=f"panel{n}"):
        show(name, panels[name])

KPI_COLS = ["KRA", "KPI", "Direction", "Weight (%)", "Unit", "Target",
            "Actual", "Achievement (%)", "Weighted Contribution",
            "Evidence Source", "Evidence Ref", "Validation Status"]

with st.sidebar:
    st.header("Employee review")
    names = dict(zip(emp["Employee ID"], emp["Employee Name"]))
    chosen = st.selectbox("Employee", names,
                          format_func=lambda i: f"{i} · {names[i]}")
    person = emp[emp["Employee ID"] == chosen].iloc[0]
    st.write(f"{person['Designation']}, {person['Department']}")
    st.metric("Weighted KPI achievement",
              f"{person['Weighted KPI Achievement (%)']}%")
    st.metric("Goal completion", f"{person['Goal Completion (%)']}%")
    if st.button("Show KPIs and evidence"):
        show(f"{chosen} · {names[chosen]}",
             kpi[kpi["Employee ID"] == chosen][KPI_COLS])
    draft = st.button("Draft feedback")
    ask_qs = st.button("Manager review questions")


def context(question):
    """Attach only the records the question is about."""
    q = question.upper()
    ids = set(re.findall(r"ACB\d{3}", q))
    ids |= set(emp[emp["Employee Name"].str.upper().apply(
        lambda n: n in q)]["Employee ID"])
    parts = []
    if ids:
        parts.append(emp[emp["Employee ID"].isin(ids)].to_csv(index=False))
        parts.append(kpi[kpi["Employee ID"].isin(ids)].to_csv(index=False))
    for d in emp["Department"].unique():
        if re.search(rf"\b{d.upper()}\b", q):
            cols = ["Employee ID", "Employee Name",
                    "Weighted KPI Achievement (%)", "Goal Completion (%)",
                    "KPI Needing Discussion"]
            parts.append(emp[emp["Department"] == d][cols].to_csv(index=False))
            summary = kpi[kpi["Department"] == d].groupby(["KPI", "Unit"])[
                ["Target", "Actual", "Achievement (%)"]].mean().round(2)
            parts.append(f"{d} KPI averages:\n{summary.to_csv()}")
    if any(w in q for w in ["MISSING", "PENDING", "EVIDENCE", "FEEDBACK"]):
        bad = kpi[kpi["Validation Status"] != "Verified"]
        parts.append("Unverified evidence:\n" + bad[
            ["Employee ID", "KPI", "Validation Status"]].to_csv(index=False))
        for col in ["Manager Feedback Submitted", "Self-Assessment Submitted"]:
            who = emp[emp[col] == "No"]["Employee ID"]
            parts.append(f"{col} = No ({len(who)}): {', '.join(who)}")
    return "\n\n".join(parts) or "No specific records requested."


RULES = """You are a performance review assistant and also answer general
questions. For company figures use only the DATA supplied; never invent
numbers or evidence. Cite evidence_ref when discussing an employee and flag
unverified evidence. All records are synthetic. Percentages are already
scaled to 100. Feedback must be developmental, and a draft for the
manager to check. Do not decide ratings, pay or promotion."""

with open("guide.csv", encoding="utf-8-sig") as f:
    guide = f.read()

if "client" not in st.session_state:
    st.session_state.client = genai.Client(api_key=st.secrets["GEMINI_API_KEY"])
    st.session_state.chat = st.session_state.client.chats.create(
        model=MODEL,
        config=types.GenerateContentConfig(system_instruction=f"{RULES}\n\nREPORT:\n{report}\n\nPOLICY:\n{policy.to_csv(index=False)}"
                               f"\n\nDISCUSSION GUIDE:\n{guide}"))
    st.session_state.history = []

st.markdown("#### Ask about performance")
suggestions = [
    "What is the difference between a KRA and a KPI?",
    "How is target achievement calculated?",
    "What do the evidence bands mean?",
    "What should a manager discuss in a performance review?",
    "What human controls apply to AI feedback?",
]
picked = None
box = st.container(height=480, border=True)
with box:
    st.chat_message("assistant").write(
        "Hello! Ask me about departments, KPIs, evidence or an employee ID.")
    st.caption("New here? Try one of these HR questions:")
    for n, text in enumerate(suggestions):
        if st.button(text, key=f"ask{n}"):
            picked = text
    for role, message in st.session_state.history:
        st.chat_message(role).write(message)

question = st.chat_input("e.g. Draft feedback for ACB001") or picked
if draft:
    question = f"Draft developmental feedback for {chosen}"
if ask_qs:
    question = f"Write 5 manager review questions for {chosen}"

if question:
    with box:
        st.chat_message("user").write(question)
        try:
            with st.spinner("Thinking..."):
                answer = st.session_state.chat.send_message(
                    f"RECORDS:\n{context(question)}\n\n"
                    f"QUESTION: {question}").text
            st.session_state.history += [("user", question),
                                         ("assistant", answer)]
            st.chat_message("assistant").write(answer)
        except Exception as e:
            st.error(f"Could not get an answer: {e}")