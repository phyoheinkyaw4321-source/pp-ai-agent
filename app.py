import os
from io import BytesIO

import pandas as pd
import streamlit as st
from groq import Groq

st.set_page_config(page_title="P P - AI Employee", page_icon="🤖", layout="wide")
st.title("🤖 P P AI Employee")
st.caption("Safe Mode — Original files are never overwritten.")

DEPARTMENTS = [
    "General Assistant",
    "Excel Specialist",
    "Daily Report Officer",
    "Data Analyst",
    "Reporting Officer",
    "Office Assistant",
]

# Only these four columns are counted as Missing Data.
MISSING_FIELDS = [
    "LAN Engineer Name",
    "Car ID",
    "Task Status",
    "City",
]
EXEMPT_REPAY_STATUSES = {"engr leave", "route cancel", "re-assigned", "no need to go"}

FINDING_COLUMNS = [
    "Sheet",
    "Excel Row",
    "Task No",
    "Field",
    "Issue",
    "Repay Status (Context)",
    "Reason",
    "Recommended Action",
]


def find_column(df, wanted_name):
    """Find a column without depending on capitalization or extra spaces."""
    wanted = str(wanted_name).strip().casefold()
    return next(
        (col for col in df.columns if str(col).strip().casefold() == wanted),
        None,
    )


def is_missing(value):
    if pd.isna(value):
        return True
    return str(value).strip() == ""


def audit_excel(upload):
    """Audit workbook rows using the user's defined Missing Data rules."""
    upload.seek(0)
    book = pd.ExcelFile(upload)
    summary = []
    findings = []

    for sheet in book.sheet_names:
        df = pd.read_excel(book, sheet_name=sheet)
        task_col = find_column(df, "Task No")
        repay_col = find_column(df, "Repay Status")

        if task_col is None:
            summary.append({
                "Sheet": sheet,
                "Rows": len(df),
                "Task rows": 0,
                "Missing Engineer": 0,
                "Missing Car ID": 0,
                "Missing Task Status": 0,
                "Missing City": 0,
                "Notes": "Task No column not found; rows were not audited",
            })
            continue

        task_valid = (
            df[task_col].notna()
            & df[task_col].astype(str).str.strip().ne("")
        )
        issue_counts = {field: 0 for field in MISSING_FIELDS}

        for field in MISSING_FIELDS:
            field_col = find_column(df, field)
            if field_col is None:
                continue

            for ix in df.index:
                if not bool(task_valid.loc[ix]):
                    continue

                value = df.at[ix, field_col]
                field_is_missing = is_missing(value)
                if field == "Car ID" and not is_missing(value):
                    field_is_missing = str(value).strip().casefold() in {
                        "no car id fill", "missing car id"
                    }
                if not field_is_missing:
                    continue

                repay_status = ""
                if repay_col is not None:
                    repay_value = df.at[ix, repay_col]
                    if not is_missing(repay_value):
                        repay_status = str(repay_value).strip()

                # These Repay Status values exempt Engineer, Car ID and Task Status.
                # City is always checked, regardless of Repay Status.
                if (
                    field != "City"
                    and repay_status.casefold() in EXEMPT_REPAY_STATUSES
                ):
                    continue

                issue_counts[field] += 1

                if field == "LAN Engineer Name":
                    reason = "LAN Engineer Name is blank in a row with a Task No."
                    action = "Verify the correct Engineer Name with the responsible team."
                elif field == "Car ID":
                    reason = "Car ID is blank or marked No Car ID Fill in a row with a Task No."
                    action = "Verify the correct Car ID with the responsible team. Do not guess or auto-fill it."
                elif field == "Task Status":
                    reason = "Task Status is blank in a row with a Task No."
                    action = "Check the original task record and confirm the correct Task Status."
                else:
                    reason = "City is blank. City is required even for Engr Leave and Route Cancel rows."
                    action = "Verify the correct City with the responsible team."

                findings.append({
                    "Sheet": sheet,
                    "Excel Row": int(df.index.get_loc(ix)) + 2,
                    "Task No": df.at[ix, task_col],
                    "Field": field,
                    "Issue": "Unknown Task Status" if field == "Task Status" else "Missing Data",
                    "Repay Status (Context)": repay_status,
                    "Reason": reason,
                    "Recommended Action": action,
                })

        summary.append({
            "Sheet": sheet,
            "Rows": len(df),
            "Task rows": int(task_valid.sum()),
            "Missing Engineer": issue_counts["LAN Engineer Name"],
            "Missing Car ID": issue_counts["Car ID"],
            "Missing Task Status": issue_counts["Task Status"],
            "Missing City": issue_counts["City"],
            "Notes": (
                "Repay Status is context only; Engr Leave, Route Cancel, Re-Assigned and "
                "No Need To Go exempt Engineer Name, Car ID and Task Status; City is always checked; "
                "blank Task No rows and duplicate Task No are not errors."
            ),
        })

    return summary, findings



def audit_multiple_car_ids(upload):
    """Flag engineers assigned multiple distinct Car IDs within the same Region."""
    upload.seek(0)
    book = pd.ExcelFile(upload)
    sheets = []

    for sheet in book.sheet_names:
        df = pd.read_excel(book, sheet_name=sheet)
        engineer_col = find_column(df, "LAN Engineer Name")
        car_col = find_column(df, "Car ID")
        region_col = find_column(df, "Region")
        task_col = find_column(df, "Task No")

        if engineer_col is None or car_col is None:
            continue

        working = pd.DataFrame({
            "_sheet": sheet,
            "_excel_row": range(2, len(df) + 2),
            "_engineer": df[engineer_col].map(
                lambda v: "" if is_missing(v) else str(v).strip()
            ),
            "_car": df[car_col].map(
                lambda v: "" if is_missing(v) else str(v).strip()
            ),
            "_region": (
                df[region_col].map(
                    lambda v: "" if is_missing(v) else str(v).strip()
                ) if region_col is not None else ""
            ),
            "_task_no": (
                df[task_col].map(lambda v: "" if is_missing(v) else v)
                if task_col is not None else ""
            ),
        })
        sheets.append(working)

    if not sheets:
        return []

    all_rows = pd.concat(sheets, ignore_index=True)
    non_car_labels = {"no car", "no car id fill", "missing car id"}
    valid = all_rows[
        all_rows["_engineer"].ne("")
        & all_rows["_car"].ne("")
        & ~all_rows["_car"].str.casefold().isin(non_car_labels)
    ]

    findings = []
    for (region, engineer), group in valid.groupby(
        ["_region", "_engineer"], dropna=False, sort=False
    ):
        cars = sorted(set(group["_car"].tolist()), key=str.casefold)
        if len(cars) < 2:
            continue

        for _, row in group.iterrows():
            findings.append({
                "Sheet": row["_sheet"],
                "Region": region or "(Region blank)",
                "Engineer Name": engineer,
                "Car IDs": ", ".join(cars),
                "Excel Row": int(row["_excel_row"]),
                "Task No": row["_task_no"],
                "Issue": "Potential Error",
                "Recommended Action": "Verify the Engineer's correct Car ID; do not auto-correct.",
            })

    return findings


def build_excel_chat_lookup(upload):
    """Keep workbook rows available for grounded Engineer/Car ID chat lookups."""
    upload.seek(0)
    book = pd.ExcelFile(upload)
    records = []

    for sheet in book.sheet_names:
        df = pd.read_excel(book, sheet_name=sheet)
        engineer_col = find_column(df, "LAN Engineer Name")
        car_col = find_column(df, "Car ID")
        if engineer_col is None and car_col is None:
            continue
        region_col = find_column(df, "Region")
        task_col = find_column(df, "Task No")
        status_col = find_column(df, "Task Status")
        repay_col = find_column(df, "Repay Status")

        for ix, row in df.iterrows():
            engineer = row[engineer_col] if engineer_col is not None else ""
            car = row[car_col] if car_col is not None else ""
            if is_missing(engineer) and is_missing(car):
                continue
            records.append({
                "Sheet": sheet,
                "Excel Row": int(df.index.get_loc(ix)) + 2,
                "Region": "" if region_col is None or is_missing(row[region_col]) else str(row[region_col]).strip(),
                "Engineer Name": "" if is_missing(engineer) else str(engineer).strip(),
                "Car ID": "" if is_missing(car) else str(car).strip(),
                "Task No": "" if task_col is None or is_missing(row[task_col]) else str(row[task_col]).strip(),
                "Task Status": "" if status_col is None or is_missing(row[status_col]) else str(row[status_col]).strip(),
                "Repay Status": "" if repay_col is None or is_missing(row[repay_col]) else str(row[repay_col]).strip(),
            })
    return records


def find_excel_chat_context(prompt, records):
    """Return only workbook rows relevant to Engineer/Car ID terms in the question."""
    if not records:
        return "Chat အတွက် Excel workbook data မရှိသေးပါ။ Excel Specialist မှာ workbook တင်ပြီး စစ်ဆေးပါ။"

    q = str(prompt).casefold()
    matched_names = sorted({
        r["Engineer Name"] for r in records
        if r["Engineer Name"] and r["Engineer Name"].casefold() in q
    }, key=len, reverse=True)

    matched = []
    if matched_names:
        matched = [r for r in records if r["Engineer Name"] in matched_names]
    else:
        # Also support direct Car ID questions if the exact ID appears in the prompt.
        matched = [
            r for r in records
            if r["Car ID"] and r["Car ID"].casefold() in q
        ]

    if not matched:
        return (
            "Workbook ထဲက Engineer Name သို့မဟုတ် Car ID နဲ့ တိတိကျကျကိုက်ညီတဲ့ "
            "အချက်အလက်ကို မတွေ့ပါ။ မတွေ့တဲ့အချက်ကို မခန့်မှန်းပါနှင့်။"
        )

    return (
        "အသုံးပြုသူမေးခွန်းနှင့် ကိုက်ညီသော Workbook အချက်အလက်များ "
        "(Sheet | Excel Row | Region | Engineer Name | Car ID | Task No | Task Status | Repay Status):\n"
        + pd.DataFrame(matched).to_string(index=False)
    )


def audit_to_xlsx(summary, findings):
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        pd.DataFrame(summary).to_excel(
            writer, sheet_name="Audit Summary", index=False
        )
        pd.DataFrame(findings, columns=FINDING_COLUMNS).to_excel(
            writer, sheet_name="Missing Data", index=False
        )
    output.seek(0)
    return output



def car_id_audit_to_xlsx(findings):
    output = BytesIO()
    columns = [
        "Sheet", "Region", "Engineer Name", "Car IDs",
        "Excel Row", "Task No", "Issue", "Recommended Action",
    ]
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        pd.DataFrame(findings, columns=columns).to_excel(
            writer, sheet_name="Car ID Potential Errors", index=False
        )
    output.seek(0)
    return output


def audit_blank_column_headers(upload):
    """Return blank column headers found in row 1 of every worksheet."""
    from openpyxl import load_workbook

    upload.seek(0)
    workbook = load_workbook(upload, data_only=True, read_only=False)
    findings = []

    for ws in workbook.worksheets:
        # User confirmed that Row 1 is the header row for every sheet.
        header_row = 1
        for col_idx in range(1, ws.max_column + 1):
            header_cell = ws.cell(row=header_row, column=col_idx)
            value = header_cell.value

            if value is None or (isinstance(value, str) and value.strip() == ""):
                findings.append({
                    "Sheet": ws.title,
                    "Excel Column": header_cell.column_letter,
                    "Header Cell": header_cell.coordinate,
                    "Issue": "Blank Column Header",
                })

    workbook.close()
    return findings


def blank_header_audit_to_xlsx(findings):
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        pd.DataFrame(
            findings,
            columns=["Sheet", "Excel Column", "Header Cell", "Issue"],
        ).to_excel(writer, sheet_name="Blank Header Findings", index=False)

    output.seek(0)
    return output


def audit_missing_task_no(upload):
    """Find rows where Task Status is present but Task No is blank."""
    upload.seek(0)
    book = pd.ExcelFile(upload)
    findings = []

    for sheet in book.sheet_names:
        df = pd.read_excel(book, sheet_name=sheet)
        task_no_col = find_column(df, "Task No")
        task_status_col = find_column(df, "Task Status")

        # Both columns are required to apply the user's exact rule.
        if task_no_col is None or task_status_col is None:
            continue

        for ix in df.index:
            task_status = df.at[ix, task_status_col]
            task_no = df.at[ix, task_no_col]

            task_status_present = not is_missing(task_status)
            task_no_missing = is_missing(task_no)

            if task_status_present and task_no_missing:
                findings.append({
                    "Sheet": sheet,
                    "Excel Row": int(df.index.get_loc(ix)) + 2,
                    "Task No": "",
                    "Task Status": str(task_status).strip(),
                    "Issue": "Missing Task No",
                })

    return findings


def missing_task_no_audit_to_xlsx(findings):
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        pd.DataFrame(
            findings,
            columns=["Sheet", "Excel Row", "Task No", "Task Status", "Issue"],
        ).to_excel(writer, sheet_name="Missing Task No", index=False)

    output.seek(0)
    return output



api_key = st.secrets.get("GROQ_API_KEY", os.getenv("GROQ_API_KEY", ""))

with st.sidebar:
    st.header("P P Settings")
    department = st.selectbox("Department", DEPARTMENTS)
    model = st.selectbox(
        "Model",
        ["openai/gpt-oss-120b", "llama-3.3-70b-versatile"],
        index=0,
    )
    st.caption(
        "Safe Mode: review and export a corrected copy. "
        "Original files are not changed."
    )

# Keep the latest audit available to Chat during the current Streamlit session.
if "messages" not in st.session_state:
    st.session_state.messages = []
if "audit_summary" not in st.session_state:
    st.session_state.audit_summary = None
if "audit_findings" not in st.session_state:
    st.session_state.audit_findings = None
if "excel_chat_lookup" not in st.session_state:
    st.session_state.excel_chat_lookup = None
if "car_id_findings" not in st.session_state:
    st.session_state.car_id_findings = None


tab_chat, tab_excel = st.tabs(["💬 Chat", "📊 Excel Specialist"])

with tab_chat:
    chat_header, chat_spacer = st.columns([1, 5])
    with chat_header:
        if st.button("➕ New Chat", key="new_chat", use_container_width=True):
            # Start a fresh conversation. Keep the current Excel audit available
            # in this session so the user can ask about it in the new chat.
            st.session_state.messages = []
            st.rerun()

    st.caption("New Chat ကိုနှိပ်ပါက ယခင်မေးခွန်းနှင့် အဖြေများကို ရှင်းလင်းပြီး စကားဝိုင်းအသစ် စတင်ပါမည်။")

    for msg in st.session_state.messages:
        with st.chat_message(msg["role"]):
            st.markdown(msg["content"])

    prompt = st.chat_input("P P ကို အလုပ်တစ်ခုခိုင်းပါ...")
    if prompt:
        st.session_state.messages.append({"role": "user", "content": prompt})
        with st.chat_message("user"):
            st.markdown(prompt)

        answer = "API ချိတ်ဆက်မှုမရှိပါ။ GROQ_API_KEY ကို Streamlit Secrets တွင် ထည့်ပါ။"

        if api_key:
            try:
                client = Groq(api_key=api_key)

                audit_context = "လက်ရှိ Session တွင် Excel Audit ရလဒ် မရှိသေးပါ။"
                excel_lookup_context = find_excel_chat_context(
                    prompt, st.session_state.excel_chat_lookup or []
                )
                if st.session_state.audit_summary is not None:
                    summary_text = pd.DataFrame(
                        st.session_state.audit_summary
                    ).to_string(index=False)
                    findings_df = pd.DataFrame(
                        st.session_state.audit_findings or [],
                        columns=FINDING_COLUMNS,
                    )
                    findings_text = (
                        findings_df.head(100).to_string(index=False)
                        if not findings_df.empty
                        else "Missing Data findings မတွေ့ပါ။"
                    )
                    audit_context = (
                        "လက်ရှိ Session ၏ အမှန်တကယ် Excel Audit Summary:\n"
                        + summary_text
                        + "\n\nAudit Findings (ပထမ 100 ခုအထိ):\n"
                        + findings_text
                    )

                car_id_context = (
                    pd.DataFrame(st.session_state.car_id_findings or []).to_string(index=False)
                    if st.session_state.car_id_findings else "Car ID Potential Error မတွေ့ပါ (သို့) workbook မတင်ရသေးပါ။"
                )

                system_prompt = f"""You are P P, a careful AI employee.
Department: {department}
Answer in Burmese when appropriate.

ANSWER QUALITY RULES — follow strictly:
1. Give the direct answer first. Do not begin with greetings, filler, or a long introduction.
2. Be concise, specific, and organized. Use short headings and numbered steps or bullets
   when they improve clarity. Avoid repeating the same point.
3. Explain the reason only when it helps answer the question. Separate confirmed facts
   from assumptions or possibilities. Never present a guess as a fact.
4. If the user asks how something was checked, explain the actual checking steps in order.
5. For Excel findings, state the total first, then list important details in a consistent
   format: Sheet | Excel Row | Task No | Missing Field | Repay Status | Action.
6. If the available information is insufficient, say exactly what is missing and ask
   only one clear follow-up question. Do not invent details.
7. Match the user's question and requested scope. Do not add unrelated advice or features.
8. Prefer a short, useful answer. Give more detail only when the user asks for it or
   when the task genuinely requires it.

EXCEL AUDIT RULES — follow exactly:
1. Only LAN Engineer Name, Car ID, Task Status and City count as Missing Data.
2. Repay Status is NOT Missing Data. It is context only to explain the row.
3. If Repay Status is Engr Leave, Route Cancel, Re-Assigned or No Need To Go,
   do not count missing LAN Engineer Name, Car ID or Task Status as errors.
4. City must ALWAYS be checked, including Engr Leave and Route Cancel rows.
5. Rows with blank Task No are excluded from these Missing Data checks.
6. Duplicate Task No is intentionally not treated as an error.
7. Never guess or automatically fill a missing Car ID.
8. Explain the actual rule used, the finding, and the recommended action.
9. When actual audit results are present, use them. Mention Sheet, Excel Row,
   Task No, missing field and Repay Status context when available.
10. Clearly distinguish observed facts from possible explanations. Do not invent
    findings or claim a workbook was audited if no audit results are available.
11. Do not overwrite original files or take external actions without permission.
12. For Engineer Name and Car ID questions, use ONLY the matching workbook rows below.
    Report the Car ID values exactly as shown, mention Region/Sheet when available,
    and say when no matching record exists. Do not infer or invent a Car ID.
13. If the same Engineer has 2 or more distinct Car IDs in the same Region, identify it
    as Potential Error and list the Car IDs. Do not combine different Regions.

WORKBOOK LOOKUP DATA FOR THIS QUESTION:
{excel_lookup_context}

CURRENT AUDIT DATA:
{audit_context}
"""
                history = [{"role": "system", "content": system_prompt}]
                history += [
                    {"role": m["role"], "content": m["content"]}
                    for m in st.session_state.messages[-12:]
                ]

                response = client.chat.completions.create(
                    model=model,
                    messages=history,
                    temperature=0.1,
                )
                answer = response.choices[0].message.content
            except Exception as exc:
                answer = f"AI ချိတ်ဆက်မှု အမှား: {exc}"

        st.session_state.messages.append({"role": "assistant", "content": answer})
        with st.chat_message("assistant"):
            st.markdown(answer)


with tab_excel:
    st.subheader("Excel Audit — Safe Mode")
    st.write(
        "Workbook ထဲက Sheet များကို စစ်ဆေးပြီး Engineer Name, Car ID, "
        "Task Status နှင့် City Missing Data များကို စာရင်းထုတ်ပေးမည်။ "
        "Repay Status ကို အကြောင်းရင်းသိရန်သာ အသုံးပြုမည်။ မူရင်းဖိုင်ကို မပြင်ပါ။"
    )

    uploaded = st.file_uploader(
        "Excel Workbook တင်ပါ",
        type=["xlsx", "xlsm"],
        key="audit_file",
    )

    if uploaded is not None:
        try:
            summary, findings = audit_excel(uploaded)
            st.session_state.audit_summary = summary
            st.session_state.audit_findings = findings
            st.session_state.excel_chat_lookup = build_excel_chat_lookup(uploaded)
            car_id_findings = audit_multiple_car_ids(uploaded)
            st.session_state.car_id_findings = car_id_findings

            st.subheader("Excel Audit Summary")
            total_missing = len(findings)
            if total_missing:
                st.warning(f"Missing Data စုစုပေါင်း {total_missing} ခု တွေ့ရှိသည်။")
            else:
                st.success("Missing Data မတွေ့ပါ။")

            # Keep the per-sheet counts available, but show only the useful audit totals first.
            st.dataframe(
                pd.DataFrame(summary)[
                    ["Sheet", "Task rows", "Missing Engineer", "Missing Car ID",
                     "Missing Task Status", "Missing City"]
                ],
                use_container_width=True,
                hide_index=True,
            )

            if findings:
                st.subheader(f"Missing Data Findings — {total_missing} ခု")
                compact_findings = pd.DataFrame(findings, columns=FINDING_COLUMNS)[
                    ["Sheet", "Excel Row", "Task No", "Field",
                     "Repay Status (Context)", "Reason", "Recommended Action"]
                ]
                st.dataframe(compact_findings, use_container_width=True, hide_index=True)
            else:
                st.success("စစ်ဆေးထားသော Missing Data အမျိုးအစား ၄ မျိုးတွင် ပြဿနာမတွေ့ပါ။")

            st.divider()
            st.subheader("Car ID Potential Error")
            if car_id_findings:
                car_groups = {
                    (item["Region"], item["Engineer Name"])
                    for item in car_id_findings
                }
                st.warning(
                    f"Potential Error — Engineer {len(car_groups)} ယောက်တွင် "
                    f"Car ID မတူညီသော ၂ ခုနှင့်အထက် တွေ့ရှိသည်။"
                )
                st.dataframe(
                    pd.DataFrame(car_id_findings)[
                        ["Sheet", "Region", "Excel Row", "Engineer Name",
                         "Car IDs", "Task No", "Issue"]
                    ],
                    use_container_width=True,
                    hide_index=True,
                )
                st.download_button(
                    "📥 Car ID Potential Error Download",
                    data=car_id_audit_to_xlsx(car_id_findings),
                    file_name="PP_Car_ID_Potential_Errors.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key="download_car_id_potential_errors",
                )
            else:
                st.success("Region တူညီသော Engineer တစ်ယောက်တွင် Car ID အများအပြား မတွေ့ပါ။")

            st.download_button(
                "📥 Audit Report Excel Download",
                data=audit_to_xlsx(summary, findings),
                file_name="PP_Excel_Audit_Report.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
            st.info(
                "Excel Audit ရလဒ်ကို Chat မှာလည်း မေးမြန်းနိုင်ပါပြီ။ "
                "တူညီတဲ့ Session အတွင်း Audit လုပ်ပြီးနောက် Chat ကို အသုံးပြုပါ။"
            )

            # Separate Blank Column Header Audit; uses the same uploaded workbook.
            st.divider()
            st.subheader("Blank Header Findings")
            st.write(
                "Sheet အားလုံး၏ Row 1 မှာ Column Header အလွတ်ရှိ၊ မရှိ စစ်ဆေးပေးမည်။ "
                "Blank Header တွေ့ရှိပါက Sheet၊ Column နှင့် Cell ကို ဖော်ပြပေးမည်။"
            )

            blank_header_findings = audit_blank_column_headers(uploaded)

            if blank_header_findings:
                st.warning(f"Blank Column Header စုစုပေါင်း {len(blank_header_findings)} ခု တွေ့ရှိသည်။")
                st.dataframe(
                    pd.DataFrame(
                        blank_header_findings,
                        columns=["Sheet", "Excel Column", "Header Cell", "Issue"],
                    ),
                    use_container_width=True,
                    hide_index=True,
                )
                st.download_button(
                    "📥 Blank Header Findings Download",
                    data=blank_header_audit_to_xlsx(blank_header_findings),
                    file_name="PP_Blank_Header_Findings.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key="download_blank_header_findings",
                )
            else:
                st.success("Row 1 တွင် Blank Column Header မတွေ့ပါ။")

            # Missing Task No Audit — only rows with a nonblank Task Status qualify.
            st.divider()
            st.subheader("Missing Task No Audit")
            st.write(
                "Task Status ရှိပြီး Task No အလွတ်ဖြစ်နေသော Row များကိုသာ "
                "Missing Task No အဖြစ် စစ်ဆေးပေးမည်။ Task Status အလွတ် Row များကို "
                "ဤ Audit တွင် မထည့်ပါ။"
            )

            missing_task_no_findings = audit_missing_task_no(uploaded)

            if missing_task_no_findings:
                st.warning(f"Missing Task No စုစုပေါင်း {len(missing_task_no_findings)} ခု တွေ့ရှိသည်။")
                st.dataframe(
                    pd.DataFrame(
                        missing_task_no_findings,
                        columns=["Sheet", "Excel Row", "Task No", "Task Status", "Issue"],
                    ),
                    use_container_width=True,
                    hide_index=True,
                )
                st.download_button(
                    "📥 Missing Task No Audit Download",
                    data=missing_task_no_audit_to_xlsx(missing_task_no_findings),
                    file_name="PP_Missing_Task_No_Audit.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key="download_missing_task_no_audit",
                )
            else:
                st.success(
                    "Task Status ရှိပြီး Task No အလွတ်ဖြစ်နေသော Row မတွေ့ပါ။"
                )

        except Exception as exc:
            st.error(f"Excel ဖိုင်စစ်ဆေးရာတွင် အမှား: {exc}")
