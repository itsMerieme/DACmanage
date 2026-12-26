import re
import os
from pathlib import Path

import openpyxl
import pandas as pd
from functools import wraps
from flask import Flask, jsonify, redirect, render_template, request, send_file, session


BASE_DIR = Path(__file__).resolve().parent
DATA_FILE = BASE_DIR / "dac_records.csv"
DEFAULT_WORKBOOK = Path(r"G:\CUTTING\01-SYSTEM\47- DAC Sharing\K9 DAC SHARING.xlsx")

COLUMNS = [
    "DAC ID",
    "System release Date",
    "Implementation Date",
    "Project",
    "Fam",
    "Unico",
    "New Unico",
    "Leadcode",
    "NEW Leadcode",
    "Change type",
    "OLD",
    "NEW",
    "Simple",
    "Twist",
    "LP",
    "Tube",
    "Qty to be cut",
    "Comment",
    "Year",
    "Responsible",
    "Status",
]

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 25 * 1024 * 1024
app.secret_key = os.environ.get("DAC_SECRET_KEY", "dac-local-development-key")

USERS = {
    "admin": {"password": os.environ.get("DAC_ADMIN_PASSWORD", "admin"), "role": "admin"},
    "guest": {"password": os.environ.get("DAC_GUEST_PASSWORD", "guest"), "role": "guest"},
}


def clean(value):
    if value is None:
        return ""
    text = str(value).strip()
    return "" if text.lower() in ("nan", "none", "nat") else text


def assign_responsible(family, project="", current=""):
    if clean(current) in ("Fadwa", "Zakaria", "Merieme", "Youness"):
        return current
    family_value = clean(family).upper()
    project_value = clean(project).upper()
    if "X74" in family_value or "X74" in project_value or "R8" in family_value or "R8" in project_value:
        return "Youness"
    if any(token in family_value for token in ("PPL",)):
        return "Zakaria"
    if any(token in family_value for token in ("HAB", "MERIEME", "PDB", "SMALL")):
        if "PDB" in family_value:
            return "Merieme"
        return "Fadwa"
    if "K9" in project_value or "K9" in family_value:
        return "Merieme"
    return "Merieme"


def derive_status(release_value, implementation_value):
    if clean(implementation_value):
        return "Implemented"
    if clean(release_value):
        return "Scheduled"
    return "Pending"


def login_required(view):
    @wraps(view)
    def wrapped(*args, **kwargs):
        if not session.get("username"):
            return redirect("/login")
        return view(*args, **kwargs)
    return wrapped


def admin_required(view):
    @wraps(view)
    def wrapped(*args, **kwargs):
        if session.get("role") != "admin":
            return redirect("/")
        return view(*args, **kwargs)
    return wrapped


def extract_week(value):
    match = re.search(r"(?:WK)[\s\-_]*(\d{1,2})", clean(value), re.I)
    return int(match.group(1)) if match else 0


def extract_year(release_value, implementation_value):
    for value in (implementation_value, release_value):
        match = re.search(r"\b(20\d{2})\b", clean(value))
        if match:
            return match.group(1)
    return ""


def import_workbook(path):
    workbook = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        sheet = workbook["DAC"]
        header_row = next(
            sheet.iter_rows(min_row=1, max_row=1, values_only=True),
            (),
        )
        header_indexes = {
            clean(value).casefold(): index
            for index, value in enumerate(header_row)
            if clean(value)
        }
        required_headers = ("DAC ID", "Project", "Fam")
        missing_headers = [
            header for header in required_headers
            if header.casefold() not in header_indexes
        ]
        if missing_headers:
            raise ValueError(
                "The DAC sheet is missing required columns: "
                + ", ".join(missing_headers)
            )

        source_columns = COLUMNS[:19]
        last_column = max(header_indexes.values()) + 1
        records = []
        for source_row, row in enumerate(
            sheet.iter_rows(min_row=2, max_col=last_column, values_only=True),
            start=2,
        ):
            record = {
                column: clean(row[header_indexes[column.casefold()]])
                if column.casefold() in header_indexes
                else ""
                for column in source_columns
            }
            if not any(record.values()):
                continue
            record["Year"] = record["Year"] or extract_year(
                record["System release Date"],
                record["Implementation Date"],
            )
            record["Responsible"] = assign_responsible(
                record["Fam"],
                record["Project"],
            )
            record["Status"] = derive_status(
                record["System release Date"],
                record["Implementation Date"],
            )
            record["_Source_Row"] = source_row
            records.append(record)
    finally:
        workbook.close()
    return pd.DataFrame(records, columns=COLUMNS + ["_Source_Row"])


def load_records():
    if DATA_FILE.exists():
        df = pd.read_csv(DATA_FILE, dtype=str, keep_default_na=False)
        if "Responsible" not in df.columns or "Status" not in df.columns:
            if DEFAULT_WORKBOOK.exists():
                df = import_workbook(DEFAULT_WORKBOOK)
                save_records(df)
    elif DEFAULT_WORKBOOK.exists():
        df = import_workbook(DEFAULT_WORKBOOK)
        save_records(df)
    else:
        df = pd.DataFrame(columns=COLUMNS + ["_Source_Row"])

    for column in COLUMNS + ["_Source_Row"]:
        if column not in df.columns:
            df[column] = ""
    if "Fam" in df.columns:
        df["Responsible"] = df.apply(
            lambda row: assign_responsible(
                row["Fam"],
                row["Project"],
                "",
            ),
            axis=1,
        )
    if "System release Date" in df.columns and "Implementation Date" in df.columns:
        df["Status"] = df.apply(
            lambda row: derive_status(
                row["System release Date"],
                row["Implementation Date"],
            ),
            axis=1,
        )
    return df[COLUMNS + ["_Source_Row"]].fillna("")


def save_records(df):
    df.to_csv(DATA_FILE, index=False)


def dashboard_data(df):
    data = df.copy()
    data["Fam"] = data["Fam"].replace("", "Unknown")
    data["Year"] = data["Year"].replace("", "Unknown")
    data["Week"] = data.apply(
        lambda row: extract_week(row["Implementation Date"]) or extract_week(row["System release Date"]),
        axis=1,
    )

    family_counts = (
        data.groupby("Fam")
        .size()
        .reset_index(name="Count")
        .sort_values(["Count", "Fam"], ascending=[False, True])
        .head(12)
    )
    week_counts = (
        data[data["Week"] > 0]
        .groupby("Week")
        .size()
        .reset_index(name="Count")
        .sort_values("Week")
    )
    year_counts = (
        data[data["Year"] != "Unknown"]
        .groupby("Year")
        .size()
        .reset_index(name="Count")
        .sort_values("Year")
    )
    responsible_counts = (
        data.groupby("Responsible")
        .size()
        .reset_index(name="Count")
        .sort_values(["Count", "Responsible"], ascending=[False, True])
    )
    family_responsibility_rows = []
    ownership_groups = [
        ("PPL", lambda fam, project, responsible: "PPL" in fam.upper() and responsible == "Zakaria"),
        ("HAB", lambda fam, project, responsible: "HAB" in fam.upper() and responsible == "Fadwa"),
        ("PDB", lambda fam, project, responsible: "PDB" in fam.upper() and responsible == "Merieme"),
        (
            "Smalls",
            lambda fam, project, responsible:
                responsible == "Merieme"
                and "PDB" not in fam.upper(),
        ),
        (
            "X74 / R8",
            lambda fam, project, responsible:
                responsible == "Youness"
                and (
                    "X74" in fam.upper()
                    or "X74" in project.upper()
                    or "R8" in fam.upper()
                    or "R8" in project.upper()
                ),
        ),
    ]
    for label, matches in ownership_groups:
        count = sum(
            1
            for _, row in data.iterrows()
            if matches(
                clean(row["Fam"]),
                clean(row["Project"]),
                clean(row["Responsible"]),
            )
        )
        if count:
            responsible = {
                "PPL": "Zakaria",
                "HAB": "Fadwa",
                "PDB": "Merieme",
                "Smalls": "Merieme",
                "X74 / R8": "Youness",
            }[label]
            family_responsibility_rows.append(
                {"Fam": label, "Responsible": responsible, "Count": count}
            )
    family_responsibility = pd.DataFrame(
        family_responsibility_rows,
        columns=["Fam", "Responsible", "Count"],
    )
    status_counts = (
        data.groupby("Status")
        .size()
        .reset_index(name="Count")
    )
    return (
        data,
        family_counts,
        week_counts,
        year_counts,
        responsible_counts,
        family_responsibility,
        status_counts,
    )


@app.route("/login", methods=["GET", "POST"])
def login():
    error = ""
    if request.method == "POST":
        username = clean(request.form.get("username")).lower()
        password = request.form.get("password", "")
        user = USERS.get(username)
        if user and password == user["password"]:
            session["username"] = username
            session["role"] = user["role"]
            return redirect("/")
        error = "Invalid username or password."
    if session.get("username"):
        return redirect("/")
    return render_template("login.html", error=error)


@app.route("/logout")
def logout():
    session.clear()
    return redirect("/login")


@app.route("/")
@login_required
def index():
    df = load_records()
    (
        data,
        family_counts,
        week_counts,
        year_counts,
        responsible_counts,
        family_responsibility,
        status_counts,
    ) = dashboard_data(df)

    year_filter = request.args.get("year", "All")
    family_filter = request.args.get("family", "All")
    filtered = data.copy()
    if year_filter != "All":
        filtered = filtered[filtered["Year"] == year_filter]
    if family_filter != "All":
        filtered = filtered[filtered["Fam"] == family_filter]

    families = sorted(filtered["Fam"].dropna().unique(), key=str.casefold)
    years = sorted(
        [value for value in filtered["Year"].dropna().unique() if value != "Unknown"],
        key=str,
    )

    (
        _,
        family_counts,
        week_counts,
        year_counts,
        responsible_counts,
        family_responsibility,
        status_counts,
    ) = dashboard_data(filtered)
    family_chart = [
        {"label": row["Fam"], "value": int(row["Count"])}
        for _, row in family_counts.iterrows()
    ]
    week_chart = [
        {"label": f"W{int(row['Week'])}", "value": int(row["Count"])}
        for _, row in week_counts.iterrows()
    ]
    year_chart = [
        {"label": str(row["Year"]), "value": int(row["Count"])}
        for _, row in year_counts.iterrows()
    ]

    return render_template(
        "index.html",
        total=len(filtered),
        family_count=filtered["Fam"].nunique(),
        week_count=int(filtered.loc[filtered["Week"] > 0, "Week"].nunique()),
        year_count=len(years),
        families=families,
        years=sorted(data["Year"].dropna().unique().tolist(), key=str),
        family_filter=family_filter,
        year_filter=year_filter,
        family_chart=family_chart,
        week_chart=week_chart,
        year_chart=year_chart,
        responsible_chart=[
            {"label": row["Responsible"], "value": int(row["Count"])}
            for _, row in responsible_counts.iterrows()
        ],
        family_responsibility=[
            {
                "family": row["Fam"],
                "responsible": row["Responsible"],
                "count": int(row["Count"]),
            }
            for _, row in family_responsibility.iterrows()
        ],
        status_chart=[
            {"label": row["Status"], "value": int(row["Count"])}
            for _, row in status_counts.iterrows()
        ],
        status_summary={
            row["Status"]: int(row["Count"])
            for _, row in status_counts.iterrows()
        },
        records=filtered.head(100).to_dict("records"),
        columns=COLUMNS,
        role=session.get("role", "guest"),
        username=session.get("username", ""),
    )


@app.route("/manual", methods=["GET", "POST"])
@admin_required
def manual():
    df = load_records()
    message = None
    if request.method == "POST":
        if request.form.get("delete") == "1":
            dac_id = clean(request.form.get("_original_id"))
            df = df[df["DAC ID"].astype(str) != dac_id]
            save_records(df)
            return redirect("/manual")

        record = {column: clean(request.form.get(column)) for column in COLUMNS}
        record["Responsible"] = clean(request.form.get("Responsible")) or assign_responsible(
            record["Fam"],
            record["Project"],
        )
        record["Status"] = clean(request.form.get("Status")) or derive_status(
            record["System release Date"],
            record["Implementation Date"],
        )
        original_id = clean(request.form.get("_original_id"))
        if not record["DAC ID"]:
            message = ("error", "DAC ID is required.")
        elif not record["Fam"]:
            message = ("error", "Family is required.")
        else:
            if original_id:
                matches = df.index[df["DAC ID"].astype(str) == original_id]
                if len(matches):
                    for column in COLUMNS:
                        df.at[matches[0], column] = record[column]
            else:
                record["_Source_Row"] = ""
                df = pd.concat([df, pd.DataFrame([record])], ignore_index=True)
            save_records(df)
            return redirect("/manual")

    selected_id = request.args.get("id", "")
    selected = {}
    if selected_id:
        matches = df[df["DAC ID"].astype(str) == selected_id]
        if not matches.empty:
            selected = matches.iloc[0].to_dict()
    return render_template(
        "manual.html",
        columns=COLUMNS,
        records=df.to_dict("records"),
        selected=selected,
        selected_id=selected_id,
        message=message,
        responsible_options=["Fadwa", "Zakaria", "Merieme", "Youness"],
        username=session.get("username", ""),
    )


@app.route("/import", methods=["POST"])
@admin_required
def import_data():
    uploaded = request.files.get("file")
    if not uploaded or not uploaded.filename:
        return redirect("/#import")
    if not uploaded.filename.lower().endswith(".xlsx"):
        return jsonify({"error": "Please upload an Excel .xlsx file."}), 400

    temporary = BASE_DIR / "_uploaded_dac.xlsx"
    uploaded.save(temporary)
    try:
        df = import_workbook(temporary)
        if df.empty:
            return jsonify({"error": "No DAC records found in the DAC sheet."}), 400
        save_records(df)
    finally:
        temporary.unlink(missing_ok=True)
    return redirect("/")


@app.route("/export")
@admin_required
def export_data():
    df = load_records()
    export_file = BASE_DIR / "dac_export.xlsx"
    df[COLUMNS].to_excel(export_file, index=False, sheet_name="DAC")
    return send_file(export_file, as_attachment=True, download_name="DAC_export.xlsx")


@app.route("/delete/<dac_id>", methods=["POST"])
@admin_required
def delete_record(dac_id):
    df = load_records()
    df = df[df["DAC ID"].astype(str) != dac_id]
    save_records(df)
    return redirect("/")


if __name__ == "__main__":
    port = int(os.environ.get("PORT", "8501"))
    app.run(host="0.0.0.0", port=port, debug=False)
