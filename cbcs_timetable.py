import io
import os
import psycopg2
from psycopg2.extras import RealDictCursor
from flask import (
    Blueprint,
    flash,
    g,
    jsonify,
    redirect,
    render_template,
    request,
    send_file,
    url_for,
)
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from auth import _full_request_target, _wants_json_response, is_coordinator_logged_in

cbcs_bp = Blueprint("cbcs", __name__, url_prefix="/cbcs")

DAYS = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat"]
PERIODS = ["P1", "P2", "P3", "P4", "P5", "P6", "P7", "P8"]


def get_db():
    """Reuse the request-scoped PostgreSQL RealDictCursor connection from g._database."""
    db = getattr(g, "_database", None)
    if db is None:
        db_url = (
            os.environ.get("DATABASE_URL")
            or os.environ.get("POSTGRES_URL")
            or os.environ.get("NEON_DATABASE_URL")
        )
        if not db_url:
            raise RuntimeError("Missing DATABASE_URL in environment or .env.local")
        db = g._database = psycopg2.connect(db_url, cursor_factory=RealDictCursor)
    return db


def ensure_cbcs_schema(conn) -> None:
    """Create PostgreSQL tables & indexes for CBCS Timetable features if absent."""
    with conn.cursor() as cur:
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS cbcs_faculty_mappings (
                id SERIAL PRIMARY KEY,
                timetable TEXT NOT NULL,
                room_number TEXT NOT NULL DEFAULT '',
                subject TEXT NOT NULL,
                faculty TEXT NOT NULL,
                CONSTRAINT uq_cbcs_mapping_tt_sub_fac UNIQUE (timetable, subject, faculty)
            );
            """
        )
        cur.execute(
            """
            SELECT 1
            FROM information_schema.columns
            WHERE table_schema = 'public'
              AND table_name = 'cbcs_faculty_mappings'
              AND column_name = 'room_number';
            """
        )
        if not cur.fetchone():
            cur.execute(
                "ALTER TABLE cbcs_faculty_mappings ADD COLUMN IF NOT EXISTS room_number TEXT NOT NULL DEFAULT '';"
            )

        cur.execute(
            """
            CREATE INDEX IF NOT EXISTS idx_cbcs_mappings_tt_sub
                ON cbcs_faculty_mappings (timetable, subject);
            """
        )
        cur.execute(
            """
            CREATE INDEX IF NOT EXISTS idx_cbcs_mappings_faculty
                ON cbcs_faculty_mappings (faculty);
            """
        )
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS cbcs_master_grid (
                id SERIAL PRIMARY KEY,
                timetable TEXT NOT NULL,
                day TEXT NOT NULL,
                period TEXT NOT NULL,
                subject TEXT NOT NULL,
                CONSTRAINT uq_cbcs_grid_tt_day_period UNIQUE (timetable, day, period)
            );
            """
        )
        cur.execute(
            """
            CREATE INDEX IF NOT EXISTS idx_cbcs_grid_day_period
                ON cbcs_master_grid (day, period);
            """
        )
    conn.commit()


@cbcs_bp.before_request
def enforce_coordinator_login():
    """Gate every CBCS route, template, export, and API endpoint behind coordinator login."""
    if not is_coordinator_logged_in():
        next_target = _full_request_target()
        login_target = url_for("login", next=next_target)
        if _wants_json_response():
            return (
                jsonify(
                    {
                        "status": "error",
                        "error": "Coordinator authentication required.",
                        "login_url": login_target,
                    }
                ),
                401,
            )
        flash("Please log in as coordinator to access CBCS Timetable features.", "warning")
        return redirect(login_target)


def get_clashes_map(conn, day=None, period=None) -> dict:
    query = """
        SELECT g1.timetable AS tt1, g1.day, g1.period, m1.faculty,
               g2.timetable AS tt2, g2.subject AS sub2
        FROM cbcs_master_grid g1
        JOIN cbcs_faculty_mappings m1
          ON g1.timetable = m1.timetable AND g1.subject = m1.subject
        JOIN cbcs_master_grid g2
          ON g1.day = g2.day AND g1.period = g2.period AND g1.timetable <> g2.timetable
        JOIN cbcs_faculty_mappings m2
          ON g2.timetable = m2.timetable AND g2.subject = m2.subject AND m1.faculty = m2.faculty
    """
    params = []
    if day and period:
        query += " WHERE g1.day = %s AND g1.period = %s"
        params = [day, period]

    with conn.cursor() as cur:
        cur.execute(query, tuple(params))
        rows = cur.fetchall()

    clashes = {}
    for r in rows:
        key = f"{r['tt1']}|{r['day']}|{r['period']}"
        msg = f"{r['faculty']} (also in {r['tt2']} - {r['sub2']})"
        clashes.setdefault(key, []).append(msg)
    return clashes


def build_faculty_schedule(conn, faculty_name: str):
    schedule = {}
    total_hours = 0
    with conn.cursor() as cur:
        cur.execute(
            """
            SELECT g.day, g.period, g.timetable, g.subject,
                   COALESCE(m.room_number, '') AS room_number
            FROM cbcs_master_grid g
            JOIN cbcs_faculty_mappings m
              ON g.timetable = m.timetable AND g.subject = m.subject
            WHERE m.faculty = %s
            ORDER BY g.day, g.period
            """,
            (faculty_name,),
        )
        rows = cur.fetchall()

    for r in rows:
        key = f"{r['day']}|{r['period']}"
        schedule.setdefault(key, []).append(
            {
                "timetable": r["timetable"],
                "subject": r["subject"],
                "room_number": r["room_number"],
            }
        )
        total_hours += 1

    return schedule, total_hours


# --- 1. CBCS HOME PAGE (MENU & OVERVIEW) ---
@cbcs_bp.route("", methods=["GET"])
@cbcs_bp.route("/", methods=["GET"])
def home():
    conn = get_db()
    with conn.cursor() as cur:
        cur.execute("SELECT COUNT(DISTINCT timetable) AS cnt FROM cbcs_faculty_mappings;")
        tt_cnt = cur.fetchone()["cnt"]
        cur.execute("SELECT COUNT(DISTINCT faculty) AS cnt FROM cbcs_faculty_mappings;")
        fac_cnt = cur.fetchone()["cnt"]
        cur.execute("SELECT COUNT(*) AS cnt FROM cbcs_faculty_mappings;")
        map_cnt = cur.fetchone()["cnt"]

    stats = {
        "timetables": tt_cnt,
        "faculty": fac_cnt,
        "mappings": map_cnt,
        "clashes": len(get_clashes_map(conn)),
    }
    return render_template("cbcs/home.html", stats=stats, active="home")


# --- 2. FACULTY MAPPING + EXCEL TEMPLATE & BULK UPLOAD ---
@cbcs_bp.route("/mapping", methods=["GET"])
def mapping_page():
    conn = get_db()
    with conn.cursor() as cur:
        cur.execute(
            "SELECT * FROM cbcs_faculty_mappings ORDER BY timetable, subject, faculty;"
        )
        mappings = cur.fetchall()

        cur.execute(
            "SELECT DISTINCT timetable FROM cbcs_faculty_mappings ORDER BY timetable;"
        )
        timetables = [r["timetable"] for r in cur.fetchall()]

        cur.execute(
            "SELECT DISTINCT room_number FROM cbcs_faculty_mappings WHERE room_number <> '' ORDER BY room_number;"
        )
        rooms = [r["room_number"] for r in cur.fetchall()]

        cur.execute(
            "SELECT DISTINCT subject FROM cbcs_faculty_mappings ORDER BY subject;"
        )
        subjects = [r["subject"] for r in cur.fetchall()]

        cur.execute(
            "SELECT DISTINCT faculty FROM cbcs_faculty_mappings ORDER BY faculty;"
        )
        faculties = [r["faculty"] for r in cur.fetchall()]

    return render_template(
        "cbcs/mapping.html",
        mappings=mappings,
        timetables=timetables,
        rooms=rooms,
        subjects=subjects,
        faculties=faculties,
        active="mapping",
    )


@cbcs_bp.route("/mapping/add", methods=["POST"])
def add_mapping():
    timetable = request.form.get("timetable", "").strip()
    room_number = request.form.get("room_number", "").strip().upper()
    subject = request.form.get("subject", "").strip().upper()
    faculty = request.form.get("faculty", "").strip().upper()

    if timetable and subject and faculty:
        conn = get_db()
        try:
            with conn.cursor() as cur:
                cur.execute(
                    """
                    INSERT INTO cbcs_faculty_mappings (timetable, room_number, subject, faculty)
                    VALUES (%s, %s, %s, %s)
                    ON CONFLICT (timetable, subject, faculty)
                    DO UPDATE SET room_number = EXCLUDED.room_number;
                    """,
                    (timetable, room_number, subject, faculty),
                )
            conn.commit()
            flash(
                f"Saved mapping: {timetable} | Room: {room_number or '-'} | {subject} | {faculty}",
                "success",
            )
        except Exception as exc:
            conn.rollback()
            flash(f"Failed to save mapping: {exc}", "error")

    return redirect(url_for("cbcs.mapping_page"))


@cbcs_bp.route("/mapping/delete/<int:mapping_id>", methods=["POST"])
def delete_mapping(mapping_id: int):
    conn = get_db()
    try:
        with conn.cursor() as cur:
            cur.execute(
                "DELETE FROM cbcs_faculty_mappings WHERE id = %s;",
                (mapping_id,),
            )
        conn.commit()
        flash("Mapping deleted.", "info")
    except Exception as exc:
        conn.rollback()
        flash(f"Failed to delete mapping: {exc}", "error")

    return redirect(url_for("cbcs.mapping_page"))


@cbcs_bp.route("/mapping/clear-all", methods=["POST"])
def clear_semester():
    conn = get_db()
    try:
        with conn.cursor() as cur:
            cur.execute("DELETE FROM cbcs_faculty_mappings;")
            cur.execute("DELETE FROM cbcs_master_grid;")
        conn.commit()
        flash("All CBCS mappings and timetable slots cleared for the new semester.", "info")
    except Exception as exc:
        conn.rollback()
        flash(f"Failed to reset semester data: {exc}", "error")

    return redirect(url_for("cbcs.mapping_page"))


@cbcs_bp.route("/mapping/template", methods=["GET"])
def download_template():
    wb = Workbook()
    ws = wb.active
    ws.title = "Mapping"
    ws.append(["Timetable", "Room Number", "Subject", "Faculty"])
    ws.append(["T1-General", "Bill Gates 301", "DAE", "DR. CHANDRA SEKHAR KOLLI"])
    ws.append(["T2-General", "Ratan Tata 204", "ASE", "RAPAKA RAHUL"])

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return send_file(
        output,
        as_attachment=True,
        download_name="CBCS_Mapping_Template.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@cbcs_bp.route("/mapping/upload", methods=["POST"])
def upload_excel():
    file = request.files.get("excel_file")
    if not file or not file.filename or not file.filename.lower().endswith(".xlsx"):
        flash("Please upload a valid .xlsx Excel file.", "error")
        return redirect(url_for("cbcs.mapping_page"))

    conn = get_db()
    try:
        wb = load_workbook(file, data_only=True)
        ws = wb.active

        header_row = next(ws.iter_rows(min_row=1, max_row=1, values_only=True), ())
        normalized_headers = [str(c or "").strip().lower() for c in header_row]
        is_three_col = (
            len(normalized_headers) >= 3
            and "room" not in " ".join(normalized_headers[:4])
            and len([h for h in normalized_headers if h]) == 3
        )

        processed = 0
        with conn.cursor() as cur:
            for row in ws.iter_rows(min_row=2, values_only=True):
                if not row:
                    continue
                if is_three_col and len(row) >= 3:
                    tt = str(row[0] or "").strip()
                    room = ""
                    sub = str(row[1] or "").strip().upper()
                    fac = str(row[2] or "").strip().upper()
                elif len(row) >= 4:
                    tt = str(row[0] or "").strip()
                    room = str(row[1] or "").strip().upper()
                    sub = str(row[2] or "").strip().upper()
                    fac = str(row[3] or "").strip().upper()
                elif len(row) == 3:
                    tt = str(row[0] or "").strip()
                    room = ""
                    sub = str(row[1] or "").strip().upper()
                    fac = str(row[2] or "").strip().upper()
                else:
                    continue

                if tt and sub and fac:
                    cur.execute(
                        """
                        INSERT INTO cbcs_faculty_mappings (timetable, room_number, subject, faculty)
                        VALUES (%s, %s, %s, %s)
                        ON CONFLICT (timetable, subject, faculty)
                        DO UPDATE SET room_number = EXCLUDED.room_number;
                        """,
                        (tt, room, sub, fac),
                    )
                    processed += 1
        conn.commit()
        flash(f"Excel uploaded successfully! {processed} mappings imported/updated.", "success")
    except Exception as exc:
        conn.rollback()
        flash(f"Error reading Excel file: {exc}", "error")

    return redirect(url_for("cbcs.mapping_page"))


# --- 3. MASTER TIMETABLE GRID & REAL-TIME CLASH API ---
@cbcs_bp.route("/grid", methods=["GET"])
def grid_page():
    conn = get_db()
    with conn.cursor() as cur:
        cur.execute(
            "SELECT DISTINCT timetable FROM cbcs_faculty_mappings ORDER BY timetable;"
        )
        timetables = [r["timetable"] for r in cur.fetchall()]

        tt_subjects = {}
        for tt in timetables:
            cur.execute(
                "SELECT DISTINCT subject FROM cbcs_faculty_mappings WHERE timetable = %s ORDER BY subject;",
                (tt,),
            )
            tt_subjects[tt] = [s["subject"] for s in cur.fetchall()]

        grid_data = {}
        cur.execute("SELECT timetable, day, period, subject FROM cbcs_master_grid;")
        for r in cur.fetchall():
            grid_data[f"{r['timetable']}|{r['day']}|{r['period']}"] = r["subject"]

    initial_clashes = get_clashes_map(conn)

    return render_template(
        "cbcs/grid.html",
        timetables=timetables,
        days=DAYS,
        periods=PERIODS,
        tt_subjects=tt_subjects,
        grid_data=grid_data,
        initial_clashes=initial_clashes,
        active="grid",
    )


@cbcs_bp.route("/api/assign-slot", methods=["POST"])
def assign_slot():
    data = request.get_json(silent=True) or {}
    timetable = str(data.get("timetable", "")).strip()
    day = str(data.get("day", "")).strip()
    period = str(data.get("period", "")).strip()
    subject = str(data.get("subject", "")).strip().upper()

    if not timetable or day not in DAYS or period not in PERIODS:
        return jsonify({"status": "error", "error": "Invalid slot parameters."}), 400

    conn = get_db()
    try:
        with conn.cursor() as cur:
            if not subject:
                cur.execute(
                    "DELETE FROM cbcs_master_grid WHERE timetable = %s AND day = %s AND period = %s;",
                    (timetable, day, period),
                )
            else:
                cur.execute(
                    """
                    INSERT INTO cbcs_master_grid (timetable, day, period, subject)
                    VALUES (%s, %s, %s, %s)
                    ON CONFLICT (timetable, day, period)
                    DO UPDATE SET subject = EXCLUDED.subject;
                    """,
                    (timetable, day, period, subject),
                )
        conn.commit()
    except Exception as exc:
        conn.rollback()
        return jsonify({"status": "error", "error": str(exc)}), 500

    slot_clashes = get_clashes_map(conn, day, period)
    return jsonify({"status": "ok", "slot_clashes": slot_clashes})


@cbcs_bp.route("/grid/download", methods=["GET"])
def download_master_grid_excel():
    wb = Workbook()
    ws = wb.active
    ws.title = "Master Grid"

    header_font = Font(bold=True, size=10, color="FFFFFF")
    header_fill = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
    tt_font = Font(bold=True, size=10, color="0F172A")
    tt_fill = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
    day_font = Font(bold=True, size=10, color="334155")
    lunch_fill = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
    lunch_font = Font(bold=True, size=10, color="92400E")
    clash_fill = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
    clash_font = Font(bold=True, size=10, color="991B1B")

    thin_side = Side(style="thin", color="CBD5E1")
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    center_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left_align = Alignment(horizontal="left", vertical="center")

    headers = ["Timetable", "Day"] + PERIODS
    for col_idx, text in enumerate(headers, start=1):
        c = ws.cell(row=1, column=col_idx, value=text)
        c.font = header_font
        c.fill = header_fill
        c.alignment = center_align if col_idx > 2 else left_align
        c.border = cell_border
    ws.row_dimensions[1].height = 24

    current_row = 2
    conn = get_db()
    with conn.cursor() as cur:
        cur.execute(
            "SELECT DISTINCT timetable FROM cbcs_faculty_mappings ORDER BY timetable;"
        )
        timetables = [r["timetable"] for r in cur.fetchall()]

        cur.execute("SELECT timetable, day, period, subject FROM cbcs_master_grid;")
        grid_data = {
            f"{r['timetable']}|{r['day']}|{r['period']}": r["subject"]
            for r in cur.fetchall()
        }

    clashes_map = get_clashes_map(conn)

    for tt in timetables:
        for day in DAYS:
            tt_cell = ws.cell(row=current_row, column=1, value=tt)
            tt_cell.font = tt_font
            tt_cell.fill = tt_fill
            tt_cell.alignment = left_align
            tt_cell.border = cell_border

            day_cell = ws.cell(row=current_row, column=2, value=day)
            day_cell.font = day_font
            day_cell.fill = tt_fill
            day_cell.alignment = center_align
            day_cell.border = cell_border

            for p_offset, p in enumerate(PERIODS):
                col_idx = 3 + p_offset
                cell_key = f"{tt}|{day}|{p}"
                val = grid_data.get(cell_key, "")
                has_clash = bool(clashes_map.get(cell_key))

                cell = ws.cell(row=current_row, column=col_idx, value=val if val else "-")
                cell.alignment = center_align
                cell.border = cell_border

                if has_clash:
                    cell.fill = clash_fill
                    cell.font = clash_font
                elif val == "LUNCH":
                    cell.fill = lunch_fill
                    cell.font = lunch_font

            ws.row_dimensions[current_row].height = 22
            current_row += 1

    ws.column_dimensions["A"].width = 18
    ws.column_dimensions["B"].width = 10
    for col_idx in range(3, len(PERIODS) + 3):
        ws.column_dimensions[get_column_letter(col_idx)].width = 14

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return send_file(
        output,
        as_attachment=True,
        download_name="CBCS_Master_Grid.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


# --- 4. INDIVIDUAL & ALL FACULTY TIMETABLE + EXCEL EXPORT ---
@cbcs_bp.route("/faculty", methods=["GET"])
def faculty_timetable():
    selected = request.args.get("name", "").strip().upper()
    faculty_cards = []

    conn = get_db()
    with conn.cursor() as cur:
        cur.execute(
            "SELECT DISTINCT faculty FROM cbcs_faculty_mappings ORDER BY faculty;"
        )
        faculties = [r["faculty"] for r in cur.fetchall()]

    if selected == "ALL":
        for fac in faculties:
            sched, hours = build_faculty_schedule(conn, fac)
            faculty_cards.append(
                {
                    "faculty": fac,
                    "schedule": sched,
                    "total_hours": hours,
                }
            )
    elif selected in faculties:
        sched, hours = build_faculty_schedule(conn, selected)
        faculty_cards.append(
            {
                "faculty": selected,
                "schedule": sched,
                "total_hours": hours,
            }
        )
    else:
        selected = ""

    return render_template(
        "cbcs/faculty.html",
        faculties=faculties,
        selected_faculty=selected,
        faculty_cards=faculty_cards,
        days=DAYS,
        periods=PERIODS,
        active="faculty",
    )


@cbcs_bp.route("/faculty/download-all", methods=["GET"])
def download_all_faculty_excel():
    wb = Workbook()
    ws = wb.active
    ws.title = "All Faculty Timetables"

    title_font = Font(bold=True, size=12, color="FFFFFF")
    title_fill = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
    header_font = Font(bold=True, size=10, color="0F172A")
    header_fill = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")
    day_font = Font(bold=True, size=10)
    clash_fill = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
    clash_font = Font(bold=True, color="991B1B")

    thin_side = Side(style="thin", color="CBD5E1")
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    center_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left_align = Alignment(horizontal="left", vertical="center")

    conn = get_db()
    with conn.cursor() as cur:
        cur.execute(
            "SELECT DISTINCT faculty FROM cbcs_faculty_mappings ORDER BY faculty;"
        )
        faculties = [r["faculty"] for r in cur.fetchall()]

    current_row = 1
    for fac in faculties:
        sched, hours = build_faculty_schedule(conn, fac)

        # 1. Faculty Name & Workload Banner Row
        ws.cell(row=current_row, column=1, value=f"Faculty: {fac}")
        ws.cell(row=current_row, column=len(PERIODS) + 1, value=f"Workload: {hours} Periods")
        ws.merge_cells(
            start_row=current_row,
            start_column=1,
            end_row=current_row,
            end_column=len(PERIODS),
        )

        for col in range(1, len(PERIODS) + 2):
            c = ws.cell(row=current_row, column=col)
            c.font = title_font
            c.fill = title_fill
            c.alignment = left_align if col == 1 else center_align
        ws.row_dimensions[current_row].height = 24
        current_row += 1

        # 2. Period Header Row (Day, P1 .. P8)
        headers = ["Day"] + PERIODS
        for col_idx, text in enumerate(headers, start=1):
            c = ws.cell(row=current_row, column=col_idx, value=text)
            c.font = header_font
            c.fill = header_fill
            c.alignment = center_align
            c.border = cell_border
        ws.row_dimensions[current_row].height = 20
        current_row += 1

        # 3. Day Rows (Mon .. Sat)
        for day in DAYS:
            day_cell = ws.cell(row=current_row, column=1, value=day)
            day_cell.font = day_font
            day_cell.alignment = center_align
            day_cell.border = cell_border

            for p_idx, p in enumerate(PERIODS, start=2):
                entries = sched.get(f"{day}|{p}", [])
                cell = ws.cell(row=current_row, column=p_idx)
                cell.alignment = center_align
                cell.border = cell_border

                if entries:
                    cell.value = "\n".join(
                        f"{e['subject']} ({e['timetable']}{(' - ' + e['room_number']) if e['room_number'] else ''})"
                        for e in entries
                    )
                    if len(entries) > 1:
                        cell.fill = clash_fill
                        cell.font = clash_font
                else:
                    cell.value = "-"

            ws.row_dimensions[current_row].height = 28
            current_row += 1

        # 4. Two blank separator rows before next faculty block
        current_row += 2

    ws.column_dimensions["A"].width = 12
    for col_idx in range(2, len(PERIODS) + 2):
        col_letter = get_column_letter(col_idx)
        ws.column_dimensions[col_letter].width = 18

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return send_file(
        output,
        as_attachment=True,
        download_name="All_Faculty_Timetables.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
