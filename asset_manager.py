import tkinter as tk
from tkinter import messagebox, ttk, filedialog
import sqlite3
import csv
import os
from datetime import datetime

# Excel export library (optional) / Excel 내보내기 라이브러리 (선택적 설치)
# If not installed, CSV export still works / 없어도 CSV 내보내기는 정상 동작
try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    EXCEL_AVAILABLE = True
except ImportError:
    EXCEL_AVAILABLE = False

# SQLite database file name / SQLite DB 파일명
DB_NAME = "assets.db"

# Dropdown options for asset status / 자산 상태 드롭다운 선택지
STATUS_OPTIONS = ["사용중", "수리중", "폐기"]

# Row background colors per status / 상태별 행 배경색
STATUS_COLORS = {
    "사용중": "#d4edda",   # green / 초록
    "수리중": "#fff3cd",   # yellow / 노랑
    "폐기":   "#f8d7da",   # red / 빨강
}

# ── DATABASE / 데이터베이스 ──────────────────────────────────────────────────

def create_database():
    """
    Create the assets table if it doesn't exist.
    Also adds missing columns for older DB files (migration).
    테이블이 없으면 생성하고, 구버전 DB에 누락된 컬럼을 자동으로 추가(마이그레이션).
    """
    conn = sqlite3.connect(DB_NAME)
    cur = conn.cursor()

    # Create table only if it doesn't already exist / 테이블이 없을 때만 생성
    cur.execute("""
    CREATE TABLE IF NOT EXISTS assets(
        id            INTEGER PRIMARY KEY AUTOINCREMENT,
        asset_type    TEXT,
        asset_name    TEXT,
        serial_number TEXT,
        assigned_user TEXT,
        location      TEXT,
        status        TEXT DEFAULT '사용중',
        created_at    TEXT,
        updated_at    TEXT
    )
    """)

    # Get existing column names / 기존 컬럼 목록 조회
    existing = [row[1] for row in cur.execute("PRAGMA table_info(assets)").fetchall()]

    # Add columns that are missing (backward compatibility) / 누락 컬럼만 추가 (하위 호환)
    for col, definition in [
        ("status",     "TEXT DEFAULT '사용중'"),
        ("created_at", "TEXT"),
        ("updated_at", "TEXT"),
    ]:
        if col not in existing:
            cur.execute(f"ALTER TABLE assets ADD COLUMN {col} {definition}")

    conn.commit()
    conn.close()


def fetch_all(keyword=""):
    """
    Fetch all assets. If keyword is given, filter by name / type / user.
    전체 자산 조회. 키워드가 있으면 자산명·유형·사용자 기준으로 필터링.
    """
    conn = sqlite3.connect(DB_NAME)
    cur = conn.cursor()

    if keyword:
        # LIKE with wildcards for partial match / 부분 일치 검색
        # '?' placeholders prevent SQL injection / '?'로 SQL 인젝션 방지
        cur.execute(
            "SELECT * FROM assets WHERE asset_name LIKE ? OR asset_type LIKE ? OR assigned_user LIKE ?",
            (f"%{keyword}%", f"%{keyword}%", f"%{keyword}%")
        )
    else:
        cur.execute("SELECT * FROM assets")

    rows = cur.fetchall()
    conn.close()
    return rows


# ── UI HELPERS / 공통 UI 헬퍼 ───────────────────────────────────────────────

# Column headers and widths for the Treeview / 트리뷰 컬럼 헤더 및 너비
COLS = ("ID", "유형", "자산명", "시리얼", "사용자", "위치", "상태", "등록일", "수정일")
COL_WIDTHS = (50, 100, 140, 130, 110, 110, 70, 110, 110)


def make_tree(parent):
    """
    Build a scrollable Treeview table with status color tags.
    스크롤 가능한 트리뷰 표를 생성하고 상태별 색상 태그를 등록.
    """
    frame = tk.Frame(parent)
    frame.pack(fill="both", expand=True)

    # Vertical and horizontal scrollbars / 세로·가로 스크롤바
    vsb = ttk.Scrollbar(frame, orient="vertical")
    hsb = ttk.Scrollbar(frame, orient="horizontal")

    tree = ttk.Treeview(
        frame,
        columns=COLS,
        show="headings",          # Hide the default empty first column / 빈 첫 열 숨김
        yscrollcommand=vsb.set,
        xscrollcommand=hsb.set,
    )
    vsb.config(command=tree.yview)
    hsb.config(command=tree.xview)

    # Set column headers and widths / 헤더 텍스트·너비 설정
    for col, w in zip(COLS, COL_WIDTHS):
        tree.heading(col, text=col)
        tree.column(col, width=w, anchor="center")

    # Register a color tag for each status / 상태별 배경색 태그 등록
    for status, color in STATUS_COLORS.items():
        tree.tag_configure(status, background=color)

    # Layout with grid so scrollbars align perfectly / 스크롤바 정렬을 위해 grid 사용
    tree.grid(row=0, column=0, sticky="nsew")
    vsb.grid(row=0, column=1, sticky="ns")
    hsb.grid(row=1, column=0, sticky="ew")
    frame.rowconfigure(0, weight=1)
    frame.columnconfigure(0, weight=1)
    return tree


def populate_tree(tree, rows):
    """
    Clear the table and re-insert rows with status color tags.
    트리뷰를 초기화하고 상태 태그(색상)와 함께 행 재삽입.
    """
    # Remove all existing rows / 기존 행 전부 삭제
    for item in tree.get_children():
        tree.delete(item)

    for row in rows:
        # Default to '사용중' if status column is missing or empty
        # 상태 컬럼이 없거나 비어있으면 '사용중'으로 기본값 처리
        status = row[6] if len(row) > 6 and row[6] else "사용중"
        tree.insert("", tk.END, values=row, tags=(status,))


def asset_form(win, initial=None):
    """
    Render a 6-field input form inside the given window.
    'initial' tuple fills existing values for edit mode.
    6개 필드 입력 폼 생성. initial 값이 있으면 수정 모드로 기존 값 자동 입력.
    """
    fields = ["자산 유형", "자산명", "시리얼 번호", "사용자", "위치", "상태"]
    entries = {}

    for i, label in enumerate(fields):
        tk.Label(win, text=label, anchor="w").grid(row=i, column=0, padx=12, pady=6, sticky="w")

        if label == "상태":
            # Status uses a dropdown, not a free-text field / 상태는 드롭다운으로 제한
            var = tk.StringVar(value=initial[5] if initial else "사용중")
            cb = ttk.Combobox(win, textvariable=var, values=STATUS_OPTIONS,
                              state="readonly", width=20)  # readonly = no manual typing / 직접 입력 불가
            cb.grid(row=i, column=1, padx=12, pady=6, sticky="ew")
            entries[label] = var
        else:
            e = tk.Entry(win, width=28)
            e.grid(row=i, column=1, padx=12, pady=6, sticky="ew")
            if initial:
                e.insert(0, initial[i])   # Pre-fill with existing value / 기존 값 자동 입력
            entries[label] = e

    win.columnconfigure(1, weight=1)   # Let the input column stretch / 입력 열이 창 크기에 맞게 늘어남
    return entries


# ── CRUD FUNCTIONS / 자산 추가·수정·삭제 ────────────────────────────────────

def open_add_asset(refresh_cb):
    """
    Open a popup to add a new asset.
    새 자산 추가 팝업 창 열기.
    """
    win = tk.Toplevel()
    win.title("자산 추가")
    win.geometry("380x340")
    win.grab_set()   # Block interaction with the main window / 메인 창 클릭 비활성화

    entries = asset_form(win)

    def save():
        values = [
            entries["자산 유형"].get(),
            entries["자산명"].get(),
            entries["시리얼 번호"].get(),
            entries["사용자"].get(),
            entries["위치"].get(),
            entries["상태"].get(),
        ]
        # Asset name is required / 자산명은 필수 입력
        if not values[1].strip():
            messagebox.showwarning("입력 오류", "자산명을 입력하세요.", parent=win)
            return

        now = datetime.now().strftime("%Y-%m-%d %H:%M")   # Timestamp / 현재 시각

        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()
        # *values unpacks the list into individual arguments / *values로 리스트를 개별 인수로 풀어서 전달
        cur.execute(
            "INSERT INTO assets(asset_type,asset_name,serial_number,assigned_user,location,status,created_at,updated_at) VALUES(?,?,?,?,?,?,?,?)",
            (*values, now, now)   # created_at and updated_at both set to now / 등록·수정일 모두 현재 시각
        )
        conn.commit()
        conn.close()
        messagebox.showinfo("완료", "자산이 등록되었습니다.", parent=win)
        refresh_cb()     # Refresh the main table / 메인 목록 새로고침
        win.destroy()

    tk.Button(win, text="저장", command=save, bg="#0d6efd", fg="white", width=14).grid(
        row=6, column=0, columnspan=2, pady=14
    )


def open_edit_asset(asset_id, refresh_cb):
    """
    Open a popup pre-filled with existing asset data for editing.
    기존 자산 데이터를 불러와 수정 팝업 창 열기.
    """
    # Load current values from DB / DB에서 현재 값 조회
    conn = sqlite3.connect(DB_NAME)
    cur = conn.cursor()
    cur.execute(
        "SELECT asset_type,asset_name,serial_number,assigned_user,location,status FROM assets WHERE id=?",
        (asset_id,)
    )
    row = cur.fetchone()
    conn.close()

    if not row:
        messagebox.showerror("오류", "해당 자산을 찾을 수 없습니다.")
        return

    win = tk.Toplevel()
    win.title(f"자산 수정 (ID: {asset_id})")
    win.geometry("380x340")
    win.grab_set()

    entries = asset_form(win, initial=row)   # Pass existing data to pre-fill / 기존 값 전달

    def save():
        values = [
            entries["자산 유형"].get(),
            entries["자산명"].get(),
            entries["시리얼 번호"].get(),
            entries["사용자"].get(),
            entries["위치"].get(),
            entries["상태"].get(),
        ]
        if not values[1].strip():
            messagebox.showwarning("입력 오류", "자산명을 입력하세요.", parent=win)
            return

        now = datetime.now().strftime("%Y-%m-%d %H:%M")

        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()
        # Only updated_at is refreshed; created_at stays the same / updated_at만 갱신, created_at 유지
        cur.execute(
            "UPDATE assets SET asset_type=?,asset_name=?,serial_number=?,assigned_user=?,location=?,status=?,updated_at=? WHERE id=?",
            (*values, now, asset_id)
        )
        conn.commit()
        conn.close()
        messagebox.showinfo("완료", "자산이 수정되었습니다.", parent=win)
        refresh_cb()
        win.destroy()

    tk.Button(win, text="수정 저장", command=save, bg="#198754", fg="white", width=14).grid(
        row=6, column=0, columnspan=2, pady=14
    )


def delete_asset(asset_id, refresh_cb, parent_win=None):
    """
    Ask for confirmation, then delete the asset from DB.
    삭제 확인 후 DB에서 해당 자산 제거.
    """
    if not messagebox.askyesno("삭제 확인", f"ID {asset_id} 자산을 삭제하시겠습니까?", parent=parent_win):
        return   # User chose 'No' / 사용자가 '아니오' 선택 시 중단

    conn = sqlite3.connect(DB_NAME)
    cur = conn.cursor()
    cur.execute("DELETE FROM assets WHERE id=?", (asset_id,))
    conn.commit()
    count = cur.rowcount   # Number of rows actually deleted / 실제 삭제된 행 수
    conn.close()

    if count:
        messagebox.showinfo("완료", "삭제되었습니다.", parent=parent_win)
        refresh_cb()
    else:
        messagebox.showwarning("경고", "해당 ID를 찾을 수 없습니다.", parent=parent_win)


# ── EXPORT / 내보내기 ────────────────────────────────────────────────────────

def export_csv(rows):
    """
    Save current table rows as a UTF-8 CSV file.
    현재 목록을 UTF-8 CSV 파일로 저장.
    """
    if not rows:
        messagebox.showwarning("내보내기", "내보낼 데이터가 없습니다.")
        return

    # Open save dialog / 저장 경로 선택 다이얼로그
    path = filedialog.asksaveasfilename(
        defaultextension=".csv",
        filetypes=[("CSV 파일", "*.csv"), ("모든 파일", "*.*")],
        initialfile=f"assets_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv"
    )
    if not path:
        return   # User cancelled / 사용자가 취소

    # utf-8-sig adds BOM so Korean displays correctly in Excel
    # utf-8-sig는 BOM을 추가해 Excel에서 한글이 깨지지 않음
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f)
        writer.writerow(COLS)      # Header row / 헤더 행
        writer.writerows(rows)     # All data rows / 데이터 전체

    messagebox.showinfo("완료", f"CSV 저장 완료:\n{path}")


def export_excel(rows):
    """
    Save current table rows as a styled Excel (.xlsx) file.
    현재 목록을 스타일이 적용된 Excel 파일로 저장.
    """
    if not rows:
        messagebox.showwarning("내보내기", "내보낼 데이터가 없습니다.")
        return
    if not EXCEL_AVAILABLE:
        messagebox.showerror("오류", "openpyxl 라이브러리가 필요합니다.\npip install openpyxl")
        return

    path = filedialog.asksaveasfilename(
        defaultextension=".xlsx",
        filetypes=[("Excel 파일", "*.xlsx"), ("모든 파일", "*.*")],
        initialfile=f"assets_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    )
    if not path:
        return

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "자산 목록"

    # Header row styles / 헤더 행 스타일 정의
    header_fill = PatternFill("solid", start_color="1F4E79")   # Dark blue / 진한 파란색
    header_font = Font(bold=True, color="FFFFFF", size=11)     # White bold text / 흰색 굵은 글자
    center = Alignment(horizontal="center", vertical="center")
    thin = Side(style="thin", color="CCCCCC")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    # Write header cells with styling / 헤더 셀 작성 및 스타일 적용
    for ci, col_name in enumerate(COLS, 1):   # enumerate starts at 1 for Excel columns / Excel은 1부터 시작
        cell = ws.cell(row=1, column=ci, value=col_name)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = center
        cell.border = border

    # Fill colors matching the app's status colors / 앱 UI와 동일한 상태별 색상
    status_fills = {
        "사용중": PatternFill("solid", start_color="D4EDDA"),
        "수리중": PatternFill("solid", start_color="FFF3CD"),
        "폐기":   PatternFill("solid", start_color="F8D7DA"),
    }

    # Write data rows / 데이터 행 작성
    for ri, row in enumerate(rows, 2):   # Start at row 2 (row 1 is header) / 2행부터 (1행은 헤더)
        status = row[6] if len(row) > 6 else ""
        fill = status_fills.get(status, PatternFill())
        for ci, val in enumerate(row, 1):
            cell = ws.cell(row=ri, column=ci, value=val)
            cell.alignment = center
            cell.border = border
            if fill:
                cell.fill = fill

    # Set column widths manually / 열 너비 수동 지정
    col_w = [8, 12, 18, 16, 14, 14, 10, 16, 16]
    for i, w in enumerate(col_w, 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

    ws.freeze_panes = "A2"              # Keep header visible while scrolling / 스크롤해도 헤더 고정
    ws.auto_filter.ref = ws.dimensions  # Add filter dropdowns to all columns / 모든 열에 자동필터 추가

    wb.save(path)
    messagebox.showinfo("완료", f"Excel 저장 완료:\n{path}")


# ── MAIN SCREEN / 메인 화면 ─────────────────────────────────────────────────

def build_main(root):
    """
    Build the main screen: toolbar, table, button bar, and status bar.
    메인 화면 구성: 툴바 / 트리뷰 / 버튼 바 / 상태 표시줄.
    """
    # ── Top toolbar / 상단 툴바 ──
    toolbar = tk.Frame(root, bg="#1F4E79", pady=6)
    toolbar.pack(fill="x")

    tk.Label(toolbar, text="🖥  IT 자산 관리 시스템", bg="#1F4E79", fg="white",
             font=("맑은 고딕", 14, "bold")).pack(side="left", padx=14)

    # Search bar (right side of toolbar) / 검색창 (툴바 오른쪽)
    search_var = tk.StringVar()
    search_frame = tk.Frame(toolbar, bg="#1F4E79")
    search_frame.pack(side="right", padx=10)
    tk.Entry(search_frame, textvariable=search_var, width=22).pack(side="left", padx=(0, 4))

    # ── Treeview table / 트리뷰 표 ──
    tree = make_tree(root)

    def refresh(keyword=""):
        """Re-query DB and repaint the table. / DB 재조회 후 표 갱신."""
        rows = fetch_all(keyword)
        populate_tree(tree, rows)
        lbl_count.config(text=f"총 {len(rows)}건")

    def on_search(*_):
        refresh(search_var.get())

    tk.Button(search_frame, text="🔍 검색", command=on_search,
              bg="#0d6efd", fg="white").pack(side="left")
    tk.Button(search_frame, text="↺ 초기화",
              command=lambda: [search_var.set(""), refresh()],
              bg="#6c757d", fg="white").pack(side="left", padx=(4, 0))

    # Live search: triggers on every keystroke / 실시간 검색: 키 입력마다 자동 실행
    search_var.trace_add("write", lambda *_: on_search())

    # ── Button bar / 버튼 바 ──
    btn_bar = tk.Frame(root, pady=6)
    btn_bar.pack(fill="x", padx=10)

    def get_selected_id():
        """Return the ID of the selected row, or None if nothing selected. / 선택된 행의 ID 반환."""
        sel = tree.selection()
        if not sel:
            messagebox.showwarning("선택 없음", "자산을 선택하세요.")
            return None
        return tree.item(sel[0])["values"][0]   # First column is ID / 첫 번째 컬럼이 ID

    def on_edit():
        aid = get_selected_id()
        if aid:
            open_edit_asset(aid, refresh)

    def on_delete():
        aid = get_selected_id()
        if aid:
            delete_asset(aid, refresh, root)

    def get_current_rows():
        """Return rows currently visible in the table (respects search filter). / 현재 화면에 보이는 행만 반환 (검색 필터 반영)."""
        return [tree.item(i)["values"] for i in tree.get_children()]

    # Button definitions: (label, command, color) / 버튼 정의: (텍스트, 명령, 색상)
    btn_cfg = [
        ("➕ 자산 추가",      lambda: open_add_asset(refresh),          "#0d6efd"),
        ("✏️ 수정",           on_edit,                                  "#198754"),
        ("🗑 삭제",           on_delete,                                "#dc3545"),
        ("📄 CSV 내보내기",   lambda: export_csv(get_current_rows()),   "#6f42c1"),
        ("📊 Excel 내보내기", lambda: export_excel(get_current_rows()), "#fd7e14"),
    ]
    for text, cmd, color in btn_cfg:
        tk.Button(btn_bar, text=text, command=cmd,
                  bg=color, fg="white", padx=8, pady=4).pack(side="left", padx=4)

    # Double-click a row to open edit popup / 행 더블클릭 시 수정 창 오픈
    tree.bind("<Double-1>", lambda e: on_edit())

    # ── Status bar / 하단 상태 표시줄 ──
    status_bar = tk.Frame(root, bg="#e9ecef", pady=3)
    status_bar.pack(fill="x", side="bottom")

    # Color legend for statuses / 상태 색상 범례
    for status, color in STATUS_COLORS.items():
        f = tk.Frame(status_bar, bg=color, bd=1, relief="solid", width=14, height=14)
        f.pack(side="left", padx=(8, 2), pady=2)
        tk.Label(status_bar, text=status, bg="#e9ecef", font=("맑은 고딕", 9)).pack(side="left", padx=(0, 8))

    # Total row count label (updated by refresh) / 총 건수 레이블 (refresh 호출 시 갱신)
    lbl_count = tk.Label(status_bar, text="", bg="#e9ecef", font=("맑은 고딕", 9))
    lbl_count.pack(side="right", padx=10)

    refresh()   # Initial load / 초기 데이터 로드


# ── LOGIN SCREEN / 로그인 화면 ──────────────────────────────────────────────

def build_login(root, on_success):
    """
    Build the centered login form.
    on_success is called when credentials are correct.
    로그인 폼을 화면 중앙에 생성. 인증 성공 시 on_success 호출.
    """
    frame = tk.Frame(root, bg="#f8f9fa")
    frame.place(relx=0.5, rely=0.5, anchor="center")   # Center on screen / 화면 정중앙 배치

    tk.Label(frame, text="🖥  IT 자산 관리 시스템",
             font=("맑은 고딕", 16, "bold"), bg="#f8f9fa", fg="#1F4E79").grid(
        row=0, column=0, columnspan=2, pady=(0, 20))

    # Build ID and password fields in a loop / 아이디·비밀번호 입력 필드 반복 생성
    for ri, (lbl, show) in enumerate([("아이디", ""), ("비밀번호", "*")], 1):
        tk.Label(frame, text=lbl, bg="#f8f9fa").grid(row=ri, column=0, padx=8, pady=6, sticky="e")
        e = tk.Entry(frame, show=show, width=22)   # show="*" masks password / 비밀번호 마스킹
        e.grid(row=ri, column=1, padx=8, pady=6)
        if ri == 1:
            id_entry = e
        else:
            pw_entry = e

    # Dynamic error message label / 오류 메시지 동적 표시
    msg_var = tk.StringVar()
    tk.Label(frame, textvariable=msg_var, bg="#f8f9fa", fg="red").grid(
        row=3, column=0, columnspan=2)

    def try_login(event=None):
        # event=None allows this to be called by both button and Enter key
        # event=None 덕분에 버튼 클릭과 엔터 키 모두 처리 가능
        if id_entry.get() == "admin" and pw_entry.get() == "1234":
            frame.destroy()    # Remove login frame / 로그인 프레임 제거
            on_success()       # Show main screen / 메인 화면 표시
        else:
            msg_var.set("아이디 또는 비밀번호가 틀렸습니다.")

    btn = tk.Button(frame, text="로그인", command=try_login,
                    bg="#1F4E79", fg="white", width=18, pady=6)
    btn.grid(row=4, column=0, columnspan=2, pady=14)

    # Press Enter in password field to log in / 비밀번호 입력 후 엔터로 로그인
    pw_entry.bind("<Return>", try_login)

    tk.Label(frame, text="기본 계정: admin / 1234",
             bg="#f8f9fa", fg="#aaa", font=("맑은 고딕", 8)).grid(
        row=5, column=0, columnspan=2)

    return frame


# ── ENTRY POINT / 진입점 ────────────────────────────────────────────────────

def main():
    create_database()   # Ensure DB and table exist / DB·테이블 준비

    root = tk.Tk()
    root.title("IT 자산 관리 시스템")
    root.geometry("960x560")
    root.configure(bg="#f8f9fa")
    root.resizable(True, True)

    def on_login_success():
        root.configure(bg="white")
        build_main(root)   # Replace login with main screen / 로그인 화면을 메인 화면으로 교체

    build_login(root, on_login_success)
    root.mainloop()   # Start the GUI event loop / GUI 이벤트 루프 시작


# Run only when executed directly, not when imported
# 직접 실행할 때만 main() 호출 (다른 파일에서 import 시 실행 안 됨)
if __name__ == "__main__":
    main()