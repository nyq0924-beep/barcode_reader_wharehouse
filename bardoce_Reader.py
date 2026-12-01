import os
import json
import re
from datetime import datetime
import tkinter as tk
from tkinter import Toplevel, ttk, messagebox
import winsound  # 경고음 출력용
from openpyxl import Workbook, load_workbook

# 폴더 및 파일명 규칙 설정
DATA_DIR = "data"
CONFIG_FILE = os.path.join(DATA_DIR, "barcode_config.json")


class CustomMessageBox:
    """스페이스바로만 닫힐 수 있으며, 다른 키 입력은 완벽히 차단하는 커스텀 팝업창 클래스"""
    @staticmethod
    def show(title, message, msg_type="error"):
        root_window = tk._default_root
        popup = Toplevel(root_window)
        popup.title(title)
        popup.geometry("540x350")
        popup.resizable(False, False)
        popup.grab_set()  # 모달 창 설정 (포커스 독점)
        
        # 화면 중앙에 팝업창 띄우기
        popup.update_idletasks()
        x = (popup.winfo_screenwidth() - popup.winfo_width()) // 2
        y = (popup.winfo_screenheight() - popup.winfo_height()) // 2
        popup.geometry(f"+{x}+{y}")

        # 색상 설정 (오류: 붉은색 계열, 경고/안내: 파란색 계열)
        bg_color = "#D32F2F" if msg_type == "error" else "#1976D2"

        # 상단 타이틀 레이블
        header_label = tk.Label(popup, text=title, font=("맑은 고딕", 20, "bold"), bg=bg_color, fg="white", pady=12)
        header_label.pack(fill=tk.X)

        # 내용 메시지 레이블
        msg_label = tk.Label(popup, text=message, font=("맑은 고딕", 18), justify="center", wraplength=500)
        msg_label.pack(expand=True, fill=tk.BOTH, padx=20, pady=15)

        # 안내 문구 (스페이스바 안내)
        footer_label = tk.Label(popup, text="[ 스페이스 바(Space)를 누르면 창이 닫힙니다 ]", font=("맑은 고딕", 13, "italic"), fg="#666666", pady=5)
        footer_label.pack(fill=tk.X)

        def close_popup(event=None):
            popup.destroy()
            if 'entry_barcode' in globals() and entry_barcode.winfo_exists():
                entry_barcode.delete(0, tk.END)
                entry_barcode.focus_set()

        def block_other_keys(event):
            """스페이스바(Space) 외의 모든 키 입력은 무시하고 차단합니다."""
            if event.keysym != "space":
                return "break"

        # 스페이스바만 정상 닫기 허용, 그 외의 모든 키는 차단
        popup.bind("<space>", close_popup)
        popup.bind("<Key>", block_other_keys)

        # 확인 버튼
        btn_ok = tk.Button(popup, text="확인 (Space)", font=("맑은 고딕", 16, "bold"), bg="#E0E0E0", command=close_popup, width=16, height=1)
        btn_ok.pack(pady=15)
        
        popup.after(100, lambda: btn_ok.focus_set())
        popup.protocol("WM_DELETE_WINDOW", close_popup)


class SetCompleteDialog:
    """세트 기준 수량 도달 시 알림을 주고 다음 박스/LOT 번호를 확인 및 변경할 수 있는 모달 대화상자"""
    @staticmethod
    def show(completed_set_num, total_count, current_box_name, next_suggested_box):
        root_window = tk._default_root
        dialog = Toplevel(root_window)
        dialog.title("🎉 SET 기준 수량 완료 알림")
        dialog.geometry("560x420")
        dialog.resizable(False, False)
        dialog.grab_set()

        dialog.update_idletasks()
        x = (dialog.winfo_screenwidth() - dialog.winfo_width()) // 2
        y = (dialog.winfo_screenheight() - dialog.winfo_height()) // 2
        dialog.geometry(f"+{x}+{y}")

        # 성공/완료 헤더
        header = tk.Label(dialog, text=f"SET 완료! (총 {total_count:,}개 달성)", 
                          font=("맑은 고딕", 18, "bold"), bg="#2E7D32", fg="white", pady=10)
        header.pack(fill=tk.X)

        # 안내 본문
        body_frame = tk.Frame(dialog, padx=20, pady=15)
        body_frame.pack(fill=tk.BOTH, expand=True)

        msg1 = tk.Label(body_frame, 
                        text=f"현재 [{current_box_name}] 포장이 완료되었습니다.\n(누적: {completed_set_num} SET 달성)", 
                        font=("맑은 고딕", 15, "bold"), fg="#1565C0", justify="center")
        msg1.pack(pady=(0, 10))

        lbl_guide = tk.Label(body_frame, 
                             text="다음 박스 번호 또는 새 LOT 번호를 확인/수정해주세요:\n(엔터를 치거나 확인을 누르면 바로 적용됩니다)", 
                             font=("맑은 고딕", 13), fg="#424242", justify="center")
        lbl_guide.pack(pady=(0, 10))

        # 입력 영역
        entry_frame = tk.Frame(body_frame)
        entry_frame.pack(pady=5)

        tk.Label(entry_frame, text="다음 박스/LOT:", font=("맑은 고딕", 14, "bold")).pack(side=tk.LEFT, padx=5)
        box_input = tk.Entry(entry_frame, font=("맑은 고딕", 16, "bold"), width=20, justify="center")
        box_input.pack(side=tk.LEFT, padx=5)
        box_input.insert(0, next_suggested_box)
        box_input.select_range(0, tk.END)

        def on_confirm(event=None):
            new_val = box_input.get().strip()
            if not new_val:
                new_val = next_suggested_box
            
            # 메인 화면의 entry_box_lot 업데이트
            entry_box_lot.config(state=tk.NORMAL)
            entry_box_lot.delete(0, tk.END)
            entry_box_lot.insert(0, new_val)
            if btn_toggle.cget("text") == "종료":
                entry_box_lot.config(state=tk.DISABLED)

            # 설정 자동 저장 (최신 박스명 반영)
            save_config(entry_prefix.get().strip(), entry_model.get().strip(), 
                        entry_dest.get().strip(), entry_set_unit.get().strip(), new_val)
            
            update_count_display()
            dialog.destroy()
            if 'entry_barcode' in globals() and entry_barcode.winfo_exists():
                entry_barcode.delete(0, tk.END)
                entry_barcode.focus_set()

        box_input.bind("<Return>", on_confirm)

        # 하단 확인 버튼
        btn_confirm = tk.Button(dialog, text="확인 및 적용 (Enter)", font=("맑은 고딕", 15, "bold"), 
                                bg="#2E7D32", fg="white", width=22, height=1, command=on_confirm)
        btn_confirm.pack(pady=(0, 18))

        dialog.after(100, lambda: box_input.focus_set())
        dialog.protocol("WM_DELETE_WINDOW", on_confirm)


def ensure_data_dir():
    if not os.path.exists(DATA_DIR):
        os.makedirs(DATA_DIR, exist_ok=True)


def load_config():
    """저장된 환경설정 및 히스토리(프리셋)를 불러옵니다."""
    ensure_data_dir()
    default_config = {
        "last_setting": {
            "prefix": "J",
            "model": "EAT65163304",
            "dest": "LGEIN",
            "set_unit": "200",
            "box_lot": "P_01"
        },
        "history": []
    }
    if os.path.exists(CONFIG_FILE):
        try:
            with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
                if "last_setting" in data and isinstance(data["last_setting"], dict):
                    default_config["last_setting"].update(data["last_setting"])
                if "history" in data and isinstance(data["history"], list):
                    default_config["history"] = data["history"]
        except Exception:
            pass
    return default_config


def save_config(prefix, model, dest, set_unit, box_lot):
    """현재 설정을 마지막 설정 및 프리셋 히스토리에 저장합니다."""
    ensure_data_dir()
    cfg = load_config()
    cfg["last_setting"] = {
        "prefix": prefix,
        "model": model,
        "dest": dest,
        "set_unit": set_unit,
        "box_lot": box_lot
    }

    # 히스토리 중복 제거 및 최신순 정렬
    history = cfg.get("history", [])
    new_entry = {
        "prefix": prefix,
        "model": model,
        "dest": dest,
        "set_unit": set_unit,
        "box_lot": box_lot
    }
    history = [h for h in history if not (
        h.get("prefix") == prefix and
        h.get("model") == model and
        h.get("dest") == dest and
        h.get("set_unit") == set_unit
    )]
    history.insert(0, new_entry)
    cfg["history"] = history[:50]  # 최근 50개 유지

    try:
        with open(CONFIG_FILE, "w", encoding="utf-8") as f:
            json.dump(cfg, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


def delete_preset_from_config(target_entry):
    """지정된 프리셋 항목을 설정 파일에서 삭제합니다."""
    ensure_data_dir()
    cfg = load_config()
    history = cfg.get("history", [])
    cfg["history"] = [
        h for h in history if not (
            h.get("prefix") == target_entry.get("prefix") and
            h.get("model") == target_entry.get("model") and
            h.get("dest") == target_entry.get("dest") and
            h.get("set_unit") == target_entry.get("set_unit")
        )
    ]
    try:
        with open(CONFIG_FILE, "w", encoding="utf-8") as f:
            json.dump(cfg, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


def open_preset_manager_popup():
    """이전 작업 목록을 모달 팝업창으로 열어 선택/확인 불러오기 및 삭제를 지원합니다."""
    popup = Toplevel(root)
    popup.title("이전 작업 목록 관리 및 불러오기")
    popup.geometry("820x490")
    popup.resizable(False, False)
    popup.grab_set()

    # 화면 중앙 배치
    popup.update_idletasks()
    x = (popup.winfo_screenwidth() - popup.winfo_width()) // 2
    y = (popup.winfo_screenheight() - popup.winfo_height()) // 2
    popup.geometry(f"+{x}+{y}")

    # 상단 안내 바
    top_bar = tk.Label(popup, text="이전 작업 목록에서 선택하여 불러오거나 삭제할 수 있습니다", 
                       font=("맑은 고딕", 13, "bold"), bg="#1976D2", fg="white", pady=8)
    top_bar.pack(fill=tk.X)

    # 테이블(Treeview) 프레임
    tree_frame = tk.Frame(popup)
    tree_frame.pack(fill=tk.BOTH, expand=True, padx=15, pady=10)

    columns = ("no", "model", "dest", "prefix", "set_unit", "box_lot")
    tree = ttk.Treeview(tree_frame, columns=columns, show="headings", height=12, selectmode="browse")

    tree.heading("no", text="선택")
    tree.heading("model", text="모델명")
    tree.heading("dest", text="출하지")
    tree.heading("prefix", text="접두어")
    tree.heading("set_unit", text="SET기준수량")
    tree.heading("box_lot", text="박스/LOT 번호")

    tree.column("no", width=60, anchor="center")
    tree.column("model", width=180, anchor="center")
    tree.column("dest", width=120, anchor="center")
    tree.column("prefix", width=100, anchor="center")
    tree.column("set_unit", width=120, anchor="center")
    tree.column("box_lot", width=180, anchor="center")

    scroll = ttk.Scrollbar(tree_frame, orient="vertical", command=tree.yview)
    tree.configure(yscrollcommand=scroll.set)
    tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
    scroll.pack(side=tk.RIGHT, fill=tk.Y)

    def populate_tree():
        tree.delete(*tree.get_children())
        curr_cfg = load_config()
        curr_hist = curr_cfg.get("history", [])
        for idx, item in enumerate(curr_hist):
            tree.insert("", tk.END, iid=str(idx), values=(
                f"[{idx+1}]",
                item.get("model", ""),
                item.get("dest", ""),
                item.get("prefix", ""),
                f"{item.get('set_unit', '200')} 개",
                item.get("box_lot", "")
            ))
        if curr_hist:
            tree.selection_set("0")

    populate_tree()

    # 하단 버튼 프레임
    btn_frame = tk.Frame(popup)
    btn_frame.pack(fill=tk.X, padx=15, pady=(0, 12))

    def apply_selected():
        selected = tree.selection()
        if not selected:
            messagebox.showwarning("선택 오류", "불러올 작업 목록을 선택해 주세요.", parent=popup)
            return
        idx = int(selected[0])
        curr_cfg = load_config()
        curr_hist = curr_cfg.get("history", [])
        if 0 <= idx < len(curr_hist):
            item = curr_hist[idx]
            entry_model.delete(0, tk.END)
            entry_model.insert(0, item.get("model", ""))
            entry_dest.delete(0, tk.END)
            entry_dest.insert(0, item.get("dest", ""))
            entry_prefix.delete(0, tk.END)
            entry_prefix.insert(0, item.get("prefix", "J"))
            entry_set_unit.delete(0, tk.END)
            entry_set_unit.insert(0, str(item.get("set_unit", "200")))
            entry_box_lot.delete(0, tk.END)
            entry_box_lot.insert(0, item.get("box_lot", ""))
            update_count_display()
            popup.destroy()

    def delete_selected():
        selected = tree.selection()
        if not selected:
            messagebox.showwarning("선택 오류", "삭제할 작업 목록을 선택해 주세요.", parent=popup)
            return
        idx = int(selected[0])
        curr_cfg = load_config()
        curr_hist = curr_cfg.get("history", [])
        if 0 <= idx < len(curr_hist):
            target = curr_hist[idx]
            m = target.get("model", "")
            d = target.get("dest", "")
            if messagebox.askyesno("삭제 확인", f"[{m}] {d} 설정을 목록에서 삭제하시겠습니까?", parent=popup):
                delete_preset_from_config(target)
                populate_tree()

    btn_load = tk.Button(btn_frame, text="✔ 선택 불러오기 (적용)", font=("맑은 고딕", 13, "bold"), 
                         bg="#1976D2", fg="white", width=20, height=1, command=apply_selected)
    btn_load.pack(side=tk.LEFT, padx=5)

    btn_del = tk.Button(btn_frame, text="🗑 선택 삭제", font=("맑은 고딕", 13, "bold"), 
                        bg="#D32F2F", fg="white", width=14, height=1, command=delete_selected)
    btn_del.pack(side=tk.LEFT, padx=5)

    btn_cancel = tk.Button(btn_frame, text="닫기", font=("맑은 고딕", 13), 
                           bg="#E0E0E0", width=10, height=1, command=popup.destroy)
    btn_cancel.pack(side=tk.RIGHT, padx=5)

    # 더블 클릭 시 바로 적용
    tree.bind("<Double-1>", lambda event: apply_selected())


def get_excel_filename():
    """현재 연월을 기준으로 엑셀 파일 경로를 생성합니다 (예: data/LG_PN_shipping_record_202611.xlsx)"""
    ensure_data_dir()
    current_month_str = datetime.now().strftime("%Y%m")
    filename = f"LG_PN_shipping_record_{current_month_str}.xlsx"
    return os.path.join(DATA_DIR, filename)


def init_excel_file():
    """해당 월의 엑셀 파일이 없으면 기본 파일을 생성합니다."""
    excel_file = get_excel_filename()
    if not os.path.exists(excel_file):
        wb = Workbook()
        ws = wb.active
        ws.title = "EAT65163304"
        wb.save(excel_file)


def get_set_unit():
    """입력된 세트당 수량(기본값 200)을 가져옵니다."""
    try:
        val = int(entry_set_unit.get().strip())
        return val if val > 0 else 200
    except ValueError:
        return 200


def get_current_box_lot(cur_scan_count):
    """현재 스캔 수량에 따른 박스/LOT 번호 반환"""
    custom_lot = entry_box_lot.get().strip()
    if custom_lot:
        return custom_lot
    else:
        set_unit = get_set_unit()
        auto_box_num = (cur_scan_count // set_unit) + 1
        return f"P_{auto_box_num:02d}"


def calculate_next_suggested_box():
    """세트 완료 후 다음 박스/LOT 추천 명칭 계산"""
    current_val = entry_box_lot.get().strip()
    set_unit = get_set_unit()
    next_box_num = (scan_count // set_unit) + 1
    
    if not current_val:
        return f"P_{next_box_num:02d}"
    
    # P_01, P-01, BOX-01 등의 형태 자동 증가 감지
    match = re.search(r'(.*?)(?:[-_]?)(?:BOX|box|P|p)?[-_]?0*(\d+)$', current_val)
    if match:
        prefix_part = match.group(1).rstrip("-_")
        num_part = int(match.group(2))
        next_num = num_part + 1
        upper_val = current_val.upper()
        if "BOX" in upper_val:
            return f"{prefix_part}-BOX{next_num:02d}" if prefix_part else f"BOX-{next_num:02d}"
        elif "P" in upper_val:
            return f"{prefix_part}_P_{next_num:02d}" if prefix_part else f"P_{next_num:02d}"
        else:
            return f"{prefix_part}-{next_num:02d}" if prefix_part else f"{next_num:02d}"
    else:
        return f"{current_val}-P_{next_box_num:02d}"


def update_count_display():
    """입력수량, 현재 박스 수량, SET 수량 및 박스/LOT 정보를 화면에 업데이트합니다."""
    set_unit = get_set_unit()
    set_count = scan_count // set_unit
    remainder = scan_count % set_unit
    
    # 현재 박스 내 진행 수량 (1 ~ set_unit)
    if scan_count == 0:
        box_current_qty = 0
    else:
        box_current_qty = set_unit if remainder == 0 else remainder
    
    box_lot_str = get_current_box_lot(scan_count)
    
    # 박스 내 수량 (예: "35 / 200 개")
    box_count_label.config(text=f"{box_current_qty} / {set_unit} 개")
    # 전체 누적 수량 (예: "총 입력: 235개 (1 SET +35)")
    total_count_label.config(text=f"총 누적: {scan_count:,}개  ({set_count} SET +{remainder})")
    box_lot_display_label.config(text=f"현재 B/Lot: {box_lot_str}")


def process_barcode(event=None):
    """바코드 스캔 또는 엔터 입력 시 실행되는 핵심 로직"""
    global scan_count, current_wb, current_ws, current_block_start_col, current_excel_file
    
    barcode = entry_barcode.get().strip()
    if not barcode:
        return

    model_name = entry_model.get().strip()
    shipment_dest = entry_dest.get().strip()
    prefix_val = entry_prefix.get().strip()

    # 1. 바코드 유효성 검사 (입력한 시작 문자열로 시작하는지 확인)
    if prefix_val and not barcode.startswith(prefix_val):
        display_label.config(text=barcode, bg="#D32F2F", fg="white")
        try:
            winsound.Beep(1000, 500)  # NG 경고음 발생
        except Exception:
            pass
        CustomMessageBox.show("NG (오류)", f"바코드가 '{prefix_val}'(으)로 시작하지 않습니다!\n입력값: {barcode}\n\n다시 읽어주세요.", "error")
        return

    # 2. 전역 중복 검사 (시트 전체에서 이미 등록된 바코드인지 확인)
    if barcode in scanned_barcodes_cache:
        display_label.config(text=barcode, bg="#D32F2F", fg="white")
        try:
            winsound.Beep(1200, 400)  # 중복 경고음
        except Exception:
            pass
        CustomMessageBox.show("중복 오류", f"이미 스캔된 중복 바코드입니다!\n\n바코드: {barcode}", "error")
        return

    try:
        if current_wb is None or current_ws is None:
            CustomMessageBox.show("오류", "작업이 시작되지 않았습니다. 시작 버튼을 눌러주세요.", "error")
            return

        # 3열 구조:
        # col_seq = current_block_start_col      (순번)
        # col_box = current_block_start_col + 1  (박스/LOT)
        # col_bc  = current_block_start_col + 2  (바코드)
        col_seq = current_block_start_col
        col_box = current_block_start_col + 1
        col_bc = current_block_start_col + 2

        target_row = 4 + scan_count
        serial_no = scan_count + 1
        current_box_str = get_current_box_lot(scan_count)

        # 3열 데이터 기록
        current_ws.cell(row=target_row, column=col_seq, value=serial_no)
        current_ws.cell(row=target_row, column=col_box, value=current_box_str)
        current_ws.cell(row=target_row, column=col_bc, value=barcode)

        # 엑셀 파일 저장 시 파일 열림(PermissionError) 방어
        try:
            current_wb.save(current_excel_file)
        except PermissionError:
            display_label.config(text="저장 오류", bg="#D32F2F", fg="white")
            try:
                winsound.Beep(1000, 500)
            except Exception:
                pass
            CustomMessageBox.show("엑셀 파일 열림 오류", f"엑셀 파일이 다른 프로그램(Excel)에서 열려있습니다!\n파일을 닫은 후 다시 스캔해주세요.\n\n경로: {current_excel_file}", "error")
            return

        # 정상 처리 완료
        scanned_barcodes_cache.add(barcode)
        scan_count += 1
        update_count_display()

        # 정상 읽기 시 파란창에 표시
        display_label.config(text=barcode, bg="#1976D2", fg="white")

        listbox.insert(tk.END, f"[{model_name}] {shipment_dest} (순번 {serial_no} / {current_box_str}) : {barcode}")
        listbox.see(tk.END)

        entry_barcode.delete(0, tk.END)
        entry_barcode.focus_set()

        # 세트 기준 수량 도달 체크 (예: 200, 400, 600...)
        set_unit = get_set_unit()
        if scan_count > 0 and scan_count % set_unit == 0:
            completed_set = scan_count // set_unit
            try:
                # 기분 좋은 2중 비프음 (완료 알림음)
                winsound.Beep(1500, 250)
                winsound.Beep(2000, 350)
            except Exception:
                pass
            
            # 다음 박스 추천 명칭 생성 및 팝업 띄우기
            next_box_candidate = calculate_next_suggested_box()
            SetCompleteDialog.show(completed_set, scan_count, current_box_str, next_box_candidate)

    except Exception as e:
        CustomMessageBox.show("시스템 오류", f"바코드 처리 중 오류가 발생했습니다:\n{str(e)}", "error")


def toggle_start_stop():
    """시작/종료 버튼 토글 기능"""
    global scan_count, current_wb, current_ws, current_block_start_col, current_excel_file, scanned_barcodes_cache
    current_text = btn_toggle.cget("text")
    
    if current_text == "시작":
        model_name = entry_model.get().strip()
        shipment_dest = entry_dest.get().strip()
        shipment_date = entry_date.get().strip()
        prefix_val = entry_prefix.get().strip()
        set_unit_val = entry_set_unit.get().strip()
        box_lot_val = entry_box_lot.get().strip()
        
        if not model_name or not shipment_dest or not shipment_date:
            CustomMessageBox.show("입력 오류", "모델명, 출하지, 출하날짜를 모두 입력해 주세요.", "warning")
            return

        # 설정 자동 저장 (최신 히스토리로 기록)
        save_config(prefix_val, model_name, shipment_dest, set_unit_val, box_lot_val)

        current_excel_file = get_excel_filename()
        if not os.path.exists(current_excel_file):
            init_excel_file()

        try:
            current_wb = load_workbook(current_excel_file)
        except PermissionError:
            CustomMessageBox.show("파일 열림 오류", f"엑셀 파일이 이미 열려 있습니다. 닫고 다시 시작해 주세요.\n{current_excel_file}", "error")
            return
        except Exception as e:
            CustomMessageBox.show("오류", f"엑셀 파일을 로드하지 못했습니다:\n{str(e)}", "error")
            return

        # 시트 확인 및 생성
        if model_name not in current_wb.sheetnames:
            current_ws = current_wb.create_sheet(title=model_name)
        else:
            current_ws = current_wb[model_name]

        # 3열 단위 블록 검색: 날짜 + 출하지 매칭 (1열: 순번, 2열: 박스/LOT, 3열: 바코드)
        max_col = current_ws.max_column
        current_block_start_col = None

        col = 1
        while col <= max_col:
            c1_val = current_ws.cell(row=1, column=col).value
            c2_val = current_ws.cell(row=1, column=col + 1).value
            d1_val = current_ws.cell(row=2, column=col).value
            d2_val = current_ws.cell(row=2, column=col + 1).value

            # 날짜와 출하지 추출 (기존 양식 호환: 날짜가 col+1에 있거나 col에 있는 경우)
            block_date = str(c2_val).strip() if c2_val is not None else (str(c1_val).strip() if c1_val is not None else "")
            block_dest = str(d2_val).strip() if d2_val is not None else (str(d1_val).strip() if d1_val is not None else "")
            # 출하지 뒤에 혹시 기존 괄호가 남아있다면 분리
            block_dest = block_dest.split("(")[0].strip()

            if block_date == shipment_date and block_dest == shipment_dest:
                current_block_start_col = col
                break

            # 3칸씩 건너뜀 (만약 비어있는 열이면 종료)
            if c1_val is None and c2_val is None and d1_val is None and d2_val is None:
                break
            col += 3

        # 일치하는 3열 블록이 없으면 새 3열 블록 생성
        if current_block_start_col is None:
            # 첫 번째 완전히 빈 3열 블록 위치 찾기
            col = 1
            while True:
                has_data = False
                for check_c in range(col, col + 3):
                    for check_r in range(1, 4):
                        if current_ws.cell(row=check_r, column=check_c).value is not None:
                            has_data = True
                            break
                    if has_data:
                        break
                if not has_data:
                    current_block_start_col = col
                    break
                col += 3

            # 헤더 구성 (1행: 날짜, 2행: 출하지, 3행: 순번 | 박스/LOT | 바코드)
            current_ws.cell(row=1, column=current_block_start_col, value="날짜")
            current_ws.cell(row=1, column=current_block_start_col + 1, value=shipment_date)
            current_ws.cell(row=2, column=current_block_start_col, value="출하지")
            current_ws.cell(row=2, column=current_block_start_col + 1, value=shipment_dest)
            current_ws.cell(row=3, column=current_block_start_col, value="순번")
            current_ws.cell(row=3, column=current_block_start_col + 1, value="박스/LOT")
            current_ws.cell(row=3, column=current_block_start_col + 2, value="바코드")
        else:
            # 기존 블록의 3행 헤더가 순번|박스/LOT|바코드로 정돈되어 있는지 확인 및 보정
            current_ws.cell(row=1, column=current_block_start_col, value="날짜")
            current_ws.cell(row=1, column=current_block_start_col + 1, value=shipment_date)
            current_ws.cell(row=2, column=current_block_start_col, value="출하지")
            current_ws.cell(row=2, column=current_block_start_col + 1, value=shipment_dest)
            current_ws.cell(row=3, column=current_block_start_col, value="순번")
            current_ws.cell(row=3, column=current_block_start_col + 1, value="박스/LOT")
            current_ws.cell(row=3, column=current_block_start_col + 2, value="바코드")

        # 전체 시트의 기존 바코드들을 캐시에 등록 (중복 체크)
        scanned_barcodes_cache = set()
        c_scan = 3
        while c_scan <= current_ws.max_column:
            r = 4
            while current_ws.cell(row=r, column=c_scan).value is not None:
                val = str(current_ws.cell(row=r, column=c_scan).value).strip()
                if val:
                    scanned_barcodes_cache.add(val)
                r += 1
            c_scan += 3

        # 현재 3열 블록의 기존 바코드 수량 및 마지막 행 정확히 계산 (연속 번호 복원)
        col_bc = current_block_start_col + 2
        existing_count = 0
        r = 4
        while current_ws.cell(row=r, column=col_bc).value is not None:
            val = str(current_ws.cell(row=r, column=col_bc).value).strip()
            if val:
                existing_count += 1
            r += 1

        # 순번(1열)이 혹시 누락되어 있으면 1부터 채워줌
        col_seq = current_block_start_col
        for i in range(1, existing_count + 1):
            current_ws.cell(row=3 + i, column=col_seq, value=i)

        # 기존 스캔 수량 복원
        scan_count = existing_count
        update_count_display()

        listbox.delete(0, tk.END)
        cur_box = get_current_box_lot(scan_count)
        if existing_count > 0:
            listbox.insert(tk.END, f"--- 기존 스캔된 {existing_count}개 수량을 복원했습니다 (다음 순번: {existing_count + 1}번 / {cur_box}) ---")

        btn_open_preset.config(state=tk.DISABLED)
        entry_model.config(state=tk.DISABLED)
        entry_dest.config(state=tk.DISABLED)
        entry_date.config(state=tk.DISABLED)
        entry_prefix.config(state=tk.DISABLED)
        entry_set_unit.config(state=tk.DISABLED)
        entry_box_lot.config(state=tk.DISABLED)
        entry_barcode.config(state=tk.NORMAL)
        entry_barcode.delete(0, tk.END)
        entry_barcode.focus_set()
        root.after(50, lambda: entry_barcode.focus_set())
        
        btn_toggle.config(text="종료", bg="#D32F2F")
    else:
        # 종료 시 열려있던 엑셀 객체 정리
        if current_wb is not None:
            try:
                current_wb.save(current_excel_file)
            except Exception:
                pass
            current_wb.close()
            current_wb = None
            current_ws = None

        btn_open_preset.config(state=tk.NORMAL)
        entry_model.config(state=tk.NORMAL)
        entry_dest.config(state=tk.NORMAL)
        entry_date.config(state=tk.NORMAL)
        entry_prefix.config(state=tk.NORMAL)
        entry_set_unit.config(state=tk.NORMAL)
        entry_box_lot.config(state=tk.NORMAL)
        entry_barcode.delete(0, tk.END)
        entry_barcode.config(state=tk.DISABLED)
        
        display_label.config(text="읽은 값", bg="#1976D2", fg="white")
        btn_toggle.config(text="시작", bg="#2E7D32")


def on_app_close():
    """창 닫기 이벤트 처리: 열려있는 엑셀 파일 안전 저장 및 종료"""
    global current_wb, current_excel_file
    if current_wb is not None:
        try:
            current_wb.save(current_excel_file)
            current_wb.close()
        except Exception:
            pass
    root.destroy()


# --- 전역 상태 변수 ---
scan_count = 0
current_wb = None
current_ws = None
current_block_start_col = None
current_excel_file = None
scanned_barcodes_cache = set()

# --- GUI 화면 구성 ---
init_excel_file()
saved_cfg = load_config()
last_setting = saved_cfg.get("last_setting", {})

root = tk.Tk()
root.title("바코드 관리 시스템 VERSION 1.5 / 만든이:GABRIEL")
root.geometry("1350x800")
root.resizable(False, False)
root.protocol("WM_DELETE_WINDOW", on_app_close)

# 포커스 유지 기능: 작업 도중 마우스 클릭 등으로 포커스를 잃어도 바코드 입력창으로 자동 복귀
def ensure_barcode_focus(event):
    if btn_toggle.cget("text") == "종료":  # 작업 진행 중일 때
        # 팝업이나 클릭된 대상이 입력창이 아닐 때 바코드 창으로 포커스
        if event.widget != entry_barcode and not isinstance(event.widget, Toplevel):
            root.after(50, lambda: entry_barcode.focus_set())

root.bind_all("<Button-1>", ensure_barcode_focus)

top_frame = tk.Frame(root)
top_frame.pack(fill=tk.BOTH, expand=True, padx=20, pady=(15, 10))

# 좌측 상단 패널: 너비 370px 고정 (하단 입력수량 패널과 정확히 동일한 가로 크기)
left_panel = tk.Frame(top_frame, width=370)
left_panel.pack(side=tk.LEFT, fill=tk.Y, padx=(0, 15))
left_panel.pack_propagate(False)

# [이전 작업 목록 팝업 열기 버튼]
btn_open_preset = tk.Button(
    left_panel, 
    text="📂 이전 작업 목록 불러오기/관리", 
    font=("맑은 고딕", 12, "bold"), 
    bg="#1976D2", 
    fg="white", 
    height=1, 
    command=open_preset_manager_popup
)
btn_open_preset.pack(fill=tk.X, pady=(0, 5))

# 1. 바코드 시작문자 입력바 (크게 강조되는 글씨 + 빨간색 배경)
tk.Label(left_panel, text="바코드 시작문자 (접두어 - 비워두면 필터링 없음)", font=("맑은 고딕", 12, "bold"), fg="#D32F2F").pack(anchor="w")
entry_prefix = tk.Entry(left_panel, font=("맑은 고딕", 16, "bold"), bg="#D32F2F", fg="white", insertbackground="white")
entry_prefix.pack(fill=tk.X, pady=(0, 4))
entry_prefix.insert(0, last_setting.get("prefix", "J"))

# 2. 바코드 스캔 입력창 (바로 밑에 위치 + 큰 글씨)
tk.Label(left_panel, text="바코드 스캔 입력창", font=("맑은 고딕", 13, "bold"), fg="#1565C0").pack(anchor="w")
entry_barcode = tk.Entry(left_panel, font=("맑은 고딕", 16, "bold"), state=tk.DISABLED)
entry_barcode.pack(fill=tk.X, pady=(0, 6))
entry_barcode.bind("<Return>", process_barcode)

# 구분선
tk.Frame(left_panel, height=2, bg="#CFD8DC").pack(fill=tk.X, pady=(2, 5))

# 3. 출하날짜
tk.Label(left_panel, text="출하날짜", font=("맑은 고딕", 11, "bold")).pack(anchor="w")
entry_date = tk.Entry(left_panel, font=("맑은 고딕", 13))
entry_date.pack(fill=tk.X, pady=(0, 3))
entry_date.insert(0, datetime.now().strftime("%Y-%m-%d"))

# 4. 출하지
tk.Label(left_panel, text="출하지", font=("맑은 고딕", 11, "bold")).pack(anchor="w")
entry_dest = tk.Entry(left_panel, font=("맑은 고딕", 13))
entry_dest.pack(fill=tk.X, pady=(0, 3))
entry_dest.insert(0, last_setting.get("dest", "LGEIN"))

# 5. 모델명
tk.Label(left_panel, text="모델명", font=("맑은 고딕", 11, "bold")).pack(anchor="w")
entry_model = tk.Entry(left_panel, font=("맑은 고딕", 13))
entry_model.pack(fill=tk.X, pady=(0, 3))
entry_model.insert(0, last_setting.get("model", "EAT65163304"))

# 6. SET/LOT번호 (선택사항)
tk.Label(left_panel, text="SET/LOT 번호 (선택사항)", font=("맑은 고딕", 11, "bold"), fg="#2E7D32").pack(anchor="w")
entry_box_lot = tk.Entry(left_panel, font=("맑은 고딕", 13))
entry_box_lot.pack(fill=tk.X, pady=(0, 3))
entry_box_lot.insert(0, last_setting.get("box_lot", ""))
# 키보드로 입력하거나 수정할 때 즉시 하단 '현재 B/Lot' 라벨 실시간 업데이트
entry_box_lot.bind("<KeyRelease>", lambda event: update_count_display())

# 7. 단위수량 (SET 기준 수량)
tk.Label(left_panel, text="단위수량 (개/SET)", font=("맑은 고딕", 11, "bold"), fg="#0277BD").pack(anchor="w")
entry_set_unit = tk.Entry(left_panel, font=("맑은 고딕", 13))
entry_set_unit.pack(fill=tk.X, pady=(0, 6))
entry_set_unit.insert(0, str(last_setting.get("set_unit", "200")))
entry_set_unit.bind("<KeyRelease>", lambda event: update_count_display())

# 시작 버튼
btn_toggle = tk.Button(left_panel, text="시작", font=("맑은 고딕", 16, "bold", "italic"), bg="#2E7D32", fg="white", height=1, command=toggle_start_stop)
btn_toggle.pack(fill=tk.X, pady=(0, 2))


# --- [우측 상단] 스캔 내역 로그 ---
right_panel = tk.Frame(top_frame)
right_panel.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True)

tk.Label(right_panel, text="스캔 내역 로그 (최신순 아래로 누적)", font=("맑은 고딕", 16, "bold")).pack(anchor="w", pady=(0, 5))

frame_list = tk.Frame(right_panel)
frame_list.pack(fill=tk.BOTH, expand=True)

scrollbar = tk.Scrollbar(frame_list)
scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

listbox = tk.Listbox(frame_list, yscrollcommand=scrollbar.set, font=("맑은 고딕", 15), height=14)
listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
scrollbar.config(command=listbox.yview)


# --- [하단 영역] 입력수량 & SET 수량 & 읽은 값 모니터링 창 (기존 적정 높이 220px 복원) ---
bottom_container = tk.Frame(root, height=220)
bottom_container.pack(fill=tk.X, expand=False, padx=20, pady=(0, 18))
bottom_container.pack_propagate(False)

# 하단 좌측: 현재 박스 수량, 전체 누적 수량, 박스 정보 표시 영역 (상단 left_panel과 동일하게 370px)
count_frame = tk.Frame(bottom_container, bg="#37474F", bd=3, relief=tk.RIDGE, width=370)
count_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=False, padx=(0, 15))
count_frame.pack_propagate(False)

tk.Label(count_frame, text="현재 READ 수량", font=("맑은 고딕", 13, "bold"), bg="#37474F", fg="#ECEFF1").pack(pady=(4, 0))
box_count_label = tk.Label(count_frame, text="0 / 200 개", font=("맑은 고딕", 30, "bold"), bg="#37474F", fg="#FFD700")
box_count_label.pack(fill=tk.X, pady=(0, 2))

# 구분선
tk.Frame(count_frame, height=2, bg="#546E7A").pack(fill=tk.X, padx=15, pady=2)

total_count_label = tk.Label(count_frame, text="총 누적: 0개  (0 SET +0)", font=("맑은 고딕", 13, "bold"), bg="#37474F", fg="#80D8FF")
total_count_label.pack(fill=tk.X, pady=(2, 1))

box_lot_display_label = tk.Label(count_frame, text="현재 B/Lot: BOX-01", font=("맑은 고딕", 13, "bold"), bg="#37474F", fg="#FFE082")
box_lot_display_label.pack(fill=tk.X, pady=(1, 4))

# 하단 우측: 바코드 값 표시창 (남은 공간 가득 채움)
display_frame = tk.Frame(bottom_container, bg="#1976D2", bd=3, relief=tk.RIDGE)
display_frame.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True)

display_label = tk.Label(
    display_frame, 
    text="읽은 값", 
    font=("맑은 고딕", 46, "bold"), 
    bg="#1976D2", 
    fg="white", 
    justify="center"
)
display_label.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

# 프로그램 초기 실행 시 저장된 박스/LOT 값으로 라벨 초기 업데이트
update_count_display()

root.mainloop()
