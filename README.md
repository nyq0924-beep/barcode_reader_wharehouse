================================================================================
Barcode Management System (VERSION 1.5) - User Guide & Technical Overview
Source File: bardoce_Reader.py
================================================================================

1. OVERVIEW
--------------------------------------------------------------------------------
The Barcode Management System is a Windows desktop application built with Python
(Tkinter + openpyxl + winsound) for manufacturing and shipping operations. It
reads barcode scanner input (keyboard emulation), validates barcodes, prevents
duplicates across an entire model sheet, tracks product quantities in both
individual units and SET/Box units, and records all scan data into monthly
Microsoft Excel workbooks.


2. EXECUTABLE BUILD COMMAND (PyInstaller)
--------------------------------------------------------------------------------
To package the Python script into a standalone Windows executable (.exe) with no
console window and a custom icon:

    pyinstaller --noconsole --onefile --icon=chunsic.ico bardoce_Reader.py


3. DATA & CONFIGURATION FILES
--------------------------------------------------------------------------------
All application data is stored inside the "data" directory (auto-created on
startup):

  - data/LG_PN_shipping_record_YYYYMM.xlsx
      Monthly Excel shipping log named by the current year and month
      (e.g., LG_PN_shipping_record_202612.xlsx). If missing, an initial
      workbook is created with a default sheet named "EAT65163304".

  - data/barcode_config.json
      Stores the most recent input settings ("last_setting") and a preset
      history list ("history", up to 50 entries) containing prefix, model,
      destination, set_unit, and box_lot.


4. KEY FEATURES & EXPLANATIONS
--------------------------------------------------------------------------------

4.1. Input Fields & Optional Prefix Filtering
  - Barcode Prefix (바코드 시작문자):
      Highlighted in red at the top-left. When a prefix is entered (e.g., "J"),
      every scanned barcode must start with that string. If left blank, prefix
      filtering is disabled and all barcodes are accepted.
  - Barcode Scan Input (바코드 스캔 입력창):
      Active only after clicking "시작" (Start). Pressing Enter (automatically
      sent by standard barcode scanners) triggers validation and recording.
  - Shipment Date (출하날짜):
      Defaults to today's date (YYYY-MM-DD). Required.
  - Destination (출하지):
      Target shipping destination (default: "LGEIN"). Required.
  - Model Name (모델명):
      Product model code (default: "EAT65163304"). Also determines the Excel
      worksheet name. Required.
  - SET / LOT Number (SET/LOT 번호 - 선택사항):
      Optional custom Box/LOT identifier. If left empty, the system
      automatically generates names in the format P_01, P_02, P_03, ... based on
      scan count and SET unit size.
  - Unit Quantity per SET (단위수량 개/SET):
      Number of units per box/SET (default: 200; invalid or non-positive values
      fall back to 200). Updates the bottom display in real time as you type.

4.2. Previous Job Preset Manager (이전 작업 목록 불러오기/관리)
  - Clicking "📂 이전 작업 목록 불러오기/관리" opens a modal table showing saved
    job presets (No., Model, Destination, Prefix, SET Unit, Box/LOT).
  - Double-clicking a row or clicking "✔ 선택 불러오기 (적용)" populates the
    main form with those settings.
  - Clicking "🗑 선택 삭제" removes the selected preset from
    data/barcode_config.json after confirmation.
  - Whenever a session starts or a SET completes, the current configuration is
    automatically saved to the top of the preset history.

4.3. Product Quantity, Current Box Progress & SET Counter
  - Bottom-left monitoring panel displays three metrics simultaneously:
      1) Current Box / Read Count ("현재 READ 수량"):
         Progress within the current SET/Box (e.g., "35 / 200 개", or
         "200 / 200 개" upon completing a full SET).
      2) Total Cumulative Count ("총 누적"):
         Total scanned items, completed SETs, and remainder
         (e.g., "총 누적: 235개 (1 SET +35)").
      3) Current Box/LOT ("현재 B/Lot"):
         The active Box/LOT label being recorded into Excel.
  - Bottom-right display ("읽은 값"):
      Shows the last scanned barcode in large bold text on a blue background
      (switches to red on validation, duplicate, or save errors).

4.4. SET Completion Alert & Auto-Incrementing Box/LOT (SetCompleteDialog)
  - When the cumulative scan count reaches an exact multiple of the SET unit
    (e.g., 200, 400, 600), the program plays a two-tone completion beep
    (1500 Hz, then 2000 Hz) and opens a modal completion dialog.
  - The dialog automatically suggests the next Box/LOT name (for example,
    P_01 -> P_02, BOX-01 -> BOX-02, or increments trailing numbers).
  - Pressing Enter or clicking "확인 및 적용 (Enter)" applies the new Box/LOT
    label, saves the updated config, refreshes the counter display, and returns
    focus directly to the barcode scan box.

4.5. Excel 3-Column Block Layout & Automatic Session Restoration
  - Within each model worksheet, each unique (Shipment Date + Destination) pair
    is organized into a 3-column block:
      Row 1: "날짜" | <shipment_date>
      Row 2: "출하지" | <shipment_dest>
      Row 3: "순번" (Seq) | "박스/LOT" (Box/LOT) | "바코드" (Barcode)
      Row 4+: Scan records
  - If the program is closed and restarted for the same Model, Date, and
    Destination, clicking "시작" locates the existing 3-column block, restores
    missing sequence numbers if needed, recovers the previous scan_count, and
    logs a restoration notice in the scan history listbox so work resumes
    seamlessly without losing count.

4.6. Validation, Sheet-Wide Duplicate Detection & Spacebar-Only Error Popups
  - Prefix Check (NG):
      If a prefix is configured and a scanned barcode does not start with it,
      an error beep (1000 Hz) sounds and an "NG (오류)" popup appears.
  - Sheet-Wide Duplicate Check:
      On session start, all existing barcodes across every 3-column block in the
      model sheet are loaded into an in-memory set (scanned_barcodes_cache). Any
      repeated barcode—even from a different date or destination within the same
      model sheet—triggers a duplicate beep (1200 Hz) and a "중복 오류" popup.
  - Spacebar-Only Error Dismissal (CustomMessageBox):
      Error and warning popups grab modal focus and block all keyboard input
      except the Spacebar (or clicking OK / closing the window). This prevents a
      rapid barcode scanner trigger from accidentally dismissing an error alert.

4.7. Performance Optimization, File-Lock Protection & Focus Lock-In
  - In-Memory Workbook Session:
      The Excel workbook is loaded once when clicking "시작" rather than on
      every scan, avoiding heavy file-load overhead as records grow. Each scan
      writes directly to the active worksheet and saves the workbook, and
      "종료" (Stop) or closing the window (on_app_close) safely saves and closes
      the workbook.
  - Open Excel File Protection (PermissionError Handling):
      If the target .xlsx file is currently open in Microsoft Excel or locked by
      another program during startup or scanning, the app catches
      PermissionError, sounds an alert, and prompts the user to close the Excel
      file instead of crashing or losing the scan.
  - Automatic Focus Lock-In:
      While a session is active ("종료" state), clicking anywhere else in the
      main window (such as the log list or background) automatically returns
      keyboard focus to the barcode input box after 50 ms so scanner input is
      never missed.


5. BASIC OPERATOR WORKFLOW
--------------------------------------------------------------------------------
1. Launch bardoce_Reader.py (or the compiled .exe).
2. Optionally click "📂 이전 작업 목록 불러오기/관리" to load a saved job preset,
   or manually enter Prefix (optional), Date, Destination, Model, SET/LOT
   (optional), and Unit Quantity per SET.
3. Click "시작" (Start). Input fields lock and the barcode input box receives
   focus.
4. Scan product barcodes. Watch the live log, current Box/SET count, and large
   readout panel.
5. When a SET completes (e.g., every 200 items), verify or adjust the suggested
   next Box/LOT in the popup and press Enter.
6. When finished, click "종료" (Stop) or close the application to save and close
   the Excel workbook cleanly.
================================================================================
