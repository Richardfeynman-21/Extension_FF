"""Cross-platform PySide6 desktop app for local Crizac -> Google Sheets sync."""

from __future__ import annotations

import sys
from datetime import datetime
from pathlib import Path
from typing import Callable, Optional

from PySide6.QtCore import QDate, QObject, Qt, QThread, Signal
from PySide6.QtWidgets import (
    QApplication,
    QCheckBox,
    QComboBox,
    QDateEdit,
    QFileDialog,
    QFormLayout,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMainWindow,
    QMessageBox,
    QPlainTextEdit,
    QPushButton,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from .config import AppConfig, DEFAULT_KEY_COLUMN
from .filters import (
    DEFAULT_INTAKES,
    DEFAULT_PRIMARY_STATUSES,
    FilterSettings,
    parse_date_value,
)
from .sheets_updater import fetch_sheet_filter_options, test_sheets_connection
from .sync_runner import (
    fetch_excel_filter_options,
    preview_local_filters,
    run_full_sync,
    sync_local_file,
)

SYNC_MODE_LABELS = (
    ("Update modified rows + Add new rows at BOTTOM", "smart_bottom"),
    ("Update modified rows + Add new rows at TOP", "smart_top"),
)


class SyncWorker(QObject):
    """Runs blocking Playwright / Google Sheets tasks off the main GUI thread."""

    log_signal = Signal(str)
    options_signal = Signal(dict)
    finished_signal = Signal(bool, str)

    def __init__(self, task: Callable[[Callable[[str], None]], tuple[str, Optional[dict[str, list[str]]]]]) -> None:
        super().__init__()
        self._task = task

    def run(self) -> None:
        try:
            result_msg, discovered_opts = self._task(self.log_signal.emit)
            if discovered_opts:
                self.options_signal.emit(discovered_opts)
            self.finished_signal.emit(True, result_msg)
        except Exception as exc:
            self.log_signal.emit(f"ERROR: {exc}")
            self.finished_signal.emit(False, str(exc))


class OptionsWorker(QObject):
    """Loads Intake and Primary Status options in the background."""

    options_ready = Signal(dict)
    log_signal = Signal(str)
    error_signal = Signal(str)

    def __init__(self, task: Callable[[Callable[[str], None]], dict[str, list[str]]]) -> None:
        super().__init__()
        self._task = task

    def run(self) -> None:
        try:
            data = self._task(self.log_signal.emit)
            self.options_ready.emit(data)
        except Exception as exc:
            self.log_signal.emit(f"ERROR: {exc}")
            self.error_signal.emit(str(exc))


class MainWindow(QMainWindow):
    """Main desktop window for configuring and running local portal-to-sheet syncs."""

    def __init__(self, config: Optional[AppConfig] = None) -> None:
        super().__init__()
        self.config = config if config is not None else AppConfig.load()
        self._thread: Optional[QThread] = None
        self._worker: Optional[QObject] = None
        self._action_buttons: list[QPushButton] = []

        self.setWindowTitle("Crizac -> Google Sheets Sync (Local)")
        self.setMinimumSize(860, 760)
        self._build_ui()
        self._populate_from_config(self.config)
        self._append_log(f"Loaded local config from: {self.config.env_file}")

    def _build_ui(self) -> None:
        central = QWidget()
        root_layout = QVBoxLayout(central)
        root_layout.setContentsMargins(14, 14, 14, 14)
        root_layout.setSpacing(10)

        header = QLabel(
            "Incremental sync: existing unchanged rows are kept untouched, modified rows are updated in-place, "
            "and new rows are added at the top or bottom."
        )
        header.setWordWrap(True)
        header.setStyleSheet("color: #6b7280; font-size: 12px;")
        root_layout.addWidget(header)

        tabs = QTabWidget()
        tabs.addTab(self._build_portal_tab(), "1. Portal & Download")
        tabs.addTab(self._build_sheets_tab(), "2. Google Sheets & Sync")
        tabs.addTab(self._build_filters_tab(), "3. Filters")
        tabs.addTab(self._build_selectors_tab(), "4. Advanced Selectors")
        root_layout.addWidget(tabs)

        actions_row = QHBoxLayout()
        actions_row.setSpacing(8)

        self.save_btn = QPushButton("Save Config (.env)")
        self.save_btn.clicked.connect(self._on_save_config)

        self.test_sheets_btn = QPushButton("Test Sheets")
        self.test_sheets_btn.clicked.connect(self._on_test_sheets)

        self.test_download_btn = QPushButton("Test Portal Download")
        self.test_download_btn.clicked.connect(self._on_test_download)

        self.sync_local_btn = QPushButton("Sync Local File...")
        self.sync_local_btn.clicked.connect(self._on_sync_local_file)

        self.run_sync_btn = QPushButton("Run Full Sync")
        self.run_sync_btn.setStyleSheet(
            "QPushButton { background-color: #2563eb; color: white; font-weight: bold; padding: 6px 14px; }"
            "QPushButton:disabled { background-color: #93c5fd; }"
        )
        self.run_sync_btn.clicked.connect(self._on_run_full_sync)

        for btn in (
            self.save_btn,
            self.test_sheets_btn,
            self.test_download_btn,
            self.sync_local_btn,
            self.run_sync_btn,
        ):
            actions_row.addWidget(btn)
            self._action_buttons.append(btn)

        root_layout.addLayout(actions_row)

        log_group = QGroupBox("Activity Log")
        log_layout = QVBoxLayout(log_group)
        self.log_output = QPlainTextEdit()
        self.log_output.setReadOnly(True)
        self.log_output.setMinimumHeight(165)
        log_layout.addWidget(self.log_output)

        clear_row = QHBoxLayout()
        clear_row.addStretch()
        clear_btn = QPushButton("Clear Log")
        clear_btn.clicked.connect(self.log_output.clear)
        clear_row.addWidget(clear_btn)
        log_layout.addLayout(clear_row)

        root_layout.addWidget(log_group, stretch=1)
        self.setCentralWidget(central)

    def _build_portal_tab(self) -> QWidget:
        tab = QWidget()
        form = QFormLayout(tab)
        form.setSpacing(10)

        self.portal_url_edit = QLineEdit()
        self.username_edit = QLineEdit()

        pwd_row = QHBoxLayout()
        self.password_edit = QLineEdit()
        self.password_edit.setEchoMode(QLineEdit.EchoMode.Password)
        self.show_pwd_btn = QPushButton("Show")
        self.show_pwd_btn.setCheckable(True)
        self.show_pwd_btn.toggled.connect(self._toggle_password_visibility)
        pwd_row.addWidget(self.password_edit)
        pwd_row.addWidget(self.show_pwd_btn)

        self.export_url_edit = QLineEdit()
        self.export_url_edit.setPlaceholderText("Optional direct URL after login (defaults to Dashboard -> Applications)")

        dl_row = QHBoxLayout()
        self.download_dir_edit = QLineEdit()
        dl_browse = QPushButton("Browse...")
        dl_browse.clicked.connect(self._browse_download_dir)
        dl_row.addWidget(self.download_dir_edit)
        dl_row.addWidget(dl_browse)

        self.excel_sheet_edit = QLineEdit()
        self.excel_sheet_edit.setPlaceholderText("Optional Excel tab name (defaults to first sheet)")

        self.headless_check = QCheckBox("Run browser in background (headless)")
        self.headless_check.setToolTip("Keep unchecked when Crizac asks for Security check.")

        form.addRow("Portal Login URL:", self.portal_url_edit)
        form.addRow("Username / Email:", self.username_edit)
        form.addRow("Password:", pwd_row)
        form.addRow("Export Page URL:", self.export_url_edit)
        form.addRow("Download Folder:", dl_row)
        form.addRow("Excel Sheet Name:", self.excel_sheet_edit)
        form.addRow("", self.headless_check)
        return tab

    def _build_sheets_tab(self) -> QWidget:
        tab = QWidget()
        form = QFormLayout(tab)
        form.setSpacing(10)

        sa_row = QHBoxLayout()
        self.sa_file_edit = QLineEdit()
        sa_browse = QPushButton("Browse JSON...")
        sa_browse.clicked.connect(self._browse_service_account)
        sa_row.addWidget(self.sa_file_edit)
        sa_row.addWidget(sa_browse)

        self.sheet_id_edit = QLineEdit()
        self.sheet_id_edit.setPlaceholderText(
            "Paste Google Sheet ID or full https://docs.google.com/spreadsheets/d/... URL"
        )

        self.worksheet_edit = QLineEdit()

        self.sync_mode_combo = QComboBox()
        for label, code in SYNC_MODE_LABELS:
            self.sync_mode_combo.addItem(label, userData=code)

        self.upsert_key_edit = QLineEdit()
        self.upsert_key_edit.setPlaceholderText("Unique ID column used to detect modified/new rows (default: CAMS ID)")

        form.addRow("Service Account JSON:", sa_row)
        form.addRow("Google Sheet ID / URL:", self.sheet_id_edit)
        form.addRow("Worksheet Tab Name:", self.worksheet_edit)
        form.addRow("Sync Behavior:", self.sync_mode_combo)
        form.addRow("Match Rows By Column:", self.upsert_key_edit)
        return tab

    def _build_filters_tab(self) -> QWidget:
        tab = QWidget()
        layout = QVBoxLayout(tab)
        layout.setSpacing(8)

        # Load dynamic options bar
        load_row = QHBoxLayout()
        load_excel_btn = QPushButton("Load Intakes & Statuses from Excel...")
        load_excel_btn.clicked.connect(self._on_load_options_from_excel)
        load_sheet_btn = QPushButton("Load from Google Sheet")
        load_sheet_btn.clicked.connect(self._on_load_options_from_sheet)
        preview_btn = QPushButton("Preview Filter Counts on Excel...")
        preview_btn.clicked.connect(self._on_preview_filters)
        self._action_buttons.extend([load_excel_btn, load_sheet_btn, preview_btn])

        load_row.addWidget(load_excel_btn)
        load_row.addWidget(load_sheet_btn)
        load_row.addStretch()
        load_row.addWidget(preview_btn)
        layout.addLayout(load_row)

        # Two checklists side by side: Intakes to Include | Statuses to Ignore
        lists_row = QHBoxLayout()
        lists_row.setSpacing(12)

        intake_box = QGroupBox("Intakes to Include (checked = sync)")
        intake_layout = QVBoxLayout(intake_box)
        self.intake_list = QListWidget()
        intake_layout.addWidget(self.intake_list)

        intake_btns = QHBoxLayout()
        all_intakes_btn = QPushButton("Select All")
        all_intakes_btn.clicked.connect(self._select_all_intakes)
        ignore_sep_btn = QPushButton("Ignore September")
        ignore_sep_btn.clicked.connect(self._ignore_september_intakes)
        clear_intakes_btn = QPushButton("Uncheck All")
        clear_intakes_btn.clicked.connect(self._clear_all_intakes)
        intake_btns.addWidget(all_intakes_btn)
        intake_btns.addWidget(ignore_sep_btn)
        intake_btns.addWidget(clear_intakes_btn)
        intake_layout.addLayout(intake_btns)
        lists_row.addWidget(intake_box, stretch=1)

        status_box = QGroupBox("Primary Statuses to Ignore (checked = skip)")
        status_layout = QVBoxLayout(status_box)
        self.status_list = QListWidget()
        status_layout.addWidget(self.status_list)

        self.exclude_duplicates_check = QCheckBox("Ignore Duplicate Entries (Secondary Status = Duplicate Entry)")
        status_layout.addWidget(self.exclude_duplicates_check)

        status_btns = QHBoxLayout()
        ignore_closed_btn = QPushButton("Ignore Case Closed")
        ignore_closed_btn.clicked.connect(self._preset_ignore_closed)
        clear_status_btn = QPushButton("Allow All Statuses")
        clear_status_btn.clicked.connect(self._clear_excluded_statuses)
        status_btns.addWidget(ignore_closed_btn)
        status_btns.addWidget(clear_status_btn)
        status_layout.addLayout(status_btns)
        lists_row.addWidget(status_box, stretch=1)

        layout.addLayout(lists_row, stretch=1)

        # Date range filter (From -> To)
        date_box = QGroupBox("Date Range (optional: only sync applications updated/added between From and To)")
        date_row = QHBoxLayout(date_box)

        self.date_col_combo = QComboBox()
        self.date_col_combo.addItem("All Dates (no date filter)", userData="")
        self.date_col_combo.addItem("Last Updated", userData="Last Updated")
        self.date_col_combo.addItem("Date Added", userData="Date Added")
        self.date_col_combo.currentIndexChanged.connect(self._on_date_column_changed)

        self.date_from_edit = QDateEdit()
        self.date_from_edit.setDisplayFormat("dd-MM-yyyy")
        self.date_from_edit.setCalendarPopup(True)
        self.date_from_edit.setDate(QDate.currentDate().addMonths(-1))

        self.date_to_edit = QDateEdit()
        self.date_to_edit.setDisplayFormat("dd-MM-yyyy")
        self.date_to_edit.setCalendarPopup(True)
        self.date_to_edit.setDate(QDate.currentDate())

        date_row.addWidget(QLabel("Filter By:"))
        date_row.addWidget(self.date_col_combo)
        date_row.addSpacing(12)
        date_row.addWidget(QLabel("From:"))
        date_row.addWidget(self.date_from_edit)
        date_row.addWidget(QLabel("To:"))
        date_row.addWidget(self.date_to_edit)
        date_row.addStretch()

        layout.addWidget(date_box)
        self._on_date_column_changed()
        return tab

    def _build_selectors_tab(self) -> QWidget:
        tab = QWidget()
        form = QFormLayout(tab)
        form.setSpacing(10)

        hint = QLabel(
            "Optional CSS/Playwright selectors. Leave blank to use built-in Crizac selectors."
        )
        hint.setWordWrap(True)
        hint.setStyleSheet("color: #6b7280;")
        form.addRow(hint)

        self.username_sel_edit = QLineEdit()
        self.password_sel_edit = QLineEdit()
        self.submit_sel_edit = QLineEdit()
        self.export_btn_sel_edit = QLineEdit()
        self.export_btn_sel_edit.setPlaceholderText('e.g. button:has-text("Download data")')

        form.addRow("Username Selector:", self.username_sel_edit)
        form.addRow("Password Selector:", self.password_sel_edit)
        form.addRow("Login Button Selector:", self.submit_sel_edit)
        form.addRow("Export Button Selector:", self.export_btn_sel_edit)
        return tab

    def _populate_checklists(
        self,
        intakes: list[str],
        statuses: list[str],
        excluded_intakes: list[str],
        excluded_statuses: list[str],
    ) -> None:
        # Merge discovered options + saved config values + defaults; new intakes are checked automatically.
        merged_intakes = _merge_unique(intakes + excluded_intakes + DEFAULT_INTAKES)
        excluded_intake_lower = {v.lower() for v in excluded_intakes}

        self.intake_list.clear()
        for intake in merged_intakes:
            item = QListWidgetItem(intake)
            item.setFlags(item.flags() | Qt.ItemFlag.ItemIsUserCheckable)
            checked = intake.lower() not in excluded_intake_lower
            item.setCheckState(Qt.CheckState.Checked if checked else Qt.CheckState.Unchecked)
            self.intake_list.addItem(item)

        merged_statuses = _merge_unique(statuses + excluded_statuses + DEFAULT_PRIMARY_STATUSES)
        excluded_status_lower = {v.lower() for v in excluded_statuses}
        self.status_list.clear()
        for status in merged_statuses:
            item = QListWidgetItem(status)
            item.setFlags(item.flags() | Qt.ItemFlag.ItemIsUserCheckable)
            checked = status.lower() in excluded_status_lower
            item.setCheckState(Qt.CheckState.Checked if checked else Qt.CheckState.Unchecked)
            self.status_list.addItem(item)

    def _populate_from_config(self, cfg: AppConfig) -> None:
        self.portal_url_edit.setText(cfg.portal_url)
        self.username_edit.setText(cfg.portal_username)
        self.password_edit.setText(cfg.portal_password)
        self.export_url_edit.setText(cfg.export_page_url)
        self.download_dir_edit.setText(str(cfg.download_dir))
        self.excel_sheet_edit.setText(cfg.excel_sheet_name)
        self.headless_check.setChecked(cfg.headless)

        self.sa_file_edit.setText(str(cfg.service_account_file))
        self.sheet_id_edit.setText(cfg.google_sheet_id)
        self.worksheet_edit.setText(cfg.google_worksheet_name)
        mode_idx = self.sync_mode_combo.findData(cfg.sync_mode)
        self.sync_mode_combo.setCurrentIndex(mode_idx if mode_idx >= 0 else 0)
        self.upsert_key_edit.setText(cfg.upsert_key_column or DEFAULT_KEY_COLUMN)

        # Seed checklists with defaults (or latest local Excel file if present in downloads/)
        discovered_intakes: list[str] = []
        discovered_statuses: list[str] = []
        latest_excel = _find_latest_export(cfg.download_dir)
        if latest_excel is not None:
            try:
                opts = fetch_excel_filter_options(latest_excel, sheet_name=cfg.excel_sheet_name or None)
                discovered_intakes = opts["intakes"]
                discovered_statuses = opts["statuses"]
            except Exception:
                pass

        self._populate_checklists(
            intakes=discovered_intakes,
            statuses=discovered_statuses,
            excluded_intakes=cfg.filter_exclude_intakes,
            excluded_statuses=cfg.filter_exclude_statuses,
        )
        self.exclude_duplicates_check.setChecked(cfg.filter_exclude_duplicates)

        date_idx = self.date_col_combo.findData(cfg.filter_date_column)
        self.date_col_combo.setCurrentIndex(date_idx if date_idx >= 0 else 0)
        if cfg.filter_date_from:
            parsed_from = parse_date_value(cfg.filter_date_from)
            if parsed_from:
                self.date_from_edit.setDate(QDate(parsed_from.year, parsed_from.month, parsed_from.day))
        if cfg.filter_date_to:
            parsed_to = parse_date_value(cfg.filter_date_to)
            if parsed_to:
                self.date_to_edit.setDate(QDate(parsed_to.year, parsed_to.month, parsed_to.day))
        self._on_date_column_changed()

        self.username_sel_edit.setText(cfg.username_selector)
        self.password_sel_edit.setText(cfg.password_selector)
        self.submit_sel_edit.setText(cfg.submit_selector)
        self.export_btn_sel_edit.setText(cfg.export_button_selector)

    def _collect_filter_fields(self) -> tuple[list[str], list[str], bool, str, str, str]:
        excluded_intakes: list[str] = []
        for i in range(self.intake_list.count()):
            item = self.intake_list.item(i)
            if item.checkState() != Qt.CheckState.Checked:
                excluded_intakes.append(item.text())

        excluded_statuses: list[str] = []
        for i in range(self.status_list.count()):
            item = self.status_list.item(i)
            if item.checkState() == Qt.CheckState.Checked:
                excluded_statuses.append(item.text())

        date_col = str(self.date_col_combo.currentData() or "")
        date_from = self.date_from_edit.date().toString("dd-MM-yyyy") if date_col else ""
        date_to = self.date_to_edit.date().toString("dd-MM-yyyy") if date_col else ""
        return (
            excluded_intakes,
            excluded_statuses,
            self.exclude_duplicates_check.isChecked(),
            date_col,
            date_from,
            date_to,
        )

    def _collect_config(self) -> AppConfig:
        (
            excluded_intakes,
            excluded_statuses,
            exclude_duplicates,
            date_col,
            date_from,
            date_to,
        ) = self._collect_filter_fields()
        return AppConfig(
            portal_url=self.portal_url_edit.text().strip(),
            portal_username=self.username_edit.text().strip(),
            portal_password=self.password_edit.text(),
            username_selector=self.username_sel_edit.text().strip(),
            password_selector=self.password_sel_edit.text().strip(),
            submit_selector=self.submit_sel_edit.text().strip(),
            export_page_url=self.export_url_edit.text().strip(),
            export_button_selector=self.export_btn_sel_edit.text().strip(),
            headless=self.headless_check.isChecked(),
            login_timeout_sec=self.config.login_timeout_sec,
            download_timeout_sec=self.config.download_timeout_sec,
            download_dir=Path(self.download_dir_edit.text().strip() or "downloads").expanduser(),
            excel_sheet_name=self.excel_sheet_edit.text().strip(),
            service_account_file=Path(self.sa_file_edit.text().strip() or "credentials/service_account.json").expanduser(),
            google_sheet_id=self.sheet_id_edit.text().strip(),
            google_worksheet_name=self.worksheet_edit.text().strip() or "Sheet1",
            sync_mode=str(self.sync_mode_combo.currentData() or "smart_bottom"),
            upsert_key_column=self.upsert_key_edit.text().strip() or DEFAULT_KEY_COLUMN,
            filter_exclude_intakes=excluded_intakes,
            filter_exclude_statuses=excluded_statuses,
            filter_exclude_duplicates=exclude_duplicates,
            filter_date_column=date_col,
            filter_date_from=date_from,
            filter_date_to=date_to,
            env_file=self.config.env_file,
        )

    def _select_all_intakes(self) -> None:
        for i in range(self.intake_list.count()):
            self.intake_list.item(i).setCheckState(Qt.CheckState.Checked)

    def _clear_all_intakes(self) -> None:
        for i in range(self.intake_list.count()):
            self.intake_list.item(i).setCheckState(Qt.CheckState.Unchecked)

    def _ignore_september_intakes(self) -> None:
        for i in range(self.intake_list.count()):
            item = self.intake_list.item(i)
            state = Qt.CheckState.Unchecked if "september" in item.text().lower() else Qt.CheckState.Checked
            item.setCheckState(state)

    def _preset_ignore_closed(self) -> None:
        targets = {"case closed", "non commissionable cases"}
        for i in range(self.status_list.count()):
            item = self.status_list.item(i)
            if item.text().strip().lower() in targets:
                item.setCheckState(Qt.CheckState.Checked)

    def _clear_excluded_statuses(self) -> None:
        for i in range(self.status_list.count()):
            self.status_list.item(i).setCheckState(Qt.CheckState.Unchecked)
        self.exclude_duplicates_check.setChecked(False)

    def _on_date_column_changed(self) -> None:
        enabled = bool(self.date_col_combo.currentData())
        self.date_from_edit.setEnabled(enabled)
        self.date_to_edit.setEnabled(enabled)

    def _on_load_options_from_excel(self) -> None:
        selected, _ = QFileDialog.getOpenFileName(
            self,
            "Select Excel or CSV File to Load Options",
            str(self._collect_config().download_dir),
            "Spreadsheets (*.xlsx *.xlsm *.xls *.csv)",
        )
        if not selected:
            return
        cfg = self._collect_config()
        file_path = Path(selected)
        try:
            opts = fetch_excel_filter_options(
                file_path,
                sheet_name=cfg.excel_sheet_name or None,
                log=self._append_log,
            )
            self._populate_checklists(
                intakes=opts["intakes"],
                statuses=opts["statuses"],
                excluded_intakes=cfg.filter_exclude_intakes,
                excluded_statuses=cfg.filter_exclude_statuses,
            )
        except Exception as exc:
            QMessageBox.critical(self, "Failed to Load Options", str(exc))

    def _on_load_options_from_sheet(self) -> None:
        if self._thread is not None and self._thread.isRunning():
            QMessageBox.warning(self, "Busy", "A task is already running.")
            return
        cfg = self._collect_config()
        self._set_busy(True)
        self._thread = QThread(self)
        worker = OptionsWorker(lambda log: fetch_sheet_filter_options(cfg, log=log))
        self._worker = worker
        worker.moveToThread(self._thread)
        self._thread.started.connect(worker.run)
        worker.log_signal.connect(self._append_log, Qt.ConnectionType.QueuedConnection)
        worker.options_ready.connect(
            lambda opts: self._on_sheet_options_loaded(opts, cfg),
            Qt.ConnectionType.QueuedConnection,
        )
        worker.error_signal.connect(self._on_options_error, Qt.ConnectionType.QueuedConnection)
        worker.options_ready.connect(self._thread.quit)
        worker.error_signal.connect(self._thread.quit)
        self._thread.finished.connect(worker.deleteLater)
        self._thread.finished.connect(self._thread.deleteLater)
        self._thread.start()

    def _on_sheet_options_loaded(self, opts: dict[str, list[str]], cfg: AppConfig) -> None:
        self._set_busy(False)
        self._thread = None
        self._worker = None
        self._populate_checklists(
            intakes=opts["intakes"],
            statuses=opts["statuses"],
            excluded_intakes=cfg.filter_exclude_intakes,
            excluded_statuses=cfg.filter_exclude_statuses,
        )

    def _on_options_error(self, message: str) -> None:
        self._set_busy(False)
        self._thread = None
        self._worker = None
        QMessageBox.critical(self, "Failed to Load Sheet Options", message)

    def _merge_discovered_options_into_ui(self, opts: dict[str, list[str]]) -> None:
        excluded_intakes, excluded_statuses, _, _, _, _ = self._collect_filter_fields()
        existing_intakes = [self.intake_list.item(i).text() for i in range(self.intake_list.count())]
        existing_statuses = [self.status_list.item(i).text() for i in range(self.status_list.count())]
        self._populate_checklists(
            intakes=opts.get("intakes", []) + existing_intakes,
            statuses=opts.get("statuses", []) + existing_statuses,
            excluded_intakes=excluded_intakes,
            excluded_statuses=excluded_statuses,
        )

    def _on_preview_filters(self) -> None:
        selected, _ = QFileDialog.getOpenFileName(
            self,
            "Select Excel or CSV File to Preview Filters",
            str(self._collect_config().download_dir),
            "Spreadsheets (*.xlsx *.xlsm *.xls *.csv)",
        )
        if not selected:
            return
        cfg = self._collect_config()
        if self._has_unchecked_intakes():
            QMessageBox.warning(
                self,
                "No Intakes Selected",
                "All intakes are currently unchecked, so 0 rows would match.",
            )
            return
        file_path = Path(selected)

        def task(log: Callable[[str], None]) -> tuple[str, Optional[dict[str, list[str]]]]:
            opts = fetch_excel_filter_options(file_path, sheet_name=cfg.excel_sheet_name or None)
            res = preview_local_filters(cfg, file_path, log=log)
            return (
                f"Preview: {res.total_rows} total -> {res.excluded_rows} skipped -> {res.kept_rows} kept.",
                opts,
            )

        self._start_background_task(task)

    def _has_unchecked_intakes(self) -> bool:
        for i in range(self.intake_list.count()):
            if self.intake_list.item(i).checkState() == Qt.CheckState.Checked:
                return False
        return self.intake_list.count() > 0

    def _toggle_password_visibility(self, checked: bool) -> None:
        self.password_edit.setEchoMode(
            QLineEdit.EchoMode.Normal if checked else QLineEdit.EchoMode.Password
        )
        self.show_pwd_btn.setText("Hide" if checked else "Show")

    def _browse_download_dir(self) -> None:
        selected = QFileDialog.getExistingDirectory(self, "Select Download Directory")
        if selected:
            self.download_dir_edit.setText(selected)

    def _browse_service_account(self) -> None:
        selected, _ = QFileDialog.getOpenFileName(
            self,
            "Select Google Service Account JSON",
            "",
            "JSON Files (*.json)",
        )
        if selected:
            self.sa_file_edit.setText(selected)

    def _append_log(self, message: str) -> None:
        timestamp = datetime.now().strftime("%H:%M:%S")
        self.log_output.appendPlainText(f"[{timestamp}] {message}")

    def _set_busy(self, busy: bool) -> None:
        for btn in self._action_buttons:
            btn.setEnabled(not busy)

    def _start_background_task(
        self, task: Callable[[Callable[[str], None]], tuple[str, Optional[dict[str, list[str]]]]]
    ) -> None:
        if self._thread is not None and self._thread.isRunning():
            QMessageBox.warning(self, "Busy", "A task is already running.")
            return

        self._set_busy(True)
        self._thread = QThread(self)
        worker = SyncWorker(task)
        self._worker = worker
        worker.moveToThread(self._thread)
        self._thread.started.connect(worker.run)
        worker.log_signal.connect(self._append_log, Qt.ConnectionType.QueuedConnection)
        worker.options_signal.connect(self._merge_discovered_options_into_ui, Qt.ConnectionType.QueuedConnection)
        worker.finished_signal.connect(self._on_task_finished, Qt.ConnectionType.QueuedConnection)
        worker.finished_signal.connect(self._thread.quit)
        self._thread.finished.connect(worker.deleteLater)
        self._thread.finished.connect(self._thread.deleteLater)
        self._thread.start()

    def _on_task_finished(self, ok: bool, message: str) -> None:
        self._set_busy(False)
        self._thread = None
        self._worker = None
        if ok:
            self._append_log(f"DONE: {message}")
        else:
            QMessageBox.critical(self, "Task Failed", message)

    def _on_save_config(self) -> None:
        if self._has_unchecked_intakes():
            QMessageBox.warning(
                self,
                "No Intakes Selected",
                "At least one Intake must be checked (or click 'Select All').",
            )
            return
        cfg = self._collect_config()
        saved_path = cfg.save()
        self.config = AppConfig.load(saved_path)
        self._append_log(f"Saved local config to {saved_path} (permissions set to owner-only).")

    def _on_test_sheets(self) -> None:
        cfg = self._collect_config()

        def task(log: Callable[[str], None]) -> tuple[str, Optional[dict[str, list[str]]]]:
            info = test_sheets_connection(cfg, log=log)
            return f"Connected to '{info['spreadsheet_title']}'.", None

        self._start_background_task(task)

    def _on_test_download(self) -> None:
        from .portal_client import download_portal_excel

        cfg = self._collect_config()

        def task(log: Callable[[str], None]) -> tuple[str, Optional[dict[str, list[str]]]]:
            downloaded = download_portal_excel(cfg, log=log)
            opts = fetch_excel_filter_options(downloaded, sheet_name=cfg.excel_sheet_name or None, log=log)
            return f"Downloaded Excel file to {downloaded}", opts

        self._start_background_task(task)

    def _on_sync_local_file(self) -> None:
        if self._has_unchecked_intakes():
            QMessageBox.warning(
                self,
                "No Intakes Selected",
                "At least one Intake must be checked before syncing.",
            )
            return
        selected, _ = QFileDialog.getOpenFileName(
            self,
            "Select Local Excel or CSV File",
            str(self._collect_config().download_dir),
            "Spreadsheets (*.xlsx *.xlsm *.xls *.csv)",
        )
        if not selected:
            return
        cfg = self._collect_config()
        file_path = Path(selected)

        def task(log: Callable[[str], None]) -> tuple[str, Optional[dict[str, list[str]]]]:
            opts = fetch_excel_filter_options(file_path, sheet_name=cfg.excel_sheet_name or None)
            summary = sync_local_file(cfg, file_path, log=log)
            return (
                f"Synced '{summary.spreadsheet_title}' -> '{summary.worksheet_title}': "
                f"modified={summary.rows_updated}, new_added={summary.rows_appended}, "
                f"unchanged={summary.rows_unchanged}.",
                opts,
            )

        self._start_background_task(task)

    def _on_run_full_sync(self) -> None:
        if self._has_unchecked_intakes():
            QMessageBox.warning(
                self,
                "No Intakes Selected",
                "At least one Intake must be checked before syncing.",
            )
            return
        cfg = self._collect_config()

        def task(log: Callable[[str], None]) -> tuple[str, Optional[dict[str, list[str]]]]:
            downloaded, summary = run_full_sync(cfg, log=log)
            opts = fetch_excel_filter_options(downloaded, sheet_name=cfg.excel_sheet_name or None)
            return (
                f"Downloaded {downloaded.name} -> '{summary.worksheet_title}': "
                f"modified={summary.rows_updated}, new_added={summary.rows_appended}, "
                f"unchanged={summary.rows_unchanged}.",
                opts,
            )

        self._start_background_task(task)


def _merge_unique(items: list[str]) -> list[str]:
    seen: set[str] = set()
    merged: list[str] = []
    for item in items:
        cleaned = item.strip()
        if cleaned and cleaned.lower() not in seen:
            seen.add(cleaned.lower())
            merged.append(cleaned)
    return merged


def _find_latest_export(download_dir: Path) -> Optional[Path]:
    if not download_dir.exists() or not download_dir.is_dir():
        return None
    candidates = [
        p
        for p in download_dir.iterdir()
        if p.is_file() and p.suffix.lower() in (".xlsx", ".xlsm", ".xls", ".csv")
    ]
    if not candidates:
        return None
    return max(candidates, key=lambda p: p.stat().st_mtime)


def launch_gui() -> int:
    """Start the PySide6 desktop application."""
    app = QApplication(sys.argv)
    app.setApplicationName("Crizac Sheet Sync")
    window = MainWindow()
    window.show()
    return app.exec()
