"""Cross-platform PySide6 desktop app for local Crizac -> Google Sheets sync."""

from __future__ import annotations

import sys
from datetime import datetime
from pathlib import Path
from typing import Callable, Optional

from PySide6.QtCore import QObject, Qt, QThread, Signal
from PySide6.QtWidgets import (
    QApplication,
    QCheckBox,
    QComboBox,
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

from .config import AppConfig, VALID_SYNC_MODES, get_bundle_dir
from .filters import (
    FilterCondition,
    FilterRule,
    VALID_ACTIONS,
    VALID_OPERATORS,
    load_filter_rules,
    save_filter_rules,
)
from .portal_client import download_portal_excel
from .sheets_updater import test_sheets_connection
from .sync_runner import preview_local_filters, run_full_sync, sync_local_file

COMMON_CRIZAC_COLUMNS = (
    "Intake",
    "Primary Status",
    "Secondary Status",
    "Date Added",
    "Last Updated",
    "Counsellor",
    "Counsellor Email",
    "University",
    "Course",
    "Course Type",
    "Student Name",
    "Student ID",
    "CAMS ID",
    "Passport No",
    "Student Country",
)


class SyncWorker(QObject):
    """Runs blocking Playwright / Google Sheets tasks off the main GUI thread."""

    log_signal = Signal(str)
    finished_signal = Signal(bool, str)

    def __init__(self, task: Callable[[Callable[[str], None]], str]) -> None:
        super().__init__()
        self._task = task

    def run(self) -> None:
        try:
            result_msg = self._task(self.log_signal.emit)
            self.finished_signal.emit(True, result_msg)
        except Exception as exc:
            self.log_signal.emit(f"ERROR: {exc}")
            self.finished_signal.emit(False, str(exc))


class MainWindow(QMainWindow):
    """Main desktop window for configuring and running local portal-to-sheet syncs."""

    def __init__(self, config: Optional[AppConfig] = None) -> None:
        super().__init__()
        self.config = config if config is not None else AppConfig.load()
        self._thread: Optional[QThread] = None
        self._worker: Optional[SyncWorker] = None
        self._action_buttons: list[QPushButton] = []
        self._filter_rules: list[FilterRule] = []

        self.setWindowTitle("Crizac -> Google Sheets Sync (Local)")
        self.setMinimumSize(820, 740)
        self._build_ui()
        self._populate_from_config(self.config)
        self._load_filters_into_ui(self.config.filter_rules_file)
        self._append_log(f"Loaded local config from: {self.config.env_file}")

    def _build_ui(self) -> None:
        central = QWidget()
        root_layout = QVBoxLayout(central)
        root_layout.setContentsMargins(14, 14, 14, 14)
        root_layout.setSpacing(10)

        header = QLabel(
            "All credentials, filter rules, and service account keys stay strictly on your machine."
        )
        header.setStyleSheet("color: #6b7280; font-size: 12px;")
        root_layout.addWidget(header)

        tabs = QTabWidget()
        tabs.addTab(self._build_portal_tab(), "1. Portal & Download")
        tabs.addTab(self._build_sheets_tab(), "2. Google Sheets")
        tabs.addTab(self._build_selectors_tab(), "3. Advanced Selectors")
        tabs.addTab(self._build_filters_tab(), "4. Filters")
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
        self.log_output.setMinimumHeight(180)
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
        self.headless_check.setToolTip("Keep unchecked while testing or when Crizac asks for Security check.")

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
        self.sheet_id_edit.setPlaceholderText("Paste Google Sheet ID or full https://docs.google.com/spreadsheets/d/... URL")

        self.worksheet_edit = QLineEdit()

        self.sync_mode_combo = QComboBox()
        self.sync_mode_combo.addItems(list(VALID_SYNC_MODES))
        self.sync_mode_combo.currentTextChanged.connect(self._on_sync_mode_changed)

        self.upsert_key_edit = QLineEdit()
        self.upsert_key_edit.setPlaceholderText("Column header used to match existing rows (e.g. CAMS ID)")

        form.addRow("Service Account JSON:", sa_row)
        form.addRow("Google Sheet ID / URL:", self.sheet_id_edit)
        form.addRow("Worksheet Tab Name:", self.worksheet_edit)
        form.addRow("Sync Mode:", self.sync_mode_combo)
        form.addRow("Upsert Key Column:", self.upsert_key_edit)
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

    def _build_filters_tab(self) -> QWidget:
        tab = QWidget()
        layout = QVBoxLayout(tab)
        layout.setSpacing(8)

        file_row = QHBoxLayout()
        self.filter_file_edit = QLineEdit()
        browse_btn = QPushButton("Browse...")
        browse_btn.clicked.connect(self._browse_filter_file)
        load_presets_btn = QPushButton("Load Presets")
        load_presets_btn.clicked.connect(self._on_load_filter_presets)
        file_row.addWidget(QLabel("Filters JSON:"))
        file_row.addWidget(self.filter_file_edit)
        file_row.addWidget(browse_btn)
        file_row.addWidget(load_presets_btn)
        layout.addLayout(file_row)

        self.filter_list = QListWidget()
        self.filter_list.itemChanged.connect(self._on_filter_item_toggled)
        layout.addWidget(self.filter_list, stretch=1)

        # Quick rule builder (supports 1 primary condition + optional 2nd AND condition)
        builder = QGroupBox("Add Filter Rule")
        b_layout = QVBoxLayout(builder)

        top_row = QHBoxLayout()
        self.rule_name_edit = QLineEdit()
        self.rule_name_edit.setPlaceholderText("Rule name (e.g. Ignore Case Closed in September)")
        self.rule_action_combo = QComboBox()
        self.rule_action_combo.addItems(list(VALID_ACTIONS))
        top_row.addWidget(QLabel("Name:"))
        top_row.addWidget(self.rule_name_edit, stretch=1)
        top_row.addWidget(QLabel("Action:"))
        top_row.addWidget(self.rule_action_combo)
        b_layout.addLayout(top_row)

        self.cond1_col, self.cond1_op, self.cond1_val = self._make_condition_row()
        b_layout.addLayout(self._wrap_cond_row("Condition 1:", self.cond1_col, self.cond1_op, self.cond1_val))

        self.cond2_col, self.cond2_op, self.cond2_val = self._make_condition_row()
        self.cond2_val.setPlaceholderText("Optional 2nd AND value (leave blank for single-condition rule)")
        b_layout.addLayout(self._wrap_cond_row("AND Condition 2:", self.cond2_col, self.cond2_op, self.cond2_val))

        btn_row = QHBoxLayout()
        add_rule_btn = QPushButton("Add Rule")
        add_rule_btn.clicked.connect(self._on_add_filter_rule)
        remove_rule_btn = QPushButton("Remove Selected")
        remove_rule_btn.clicked.connect(self._on_remove_filter_rule)
        save_filters_btn = QPushButton("Save Filters")
        save_filters_btn.clicked.connect(self._on_save_filters)
        preview_filters_btn = QPushButton("Preview on File...")
        preview_filters_btn.clicked.connect(self._on_preview_filters)
        self._action_buttons.append(preview_filters_btn)

        btn_row.addWidget(add_rule_btn)
        btn_row.addWidget(remove_rule_btn)
        btn_row.addStretch()
        btn_row.addWidget(save_filters_btn)
        btn_row.addWidget(preview_filters_btn)
        b_layout.addLayout(btn_row)

        layout.addWidget(builder)
        return tab

    def _make_condition_row(self) -> tuple[QComboBox, QComboBox, QLineEdit]:
        col_combo = QComboBox()
        col_combo.setEditable(True)
        col_combo.addItems(list(COMMON_CRIZAC_COLUMNS))

        op_combo = QComboBox()
        op_combo.addItems(list(VALID_OPERATORS))

        val_edit = QLineEdit()
        val_edit.setPlaceholderText("Value (comma-separated for in_list / not_in_list)")
        return col_combo, op_combo, val_edit

    def _wrap_cond_row(
        self, label: str, col_combo: QComboBox, op_combo: QComboBox, val_edit: QLineEdit
    ) -> QHBoxLayout:
        row = QHBoxLayout()
        row.addWidget(QLabel(label))
        row.addWidget(col_combo)
        row.addWidget(op_combo)
        row.addWidget(val_edit, stretch=1)
        return row

    def _populate_from_config(self, cfg: AppConfig) -> None:
        self.portal_url_edit.setText(cfg.portal_url)
        self.username_edit.setText(cfg.portal_username)
        self.password_edit.setText(cfg.portal_password)
        self.export_url_edit.setText(cfg.export_page_url)
        self.download_dir_edit.setText(str(cfg.download_dir))
        self.excel_sheet_edit.setText(cfg.excel_sheet_name)
        self.headless_check.setChecked(cfg.headless)
        self.filter_file_edit.setText(str(cfg.filter_rules_file))

        self.sa_file_edit.setText(str(cfg.service_account_file))
        self.sheet_id_edit.setText(cfg.google_sheet_id)
        self.worksheet_edit.setText(cfg.google_worksheet_name)
        self.sync_mode_combo.setCurrentText(cfg.sync_mode)
        self.upsert_key_edit.setText(cfg.upsert_key_column)
        self._on_sync_mode_changed(cfg.sync_mode)

        self.username_sel_edit.setText(cfg.username_selector)
        self.password_sel_edit.setText(cfg.password_selector)
        self.submit_sel_edit.setText(cfg.submit_selector)
        self.export_btn_sel_edit.setText(cfg.export_button_selector)

    def _collect_config(self) -> AppConfig:
        base_env = self.config.env_file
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
            filter_rules_file=Path(self.filter_file_edit.text().strip() or "filters.json").expanduser(),
            service_account_file=Path(self.sa_file_edit.text().strip() or "credentials/service_account.json").expanduser(),
            google_sheet_id=self.sheet_id_edit.text().strip(),
            google_worksheet_name=self.worksheet_edit.text().strip() or "Sheet1",
            sync_mode=self.sync_mode_combo.currentText(),
            upsert_key_column=self.upsert_key_edit.text().strip(),
            env_file=base_env,
        )

    def _load_filters_into_ui(self, path: Path) -> None:
        self._filter_rules = load_filter_rules(path)
        self._refresh_filter_list()

    def _refresh_filter_list(self) -> None:
        self.filter_list.blockSignals(True)
        self.filter_list.clear()
        for rule in self._filter_rules:
            cond_summary = " AND ".join(
                f"[{c.column}] {c.operator} '{c.value}'" for c in rule.conditions
            )
            item = QListWidgetItem(f"[{rule.action.upper()}] {rule.name}  —  {cond_summary}")
            item.setFlags(item.flags() | Qt.ItemFlag.ItemIsUserCheckable)
            item.setCheckState(Qt.CheckState.Checked if rule.enabled else Qt.CheckState.Unchecked)
            self.filter_list.addItem(item)
        self.filter_list.blockSignals(False)

    def _on_filter_item_toggled(self, item: QListWidgetItem) -> None:
        row = self.filter_list.row(item)
        if 0 <= row < len(self._filter_rules):
            self._filter_rules[row].enabled = item.checkState() == Qt.CheckState.Checked

    def _on_load_filter_presets(self) -> None:
        preset_path = get_bundle_dir() / "filters.example.json"
        if not preset_path.exists():
            QMessageBox.warning(self, "Missing Presets", f"Presets file not found: {preset_path}")
            return
        self._filter_rules = load_filter_rules(preset_path)
        self._refresh_filter_list()
        self._append_log("Loaded preset filter rules (unchecked by default — check rules you want and click Save Filters).")

    def _on_add_filter_rule(self) -> None:
        col1 = self.cond1_col.currentText().strip()
        op1 = self.cond1_op.currentText().strip()
        val1 = self.cond1_val.text().strip()
        if not col1 or (op1 not in ("is_empty", "is_not_empty") and not val1):
            QMessageBox.warning(self, "Invalid Rule", "Condition 1 requires a column and value.")
            return

        conditions = [FilterCondition(column=col1, operator=op1, value=val1)]
        val2 = self.cond2_val.text().strip()
        op2 = self.cond2_op.currentText().strip()
        col2 = self.cond2_col.currentText().strip()
        if col2 and (val2 or op2 in ("is_empty", "is_not_empty")):
            conditions.append(FilterCondition(column=col2, operator=op2, value=val2))

        name = self.rule_name_edit.text().strip() or f"{self.rule_action_combo.currentText()} {col1}"
        rule = FilterRule(
            name=name,
            action=self.rule_action_combo.currentText(),
            enabled=True,
            conditions=conditions,
        )
        self._filter_rules.append(rule)
        self._refresh_filter_list()
        self.rule_name_edit.clear()
        self.cond1_val.clear()
        self.cond2_val.clear()

    def _on_remove_filter_rule(self) -> None:
        row = self.filter_list.currentRow()
        if 0 <= row < len(self._filter_rules):
            self._filter_rules.pop(row)
            self._refresh_filter_list()

    def _on_save_filters(self) -> None:
        path = Path(self.filter_file_edit.text().strip() or "filters.json").expanduser()
        save_filter_rules(path, self._filter_rules)
        self._append_log(f"Saved {len(self._filter_rules)} filter rule(s) to {path}")

    def _on_preview_filters(self) -> None:
        selected, _ = QFileDialog.getOpenFileName(
            self,
            "Select Excel or CSV File to Preview Filters",
            str(self._collect_config().download_dir),
            "Spreadsheets (*.xlsx *.xlsm *.xls *.csv)",
        )
        if not selected:
            return
        self._on_save_filters()
        cfg = self._collect_config()
        file_path = Path(selected)

        def task(log: Callable[[str], None]) -> str:
            res = preview_local_filters(cfg, file_path, log=log)
            return f"Preview: {res.total_rows} total -> {res.excluded_rows} excluded -> {res.kept_rows} kept."

        self._start_background_task(task)

    def _toggle_password_visibility(self, checked: bool) -> None:
        self.password_edit.setEchoMode(
            QLineEdit.EchoMode.Normal if checked else QLineEdit.EchoMode.Password
        )
        self.show_pwd_btn.setText("Hide" if checked else "Show")

    def _on_sync_mode_changed(self, mode: str) -> None:
        self.upsert_key_edit.setEnabled(mode == "upsert")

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

    def _browse_filter_file(self) -> None:
        selected, _ = QFileDialog.getOpenFileName(
            self,
            "Select Filter Rules JSON",
            "",
            "JSON Files (*.json)",
        )
        if selected:
            self.filter_file_edit.setText(selected)
            self._load_filters_into_ui(Path(selected))

    def _append_log(self, message: str) -> None:
        timestamp = datetime.now().strftime("%H:%M:%S")
        self.log_output.appendPlainText(f"[{timestamp}] {message}")

    def _set_busy(self, busy: bool) -> None:
        for btn in self._action_buttons:
            btn.setEnabled(not busy)

    def _start_background_task(self, task: Callable[[Callable[[str], None]], str]) -> None:
        if self._thread is not None and self._thread.isRunning():
            QMessageBox.warning(self, "Busy", "A task is already running.")
            return

        self._set_busy(True)
        self._thread = QThread(self)
        self._worker = SyncWorker(task)
        self._worker.moveToThread(self._thread)
        self._thread.started.connect(self._worker.run)
        self._worker.log_signal.connect(self._append_log, Qt.ConnectionType.QueuedConnection)
        self._worker.finished_signal.connect(self._on_task_finished, Qt.ConnectionType.QueuedConnection)
        self._worker.finished_signal.connect(self._thread.quit)
        self._thread.finished.connect(self._worker.deleteLater)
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
        cfg = self._collect_config()
        saved_path = cfg.save()
        self.config = AppConfig.load(saved_path)
        self._append_log(f"Saved local config to {saved_path} (permissions set to owner-only).")

    def _on_test_sheets(self) -> None:
        cfg = self._collect_config()

        def task(log: Callable[[str], None]) -> str:
            info = test_sheets_connection(cfg, log=log)
            return f"Connected to '{info['spreadsheet_title']}'."

        self._start_background_task(task)

    def _on_test_download(self) -> None:
        cfg = self._collect_config()

        def task(log: Callable[[str], None]) -> str:
            downloaded = download_portal_excel(cfg, log=log)
            return f"Downloaded Excel file to {downloaded}"

        self._start_background_task(task)

    def _on_sync_local_file(self) -> None:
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

        def task(log: Callable[[str], None]) -> str:
            summary = sync_local_file(cfg, file_path, log=log)
            return (
                f"Updated '{summary.spreadsheet_title}' -> '{summary.worksheet_title}' "
                f"({summary.rows_written} rows)."
            )

        self._start_background_task(task)

    def _on_run_full_sync(self) -> None:
        cfg = self._collect_config()

        def task(log: Callable[[str], None]) -> str:
            downloaded, summary = run_full_sync(cfg, log=log)
            return (
                f"Downloaded {downloaded.name} and updated '{summary.spreadsheet_title}' "
                f"-> '{summary.worksheet_title}' ({summary.rows_written} rows)."
            )

        self._start_background_task(task)


def launch_gui() -> int:
    """Start the PySide6 desktop application."""
    app = QApplication(sys.argv)
    app.setApplicationName("Crizac Sheet Sync")
    window = MainWindow()
    window.show()
    return app.exec()
