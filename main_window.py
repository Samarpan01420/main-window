from __future__ import annotations

from datetime import date, datetime, time
from pathlib import Path
from sqlalchemy import select
from sqlalchemy.orm import Session, joinedload
from PySide6.QtCore import QDate, QTimer, Qt
from PySide6.QtWidgets import (
    QComboBox, QDateEdit, QDoubleSpinBox, QFormLayout, QHBoxLayout, QLabel,
    QLineEdit, QMainWindow, QMessageBox, QPushButton, QTabWidget, QTableWidget,
    QTableWidgetItem, QVBoxLayout, QWidget, QInputDialog, QGroupBox, QGridLayout,
    QTextEdit, QHeaderView, QFileDialog, QSplitter,
)

from ..config import AppConfig
from ..models import CorrectionRequest, DailyEntry, Employee, LeaveEntry, SOW, Task, Workgroup, utcnow
from ..services.task_service import TaskService, TaskValidationError, OverrunConfirmationRequired
from ..services.correction_service import CorrectionService
from ..services.analytics_service import AnalyticsService
from ..services.admin_service import AdminService
from ..services.legacy_parser import LegacyParser
from openpyxl import load_workbook
from ..services.excel_exporter import ExcelExporter, ExcelExportError
from ..services.outlook_service import OutlookService, OutlookUnavailable
from ..services.sync_state import mark_workbook_dirty, workbook_sync_status
from .dialogs import CorrectionDialog, RejectReasonDialog


MANAGER_ROLES = {"MANAGER", "ADMIN", "ADMINISTRATOR"}
ADMIN_ROLES = {"ADMIN", "ADMINISTRATOR"}
REVIEW_ROLES = MANAGER_ROLES | {"TEAM LEAD"}


def make_table(headers: list[str]) -> QTableWidget:
    table = QTableWidget(0, len(headers))
    table.setHorizontalHeaderLabels(headers)
    table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeToContents)
    table.horizontalHeader().setStretchLastSection(True)
    table.setAlternatingRowColors(True)
    table.setSelectionBehavior(QTableWidget.SelectRows)
    table.setEditTriggers(QTableWidget.NoEditTriggers)
    return table


def put(table: QTableWidget, row: int, col: int, value, key=None) -> None:
    item = QTableWidgetItem("" if value is None else str(value))
    if key is not None:
        item.setData(Qt.UserRole, key)
    table.setItem(row, col, item)


class MainWindow(QMainWindow):
    def __init__(self, session: Session, employee: Employee, config: AppConfig):
        super().__init__()
        self.session = session
        self.employee = employee
        self.config = config
        self.task_service = TaskService(session)
        self.correction_service = CorrectionService(session)
        self.admin_service = AdminService(session)
        self.setWindowTitle(f"PULSE | {employee.display_name} | {employee.workgroup.name}")
        self.resize(1280, 820)
        self.setMinimumSize(1000, 680)
        self.tabs = QTabWidget()
        self.setCentralWidget(self.tabs)
        self._build_work_tab()
        self._build_history_tab()
        self._build_leave_tab()
        if employee.role.upper() in REVIEW_ROLES:
            self._build_corrections_tab()
        if employee.role.upper() in MANAGER_ROLES or employee.role.upper() == "TEAM LEAD":
            self._build_manager_tab()
        if employee.role.upper() in ADMIN_ROLES:
            self._build_admin_tab()
        self.statusBar().showMessage(
            f"Signed in as {employee.display_name} · {employee.role} · {employee.workgroup.name}"
        )
        QTimer.singleShot(350, self._startup_continuation_prompt)

    def _build_work_tab(self) -> None:
        page = QWidget()
        layout = QVBoxLayout(page)

        heading = QLabel("Daily work entry")
        heading.setObjectName("pageTitle")
        layout.addWidget(heading)
        hint = QLabel(
            "Log each task independently. Put a task on hold when work pauses, "
            "then resume it when you are ready to continue."
        )
        hint.setObjectName("muted")
        layout.addWidget(hint)

        form_box = QGroupBox("Task details")
        form = QFormLayout(form_box)
        self.task_selector = QComboBox()
        self.task_selector.currentIndexChanged.connect(self._task_selection_changed)
        self.task_name = QLineEdit()
        self.task_name.setPlaceholderText("Example: Aircraft component inspection")
        self.sow_combo = QComboBox()
        self._reload_sow_combo()
        self.estimate = QDoubleSpinBox()
        self.estimate.setRange(0.25, 10000)
        self.estimate.setDecimals(2)
        self.estimate.setSingleStep(0.5)
        self.estimate.setValue(8)
        self.work_date = QDateEdit(calendarPopup=True)
        self.work_date.setDisplayFormat("dd-MMM-yyyy")
        self.work_date.setDate(QDate.currentDate())
        self.daily_hours = QDoubleSpinBox()
        self.daily_hours.setRange(0.25, 24)
        self.daily_hours.setDecimals(2)
        self.daily_hours.setSingleStep(0.5)
        self.daily_hours.setValue(8)
        self.preview_label = QLabel("Enter an estimate and today's hours to preview progress.")
        self.preview_label.setObjectName("preview")
        self.estimate.valueChanged.connect(self._update_preview)
        self.daily_hours.valueChanged.connect(self._update_preview)

        self.task_selector.addItem("+ New task", None)
        form.addRow("Continue an active task", self.task_selector)
        form.addRow("Task name", self.task_name)
        form.addRow("SOW", self.sow_combo)
        form.addRow("Estimated hours", self.estimate)
        form.addRow("Work date", self.work_date)
        form.addRow("Hours worked today", self.daily_hours)
        form.addRow("Calculation preview", self.preview_label)
        layout.addWidget(form_box)

        actions = QHBoxLayout()
        self.save_task_button = QPushButton("Save daily entry")
        self.save_task_button.setObjectName("primaryButton")
        self.save_task_button.clicked.connect(self._save_task)
        self.refresh_task_button = QPushButton("Refresh task lists")
        self.refresh_task_button.clicked.connect(self._refresh_open_tasks)
        self.hold_task_button = QPushButton("Put selected task on hold")
        self.hold_task_button.clicked.connect(self._hold_selected_task)
        self.resume_task_button = QPushButton("Resume selected held task")
        self.resume_task_button.clicked.connect(self._resume_selected_task)
        self.complete_task_button = QPushButton("Mark selected task completed")
        self.complete_task_button.clicked.connect(self._complete_selected_task)
        for button in (
            self.save_task_button, self.refresh_task_button, self.hold_task_button,
            self.resume_task_button, self.complete_task_button,
        ):
            actions.addWidget(button)
        actions.addStretch()
        layout.addLayout(actions)

        splitter = QSplitter(Qt.Vertical)
        active_panel = QWidget()
        active_layout = QVBoxLayout(active_panel)
        active_layout.setContentsMargins(0, 0, 0, 0)
        active_layout.addWidget(QLabel("Active tasks"))
        self.open_tasks_table = make_table([
            "Task", "SOW", "Estimate", "Cumulative effort", "Latest remaining", "Status"
        ])
        active_layout.addWidget(self.open_tasks_table)
        held_panel = QWidget()
        held_layout = QVBoxLayout(held_panel)
        held_layout.setContentsMargins(0, 0, 0, 0)
        held_layout.addWidget(QLabel("Tasks on hold"))
        self.held_tasks_table = make_table([
            "Task", "SOW", "Estimate", "Cumulative effort", "Latest remaining", "Status"
        ])
        held_layout.addWidget(self.held_tasks_table)
        splitter.addWidget(active_panel)
        splitter.addWidget(held_panel)
        splitter.setStretchFactor(0, 3)
        splitter.setStretchFactor(1, 2)
        layout.addWidget(splitter, 1)

        self.held_tasks_table.itemSelectionChanged.connect(self._held_task_selection_changed)
        self.tabs.addTab(page, "My Work")
        self._refresh_open_tasks()

    def _build_history_tab(self) -> None:
        page = QWidget()
        layout = QVBoxLayout(page)
        title = QLabel("My submitted history")
        title.setObjectName("pageTitle")
        layout.addWidget(title)
        layout.addWidget(QLabel("Select one of your entries to request a controlled correction."))
        self.history_table = make_table(["Date", "Task", "SOW", "Daily hours", "Cumulative", "Act", "Rem", "Correction status", "Entry ID"])
        self.history_table.setColumnHidden(8, True)
        layout.addWidget(self.history_table, 1)
        buttons = QHBoxLayout()
        correct = QPushButton("Request correction for selected entry")
        correct.clicked.connect(self._request_correction)
        refresh = QPushButton("Refresh history")
        refresh.clicked.connect(self._refresh_history)
        buttons.addWidget(correct)
        buttons.addWidget(refresh)
        buttons.addStretch()
        layout.addLayout(buttons)
        self.tabs.addTab(page, "My History")
        self._refresh_history()

    def _build_leave_tab(self) -> None:
        page = QWidget()
        layout = QVBoxLayout(page)
        title = QLabel("Leave, training and availability")
        title.setObjectName("pageTitle")
        layout.addWidget(title)
        form_box = QGroupBox("Non-task entry")
        form = QFormLayout(form_box)
        self.leave_date = QDateEdit(calendarPopup=True)
        self.leave_date.setDisplayFormat("dd-MMM-yyyy")
        self.leave_date.setDate(QDate.currentDate())
        self.leave_category = QComboBox()
        self.leave_category.addItems(["Leave", "Half Day", "Training", "PTO", "OOO", "Holiday", "Other"])
        self.half_day = QComboBox()
        self.half_day.addItems(["First Half", "Second Half"])
        self.half_day.setVisible(False)
        self.leave_category.currentTextChanged.connect(self._leave_category_changed)
        self.half_day.currentTextChanged.connect(self._half_day_changed)
        self.leave_notes = QTextEdit()
        self.leave_notes.setMaximumHeight(90)
        self.leave_notes.setPlaceholderText("Optional comments")
        self.leave_start = QLineEdit(self.config.working_hours.get("start", "09:00"))
        self.leave_end = QLineEdit(self.config.working_hours.get("end", "18:00"))
        form.addRow("Date", self.leave_date)
        form.addRow("Category", self.leave_category)
        form.addRow("Half-day period", self.half_day)
        form.addRow("Start time (HH:MM)", self.leave_start)
        form.addRow("End time (HH:MM)", self.leave_end)
        form.addRow("Notes", self.leave_notes)
        layout.addWidget(form_box)
        save = QPushButton("Save non-task entry")
        save.setObjectName("primaryButton")
        save.clicked.connect(self._save_leave)
        layout.addWidget(save)
        layout.addStretch()
        self.tabs.addTab(page, "Leave / Training")

    def _build_corrections_tab(self) -> None:
        page = QWidget()
        layout = QVBoxLayout(page)
        title = QLabel("Correction review")
        title.setObjectName("pageTitle")
        layout.addWidget(title)
        self.corrections_table = make_table(["Requested", "Employee ID", "Entry ID", "Reason", "Proposed values", "Correction ID"])
        self.corrections_table.setColumnHidden(5, True)
        layout.addWidget(self.corrections_table, 1)
        buttons = QHBoxLayout()
        approve = QPushButton("Approve selected")
        approve.clicked.connect(self._approve_correction)
        reject = QPushButton("Reject selected")
        reject.clicked.connect(self._reject_correction)
        refresh = QPushButton("Refresh requests")
        refresh.clicked.connect(self._refresh_corrections)
        buttons.addWidget(approve)
        buttons.addWidget(reject)
        buttons.addWidget(refresh)
        buttons.addStretch()
        layout.addLayout(buttons)
        self.tabs.addTab(page, "Corrections")
        self._refresh_corrections()

    def _build_manager_tab(self) -> None:
        page = QWidget()
        layout = QVBoxLayout(page)
        title = QLabel("PULSE Insights")
        title.setObjectName("pageTitle")
        layout.addWidget(title)
        self.workbook_sync_label = QLabel("Workbook status: checking…")
        self.workbook_sync_label.setObjectName("muted")
        layout.addWidget(self.workbook_sync_label)
        filters = QHBoxLayout()
        self.manager_group = QComboBox()
        if self.employee.role.upper() in MANAGER_ROLES:
            self.manager_group.addItem("All workgroups", None)
            groups = list(self.session.scalars(select(Workgroup).where(Workgroup.active.is_(True)).order_by(Workgroup.name)))
        else:
            groups = [self.employee.workgroup]
        for group in groups:
            self.manager_group.addItem(group.name, group.id)
        self.manager_employee = QComboBox()
        self.manager_employee.addItem("All employees", None)
        self._reload_manager_employee_filter()
        self.manager_group.currentIndexChanged.connect(self._reload_manager_employee_filter)
        self.manager_sow = QComboBox()
        self.manager_sow.addItem("All SOWs", None)
        for sow in self.session.scalars(select(SOW).where(SOW.active.is_(True)).order_by(SOW.id)):
            self.manager_sow.addItem(f"{sow.id} · {sow.name}", sow.id)
        self.manager_start = QDateEdit(calendarPopup=True)
        self.manager_start.setDate(QDate.currentDate().addDays(-30))
        self.manager_end = QDateEdit(calendarPopup=True)
        self.manager_end.setDate(QDate.currentDate())
        refresh = QPushButton("Refresh analytics")
        refresh.clicked.connect(self._refresh_manager)
        export = QPushButton("Export Excel workbook")
        export.clicked.connect(self._export_excel)
        refresh_workbook = QPushButton("Refresh master workbook")
        refresh_workbook.clicked.connect(lambda: self._sync_excel(show_success=True))
        if not self.config.demo_mode and self.employee.role.upper() not in MANAGER_ROLES:
            refresh_workbook.setVisible(False)
            export.setVisible(False)
        filters.addWidget(QLabel("Workgroup")); filters.addWidget(self.manager_group)
        filters.addWidget(QLabel("Employee")); filters.addWidget(self.manager_employee)
        filters.addWidget(QLabel("SOW")); filters.addWidget(self.manager_sow)
        filters.addWidget(QLabel("From")); filters.addWidget(self.manager_start)
        filters.addWidget(QLabel("To")); filters.addWidget(self.manager_end)
        filters.addWidget(refresh); filters.addWidget(refresh_workbook); filters.addWidget(export)
        layout.addLayout(filters)
        self.kpi_labels = {}
        kpi_grid = QGridLayout()
        for i, label in enumerate(["Tasks", "Actual effort (hrs)", "Overrun tasks", "Missing employee-days", "Leave entries", "Pending corrections"]):
            value = QLabel("0")
            value.setObjectName("kpiValue")
            caption = QLabel(label)
            caption.setObjectName("muted")
            box = QGroupBox()
            box_layout = QVBoxLayout(box)
            box_layout.addWidget(value)
            box_layout.addWidget(caption)
            kpi_grid.addWidget(box, 0, i)
            self.kpi_labels[label] = value
        layout.addLayout(kpi_grid)
        layout.addWidget(QLabel("Daily task detail"))
        self.manager_detail = make_table(["Date", "Employee", "Workgroup", "Task ID", "Task", "SOW", "Est", "Today", "Cumulative", "Act", "Rem"])
        layout.addWidget(self.manager_detail, 1)
        self.sow_summary_table = make_table(["SOW ID", "SOW Name", "Actual effort (hrs)"])
        layout.addWidget(QLabel("SOW effort summary"))
        layout.addWidget(self.sow_summary_table)
        layout.addWidget(QLabel("Leave and training detail"))
        self.manager_leave_table = make_table(["Date", "Employee", "Workgroup", "Category", "Half Day", "Start", "End", "Notes"])
        layout.addWidget(self.manager_leave_table)
        self.tabs.addTab(page, "Manager")
        self._build_parser_tab()
        self._refresh_manager()

    def _build_admin_tab(self) -> None:
        page = QWidget()
        layout = QVBoxLayout(page)
        title = QLabel("Administration")
        title.setObjectName("pageTitle")
        layout.addWidget(title)
        form_box = QGroupBox("Add employee")
        form = QFormLayout(form_box)
        self.new_emp_id = QLineEdit()
        self.new_emp_username = QLineEdit()
        self.new_emp_name = QLineEdit()
        self.new_emp_group = QComboBox()
        for group in self.session.scalars(select(Workgroup).where(Workgroup.active.is_(True)).order_by(Workgroup.name)):
            self.new_emp_group.addItem(group.name, group.id)
        self.new_emp_role = QComboBox()
        self.new_emp_role.addItems(["Employee", "Team Lead", "Manager", "Administrator"])
        form.addRow("Employee ID", self.new_emp_id)
        form.addRow("Windows username", self.new_emp_username)
        form.addRow("Display name", self.new_emp_name)
        form.addRow("Workgroup", self.new_emp_group)
        form.addRow("Role", self.new_emp_role)
        add = QPushButton("Add employee")
        add.clicked.connect(self._add_employee)
        form.addRow(add)
        layout.addWidget(form_box)
        employee_box = QGroupBox("Employee registry and access roles")
        employee_layout = QVBoxLayout(employee_box)
        self.employee_registry = make_table(["Employee ID", "Windows username", "Display name", "Workgroup", "Role", "Active"])
        employee_registry_actions = QHBoxLayout()
        change_role = QPushButton("Change selected role")
        change_role.clicked.connect(self._change_employee_role)
        deactivate = QPushButton("Deactivate selected employee")
        deactivate.clicked.connect(self._deactivate_employee)
        employee_registry_actions.addWidget(change_role); employee_registry_actions.addWidget(deactivate); employee_registry_actions.addStretch()
        employee_layout.addWidget(self.employee_registry)
        employee_layout.addLayout(employee_registry_actions)
        layout.addWidget(employee_box, 1)
        sow_box = QGroupBox("Edit SOW display names")
        sow_layout = QVBoxLayout(sow_box)
        self.sow_admin_table = make_table(["SOW ID", "Display name", "Active"])
        self.sow_admin_table.setEditTriggers(QTableWidget.DoubleClicked | QTableWidget.EditKeyPressed)
        sow_layout.addWidget(self.sow_admin_table)
        save_sow = QPushButton("Save SOW names")
        save_sow.clicked.connect(self._save_sow_names)
        sow_layout.addWidget(save_sow)
        layout.addWidget(sow_box, 1)
        self.tabs.addTab(page, "Administration")
        self._refresh_sow_admin()
        self._refresh_employee_registry()

    def _reload_manager_sow_combo(self) -> None:
        if not hasattr(self, "manager_sow"):
            return
        current = self.manager_sow.currentData()
        self.manager_sow.clear()
        self.manager_sow.addItem("All SOWs", None)
        for sow in self.session.scalars(select(SOW).where(SOW.active.is_(True)).order_by(SOW.id)):
            self.manager_sow.addItem(f"{sow.id} · {sow.name}", sow.id)
        if current:
            index = self.manager_sow.findData(current)
            if index >= 0:
                self.manager_sow.setCurrentIndex(index)

    def _reload_sow_combo(self) -> None:
        self.sow_combo.clear()
        for sow in self.session.scalars(select(SOW).where(SOW.active.is_(True)).order_by(SOW.id)):
            self.sow_combo.addItem(f"{sow.id} · {sow.name}", sow.id)

    def _refresh_open_tasks(self) -> None:
        tasks = self.task_service.list_open_tasks(self.employee.id)
        held_tasks = self.task_service.list_held_tasks(self.employee.id)
        current = self.task_selector.currentData() if hasattr(self, "task_selector") else None

        self.task_selector.blockSignals(True)
        self.task_selector.clear()
        self.task_selector.addItem("+ New task", None)
        for task in tasks:
            self.task_selector.addItem(f"{task.task_name} · {task.sow.name}", task.id)
        if current:
            index = self.task_selector.findData(current)
            self.task_selector.setCurrentIndex(index if index >= 0 else 0)
        self.task_selector.blockSignals(False)

        self._populate_task_table(self.open_tasks_table, tasks)
        self._populate_task_table(self.held_tasks_table, held_tasks)
        self._task_selection_changed(self.task_selector.currentIndex())
        self._held_task_selection_changed()

    def _populate_task_table(self, table: QTableWidget, tasks: list[Task]) -> None:
        table.setRowCount(0)
        for task in tasks:
            rows = list(self.session.scalars(
                select(DailyEntry).where(DailyEntry.task_id == task.id)
                .order_by(DailyEntry.work_date, DailyEntry.submitted_at)
            ))
            latest = rows[-1] if rows else None
            row = table.rowCount()
            table.insertRow(row)
            values = [
                task.task_name, task.sow.name, task.estimate_hours,
                latest.cumulative_effort if latest else 0,
                latest.remaining_hours if latest else task.estimate_hours,
                task.status,
            ]
            for column, value in enumerate(values):
                put(table, row, column, value, task.id if column == 0 else None)

    def _held_task_selection_changed(self) -> None:
        if not hasattr(self, "resume_task_button"):
            return
        self.resume_task_button.setEnabled(self.held_tasks_table.currentRow() >= 0)

    def _selected_task_id_from_table(self, table: QTableWidget) -> str | None:
        row = table.currentRow()
        if row < 0:
            return None
        item = table.item(row, 0)
        return item.data(Qt.UserRole) if item else None

    def _task_selection_changed(self, _index: int) -> None:
        task_id = self.task_selector.currentData()
        task = self.session.get(Task, task_id) if task_id else None
        existing = task is not None
        self.task_name.setReadOnly(existing)
        self.estimate.setReadOnly(existing)
        self.sow_combo.setEnabled(not existing)
        if task:
            self.task_name.setText(task.task_name)
            self.estimate.setValue(task.estimate_hours)
            idx = self.sow_combo.findData(task.sow_id)
            if idx >= 0:
                self.sow_combo.setCurrentIndex(idx)
        else:
            self.task_name.clear()
            self.estimate.setValue(8)
            self.sow_combo.setEnabled(True)
        self._update_preview()

    def _update_preview(self) -> None:
        task_id = self.task_selector.currentData() if hasattr(self, "task_selector") else None
        try:
            preview = self.task_service.preview(self.employee.id, self.estimate.value(), self.daily_hours.value(), task_id)
            self.preview_label.setText(
                f"Cumulative effort: {preview['cumulative_effort']:g} hrs · "
                f"Act: {preview['act_hours']:g} hrs · Rem: {preview['remaining_hours']:g} hrs"
            )
        except Exception:
            self.preview_label.setText("Enter valid estimate and daily hours.")

    def _save_task(self) -> None:
        qdate = self.work_date.date()
        day = date(qdate.year(), qdate.month(), qdate.day())
        task_id = self.task_selector.currentData()
        try:
            task, entry = self.task_service.save_entry(
                self.employee, self.task_name.text(), self.sow_combo.currentData(),
                self.estimate.value(), day, self.daily_hours.value(), task_id,
                confirm_overrun=False,
            )
        except OverrunConfirmationRequired as exc:
            answer = QMessageBox.question(
                self, "Confirm task overrun",
                f"This entry will exceed the estimate.\n\nEstimate: {exc.estimate:g} hrs\n"
                f"Projected total effort: {exc.projected_effort:g} hrs\n"
                f"Overrun: {exc.projected_overrun:g} hrs\n\nRecord the extra effort?",
                QMessageBox.Yes | QMessageBox.No,
            )
            if answer != QMessageBox.Yes:
                return
            try:
                task, entry = self.task_service.save_entry(
                    self.employee, self.task_name.text(), self.sow_combo.currentData(),
                    self.estimate.value(), day, self.daily_hours.value(), task_id,
                    confirm_overrun=True,
                )
            except Exception as second_exc:
                QMessageBox.critical(self, "Save failed", str(second_exc)); return
        except Exception as exc:
            QMessageBox.warning(self, "Unable to save", str(exc)); return
        self._sync_excel(show_success=False)
        QMessageBox.information(self, "Entry saved", f"Saved {task.task_name} for {day:%d-%b-%Y}.")
        self._refresh_open_tasks(); self._refresh_history(); self._refresh_manager_if_present()
        # Select the task just submitted so the next day can continue it without creating a duplicate task.
        idx = self.task_selector.findData(task.id)
        if idx >= 0:
            self.task_selector.setCurrentIndex(idx)

    def _startup_continuation_prompt(self) -> None:
        tasks = self.task_service.list_open_tasks(self.employee.id)
        if not tasks:
            return
        task = tasks[0]
        answer = QMessageBox.question(
            self, "Continue previous task?",
            f"Are you continuing your previous task:\n\n{task.task_name}?\n\n"
            "Yes will prefill the task details. You will only need to select the work date and enter today's hours.",
            QMessageBox.Yes | QMessageBox.No,
        )
        if answer == QMessageBox.Yes:
            idx = self.task_selector.findData(task.id)
            if idx >= 0:
                self.task_selector.setCurrentIndex(idx)
            self.daily_hours.setFocus()

    def _hold_selected_task(self) -> None:
        task_id = self.task_selector.currentData()
        if not task_id:
            QMessageBox.information(self, "Select a task", "Choose an active task first.")
            return
        task = self.session.get(Task, task_id)
        if not task:
            QMessageBox.warning(self, "Task unavailable", "The selected task no longer exists.")
            self._refresh_open_tasks()
            return
        answer = QMessageBox.question(
            self, "Put task on hold",
            f"Put this task on hold?\n\n{task.task_name}\n\n"
            "It will remain saved and will not appear in active task selection until resumed.",
            QMessageBox.Yes | QMessageBox.No,
        )
        if answer != QMessageBox.Yes:
            return
        try:
            self.task_service.hold_task(self.employee, task_id)
            self._refresh_open_tasks()
            self._refresh_manager_if_present()
            QMessageBox.information(
                self, "Task on hold", "Task saved as ON HOLD. Resume it when you are ready to continue."
            )
        except Exception as exc:
            QMessageBox.warning(self, "Unable to hold task", str(exc))

    def _resume_selected_task(self) -> None:
        task_id = self._selected_task_id_from_table(self.held_tasks_table)
        if not task_id:
            QMessageBox.information(
                self, "Select a held task", "Select a task from the Tasks on hold table first."
            )
            return
        task = self.session.get(Task, task_id)
        if not task:
            QMessageBox.warning(self, "Task unavailable", "The selected task no longer exists.")
            self._refresh_open_tasks()
            return
        answer = QMessageBox.question(
            self, "Resume task",
            f"Resume this task?\n\n{task.task_name}\n\n"
            "It will return to Active tasks and become available for daily entries.",
            QMessageBox.Yes | QMessageBox.No,
        )
        if answer != QMessageBox.Yes:
            return
        try:
            self.task_service.resume_task(self.employee, task_id)
            self._refresh_open_tasks()
            index = self.task_selector.findData(task_id)
            if index >= 0:
                self.task_selector.setCurrentIndex(index)
            self._refresh_manager_if_present()
            QMessageBox.information(self, "Task resumed", "Task moved back to Active tasks.")
        except Exception as exc:
            QMessageBox.warning(self, "Unable to resume task", str(exc))

    def _complete_selected_task(self) -> None:
        task_id = self.task_selector.currentData()
        if not task_id:
            QMessageBox.information(self, "Select a task", "Choose an open task first."); return
        if QMessageBox.question(self, "Complete task", "Mark this task completed? It will no longer appear in the startup continuation prompt.", QMessageBox.Yes | QMessageBox.No) != QMessageBox.Yes:
            return
        try:
            self.task_service.mark_completed(self.employee, task_id)
            self._refresh_open_tasks(); self._refresh_history(); self._refresh_manager_if_present()
            QMessageBox.information(self, "Task completed", "Task marked as completed.")
        except Exception as exc:
            QMessageBox.warning(self, "Unable to complete task", str(exc))

    def _build_parser_tab(self) -> None:
        page = QWidget()
        layout = QVBoxLayout(page)
        title = QLabel("Legacy Excel parser")
        title.setObjectName("pageTitle")
        layout.addWidget(title)
        layout.addWidget(QLabel("Load a legacy workbook, select the column containing free-text entries, and review parsed task fields."))
        controls = QHBoxLayout()
        self.parser_path = QLineEdit()
        self.parser_path.setPlaceholderText("Select legacy .xlsx or .xlsm file")
        browse = QPushButton("Browse")
        browse.clicked.connect(self._browse_parser_file)
        self.parser_sheet = QComboBox()
        self.parser_column = QLineEdit("D")
        self.parser_column.setMaximumWidth(65)
        self.parser_start_row = QDoubleSpinBox(); self.parser_start_row.setDecimals(0); self.parser_start_row.setRange(1, 100000); self.parser_start_row.setValue(2); self.parser_start_row.setMaximumWidth(90)
        parse = QPushButton("Parse selected column")
        parse.clicked.connect(self._parse_legacy_file)
        controls.addWidget(self.parser_path, 3); controls.addWidget(browse); controls.addWidget(QLabel("Sheet")); controls.addWidget(self.parser_sheet)
        controls.addWidget(QLabel("Column")); controls.addWidget(self.parser_column); controls.addWidget(QLabel("Start row")); controls.addWidget(self.parser_start_row); controls.addWidget(parse)
        layout.addLayout(controls)
        self.parser_results = make_table(["Confidence", "Task name", "Est", "Act", "Rem", "Review reasons", "Original input"])
        layout.addWidget(self.parser_results, 1)
        note = QLabel("Parser output is a review preview. Uncertain rows are never imported automatically.")
        note.setObjectName("muted")
        layout.addWidget(note)
        self.tabs.addTab(page, "Legacy Parser")

    def _browse_parser_file(self) -> None:
        path, _ = QFileDialog.getOpenFileName(self, "Select legacy Excel workbook", "", "Excel files (*.xlsx *.xlsm)")
        if not path:
            return
        self.parser_path.setText(path)
        try:
            wb = load_workbook(path, read_only=True, data_only=True, keep_vba=path.lower().endswith(".xlsm"))
            self.parser_sheet.clear(); self.parser_sheet.addItems(wb.sheetnames); wb.close()
        except Exception as exc:
            QMessageBox.warning(self, "Cannot open workbook", str(exc))

    def _parse_legacy_file(self) -> None:
        path = self.parser_path.text().strip()
        if not path:
            QMessageBox.information(self, "Select workbook", "Choose a legacy workbook first."); return
        try:
            column = self.parser_column.text().strip().upper()
            if not column.isalpha():
                raise ValueError("Column must be an Excel column letter, such as D.")
            parsed = LegacyParser().parse_workbook(path, self.parser_sheet.currentText() or None, column, int(self.parser_start_row.value()))
            self.parser_results.setRowCount(0)
            for result in parsed:
                r = self.parser_results.rowCount(); self.parser_results.insertRow(r)
                values = [result.confidence, result.task_name, result.estimated_hours, result.actual_or_capped_hours,
                          result.remaining_hours, "; ".join(result.review_reasons), result.original_text]
                for c, value in enumerate(values): put(self.parser_results, r, c, value)
            QMessageBox.information(self, "Parsing complete", f"Parsed {len(parsed)} candidate rows. Review flagged rows before any migration.")
        except Exception as exc:
            QMessageBox.warning(self, "Parser failed", str(exc))

    def _refresh_history(self) -> None:
        entries = self.task_service.list_employee_entries(self.employee.id)
        correction_rows = list(self.session.scalars(select(CorrectionRequest).where(
            CorrectionRequest.requester_employee_id == self.employee.id
        ).order_by(CorrectionRequest.requested_at.desc())))
        status_by_entry = {}
        for correction in correction_rows:
            status_by_entry.setdefault(correction.entry_id, correction.status)
        self.history_table.setRowCount(0)
        for entry in entries:
            r = self.history_table.rowCount(); self.history_table.insertRow(r)
            values = [entry.work_date, entry.task.task_name, entry.task.sow.name, entry.daily_hours,
                      entry.cumulative_effort, entry.act_hours, entry.remaining_hours,
                      status_by_entry.get(entry.id, "—"), entry.id]
            for c, value in enumerate(values): put(self.history_table, r, c, value)

    def _request_correction(self) -> None:
        row = self.history_table.currentRow()
        if row < 0:
            QMessageBox.information(self, "Select an entry", "Select one entry from your history first."); return
        entry_id = self.history_table.item(row, 8).text()
        entry = self.session.scalar(select(DailyEntry).options(joinedload(DailyEntry.task)).where(DailyEntry.id == entry_id))
        sows = list(self.session.scalars(select(SOW).where(SOW.active.is_(True)).order_by(SOW.id)))
        dialog = CorrectionDialog(entry, sows, self)
        if dialog.exec():
            try:
                self.correction_service.request(self.employee, entry.id, dialog.proposed, dialog.reason_text)
                QMessageBox.information(self, "Request submitted", "Your correction request has been sent for review.")
                self._refresh_history(); self._refresh_corrections_if_present()
            except Exception as exc:
                QMessageBox.warning(self, "Correction request failed", str(exc))

    def _leave_category_changed(self, category: str) -> None:
        is_half = category == "Half Day"
        self.half_day.setVisible(is_half)
        if is_half:
            hours = self.config.working_hours
            first = self.half_day.currentText() == "First Half"
            start = hours.get("first_half_start", "09:00") if first else hours.get("second_half_start", "14:00")
            end = hours.get("first_half_end", "13:00") if first else hours.get("second_half_end", "18:00")
            self.leave_start.setText(start); self.leave_end.setText(end)

    def _half_day_changed(self, _period: str) -> None:
        if self.leave_category.currentText() == "Half Day":
            self._leave_category_changed("Half Day")

    def _save_leave(self) -> None:
        try:
            start = time.fromisoformat(self.leave_start.text().strip())
            end = time.fromisoformat(self.leave_end.text().strip())
            if end <= start:
                raise ValueError("End time must be later than start time.")
        except ValueError as exc:
            QMessageBox.warning(self, "Invalid time", str(exc)); return
        qdate = self.leave_date.date()
        day = date(qdate.year(), qdate.month(), qdate.day())
        category = self.leave_category.currentText()
        half = self.half_day.currentText() if category == "Half Day" else None
        leave = LeaveEntry(
            id=__import__("uuid").uuid4().__str__(), employee_id=self.employee.id,
            workgroup_id=self.employee.workgroup_id, work_date=day, category=category,
            half_day=half, start_time=self.leave_start.text().strip(), end_time=self.leave_end.text().strip(),
            notes=self.leave_notes.toPlainText().strip(),
        )
        self.session.add(leave); mark_workbook_dirty(self.session); self.session.commit()
        self._sync_excel(show_success=False)
        QMessageBox.information(self, "Entry saved", "Your non-task entry has been recorded.")
        choices = ["No notification", "Manager calendar invite", "Team calendar invite",
                   "Manager + Team calendar invite", "Manager email draft", "Team email draft",
                   "Manager + Team email draft"]
        choice, ok = QInputDialog.getItem(self, "Outlook notification", "Choose notification:", choices, 0, False)
        if ok and choice != "No notification":
            self._create_outlook_draft(leave, choice)
        self.leave_notes.clear(); self._refresh_manager_if_present()

    def _create_outlook_draft(self, leave: LeaveEntry, choice: str) -> None:
        manager = self.config.outlook.get("manager_recipients", [])
        team = self.config.outlook.get("team_recipients", [])
        recipients = (manager if "Manager" in choice else []) + (team if "Team" in choice else [])
        if not recipients:
            QMessageBox.information(
                self, "Recipients not configured",
                "Add the selected manager/team recipients to your approved local configuration first.",
            )
            return
        body = (
            f"Employee: {self.employee.display_name}\nWorkgroup: {self.employee.workgroup.name}\n"
            f"Category: {leave.category}\nDate: {leave.work_date}\n"
            f"Period: {leave.start_time}–{leave.end_time}\nNotes: {leave.notes}"
        )
        subject = f"{leave.category}: {self.employee.display_name}"
        try:
            service = OutlookService()
            if "email draft" in choice.lower():
                service.create_email_draft(recipients, subject, body)
            else:
                service.create_calendar_draft(
                    recipients, subject, body, leave.work_date, leave.start_time, leave.end_time
                )
        except OutlookUnavailable as exc:
            if "email draft" not in choice.lower():
                try:
                    path = OutlookService.write_ics_draft(
                        subject, body, leave.work_date, leave.start_time, leave.end_time, recipients[0]
                    )
                    QMessageBox.warning(
                        self, "Outlook COM unavailable", f"{exc}\n\nCalendar file created: {path}"
                    )
                    return
                except Exception as fallback_exc:
                    QMessageBox.warning(self, "Outlook unavailable", f"{exc}\n\nFallback failed: {fallback_exc}")
                    return
            QMessageBox.warning(self, "Outlook unavailable", str(exc))

    def _refresh_corrections(self) -> None:
        if not hasattr(self, "corrections_table"):
            return
        items = self.correction_service.pending(self.employee)
        self.corrections_table.setRowCount(0)
        for correction in items:
            r = self.corrections_table.rowCount(); self.corrections_table.insertRow(r)
            values = [correction.requested_at, correction.requester_employee_id, correction.entry_id,
                      correction.reason, correction.proposed_values_json, correction.id]
            for c, value in enumerate(values): put(self.corrections_table, r, c, value)

    def _refresh_corrections_if_present(self) -> None:
        if hasattr(self, "corrections_table"):
            self._refresh_corrections()

    def _selected_correction_id(self) -> str | None:
        row = self.corrections_table.currentRow()
        return self.corrections_table.item(row, 5).text() if row >= 0 else None

    def _approve_correction(self) -> None:
        correction_id = self._selected_correction_id()
        if not correction_id:
            QMessageBox.information(self, "Select request", "Select a correction request."); return
        confirm_text = (
            "Apply the proposed values? The master workbook will refresh after approval."
            if not self.config.demo_mode and self.employee.role.upper() == "TEAM LEAD"
            else "Apply the proposed values and refresh the Excel workbook?"
        )
        if QMessageBox.question(self, "Approve correction", confirm_text, QMessageBox.Yes | QMessageBox.No) != QMessageBox.Yes:
            return
        try:
            self.correction_service.review(self.employee, correction_id, True)
            synced = self._sync_excel(show_success=False)
            message = (
                "Correction approved. Task calculations and the master workbook have been refreshed."
                if synced else
                "Correction approved. Task calculations are updated. The master workbook is marked for Manager refresh."
            )
            QMessageBox.information(self, "Approved", message)
            self._refresh_corrections(); self._refresh_history(); self._refresh_manager_if_present()
        except Exception as exc:
            QMessageBox.warning(self, "Approval failed", str(exc))

    def _reject_correction(self) -> None:
        correction_id = self._selected_correction_id()
        if not correction_id:
            QMessageBox.information(self, "Select request", "Select a correction request."); return
        dialog = RejectReasonDialog(self)
        if not dialog.exec():
            return
        try:
            self.correction_service.review(self.employee, correction_id, False, dialog.reason.toPlainText())
            self._refresh_corrections()
            QMessageBox.information(self, "Rejected", "Correction request rejected. The original entry remains unchanged.")
        except Exception as exc:
            QMessageBox.warning(self, "Rejection failed", str(exc))

    def _reload_manager_employee_filter(self) -> None:
        if not hasattr(self, "manager_employee"):
            return
        current = self.manager_employee.currentData()
        group_id = self.manager_group.currentData() if hasattr(self, "manager_group") else None
        if self.employee.role.upper() == "TEAM LEAD":
            group_id = self.employee.workgroup_id
        self.manager_employee.blockSignals(True)
        self.manager_employee.clear()
        self.manager_employee.addItem("All employees", None)
        query = select(Employee).where(Employee.active.is_(True))
        if group_id:
            query = query.where(Employee.workgroup_id == group_id)
        for member in self.session.scalars(query.order_by(Employee.display_name)):
            self.manager_employee.addItem(member.display_name, member.id)
        if current:
            index = self.manager_employee.findData(current)
            if index >= 0:
                self.manager_employee.setCurrentIndex(index)
        self.manager_employee.blockSignals(False)

    def _refresh_manager(self) -> None:
        if not hasattr(self, "manager_detail"):
            return
        start_q = self.manager_start.date(); end_q = self.manager_end.date()
        start = date(start_q.year(), start_q.month(), start_q.day())
        end = date(end_q.year(), end_q.month(), end_q.day())
        if end < start:
            QMessageBox.warning(self, "Invalid range", "End date must be on or after start date."); return
        group_id = self.manager_group.currentData()
        sow_id = self.manager_sow.currentData()
        employee_id = self.manager_employee.currentData()
        if self.employee.role.upper() == "TEAM LEAD":
            group_id = self.employee.workgroup_id
        dirty, change_version, exported_version, changed_at, exported_at = workbook_sync_status(self.session)
        if dirty:
            self.workbook_sync_label.setText(
                f"Workbook refresh required · data version {change_version}, exported version {exported_version}"
            )
        else:
            self.workbook_sync_label.setText(
                f"Workbook synchronized · version {exported_version} · last export: {exported_at or 'not yet exported'}"
            )
        service = AnalyticsService(self.session)
        holidays = [date.fromisoformat(value) for value in self.config.raw.get("holidays", [])]
        summary = service.team_summary(start, end, group_id, sow_id, holidays, employee_id)
        mapping = {"Tasks": summary["tasks"], "Actual effort (hrs)": summary["effort_hours"],
                   "Overrun tasks": summary["overrun_tasks"], "Missing employee-days": summary["missing_employee_days"],
                   "Leave entries": summary["leave_entries"], "Pending corrections": summary["pending_corrections"]}
        for label, value in mapping.items(): self.kpi_labels[label].setText(str(value))
        rows = service.detail_rows(start, end, group_id, sow_id, employee_id)
        self.manager_detail.setRowCount(0)
        for data in rows:
            r = self.manager_detail.rowCount(); self.manager_detail.insertRow(r)
            values = [data["date"], data["employee"], data["workgroup"], data["task_id"], data["task"],
                      data["sow"], data["estimate"], data["daily_hours"], data["cumulative"], data["act"], data["remaining"]]
            for c, value in enumerate(values): put(self.manager_detail, r, c, value)
        sow_rows = service.sow_summary(start, end, group_id, employee_id)
        self.sow_summary_table.setRowCount(0)
        for data in sow_rows:
            r = self.sow_summary_table.rowCount(); self.sow_summary_table.insertRow(r)
            for c, value in enumerate([data["sow_id"], data["sow_name"], data["effort_hours"]]): put(self.sow_summary_table, r, c, value)
        leave_rows = service.leave_rows(start, end, group_id, employee_id)
        self.manager_leave_table.setRowCount(0)
        for data in leave_rows:
            r = self.manager_leave_table.rowCount(); self.manager_leave_table.insertRow(r)
            values = [data["date"], data["employee"], data["workgroup"], data["category"],
                      data["half_day"], data["start"], data["end"], data["notes"]]
            for c, value in enumerate(values): put(self.manager_leave_table, r, c, value)

    def _refresh_manager_if_present(self) -> None:
        if hasattr(self, "manager_detail"):
            self._refresh_manager()

    def _export_excel(self) -> None:
        default = str(self.config.master_workbook_path)
        path, _ = QFileDialog.getSaveFileName(self, "Export PULSE workbook", default, "Excel workbook (*.xlsx *.xlsm)")
        if not path:
            return
        self._sync_excel(show_success=True, output_path=Path(path))

    def _sync_excel(self, show_success: bool = False, output_path: Path | None = None) -> bool:
        # In shared production mode, employee workstations write only to the central database.
        # A manager/admin performs the single-writer workbook refresh from the manager console.
        if not self.config.demo_mode and self.employee.role.upper() not in MANAGER_ROLES:
            self.statusBar().showMessage(
                "Saved to central records. Master Excel refresh is queued for a Manager.", 10000
            )
            return False
        try:
            exporter = ExcelExporter(self.session, self.config.workbook_template_path)
            result = exporter.export(output_path or self.config.master_workbook_path, self.config.tracker_year)
            self.statusBar().showMessage(f"Excel synchronized: {result}", 8000)
            if show_success:
                QMessageBox.information(self, "Excel synchronized", f"Workbook updated:\n{result}")
            return True
        except ExcelExportError as exc:
            self.statusBar().showMessage("Excel synchronization pending", 8000)
            QMessageBox.warning(self, "Excel synchronization pending", str(exc))
            return False

    def _add_employee(self) -> None:
        try:
            employee = self.admin_service.add_employee(
                self.new_emp_id.text(), self.new_emp_username.text(), self.new_emp_name.text(),
                self.new_emp_group.currentData(), self.new_emp_role.currentText(),
            )
            self.new_emp_id.clear(); self.new_emp_username.clear(); self.new_emp_name.clear()
            self._refresh_employee_registry()
            self._sync_excel(show_success=False)
            QMessageBox.information(self, "Employee added", f"{employee.display_name} was added to {employee.workgroup.name}.")
        except Exception as exc:
            QMessageBox.warning(self, "Unable to add employee", str(exc))

    def _refresh_employee_registry(self) -> None:
        if not hasattr(self, "employee_registry"):
            return
        employees = list(self.session.scalars(select(Employee).options(joinedload(Employee.workgroup)).order_by(Employee.display_name)))
        self.employee_registry.setRowCount(0)
        for employee in employees:
            r = self.employee_registry.rowCount(); self.employee_registry.insertRow(r)
            values = [employee.id, employee.windows_username, employee.display_name,
                      employee.workgroup.name, employee.role, "Active" if employee.active else "Inactive"]
            for c, value in enumerate(values): put(self.employee_registry, r, c, value)

    def _selected_employee_id(self) -> str | None:
        row = self.employee_registry.currentRow()
        return self.employee_registry.item(row, 0).text() if row >= 0 else None

    def _change_employee_role(self) -> None:
        employee_id = self._selected_employee_id()
        if not employee_id:
            QMessageBox.information(self, "Select employee", "Select an employee first."); return
        roles = ["Employee", "Team Lead", "Manager", "Administrator"]
        role, ok = QInputDialog.getItem(self, "Change access role", "New role:", roles, 0, False)
        if not ok:
            return
        try:
            employee = self.admin_service.update_employee_role(employee_id, role)
            self._refresh_employee_registry()
            QMessageBox.information(self, "Role updated", f"{employee.display_name} now has the {role} role. Their new permissions apply at next sign-in.")
        except Exception as exc:
            QMessageBox.warning(self, "Role update failed", str(exc))

    def _deactivate_employee(self) -> None:
        employee_id = self._selected_employee_id()
        if not employee_id:
            QMessageBox.information(self, "Select employee", "Select an employee first."); return
        if employee_id == self.employee.id:
            QMessageBox.warning(self, "Operation blocked", "You cannot deactivate the account currently signed in."); return
        if QMessageBox.question(self, "Deactivate employee", "Deactivate this account? Historical records will be retained.", QMessageBox.Yes | QMessageBox.No) != QMessageBox.Yes:
            return
        try:
            self.admin_service.deactivate_employee(employee_id)
            self._refresh_employee_registry(); self._sync_excel(show_success=False)
        except Exception as exc:
            QMessageBox.warning(self, "Deactivation failed", str(exc))

    def _refresh_sow_admin(self) -> None:
        if not hasattr(self, "sow_admin_table"):
            return
        items = list(self.session.scalars(select(SOW).order_by(SOW.id)))
        self.sow_admin_table.setRowCount(0)
        for sow in items:
            r = self.sow_admin_table.rowCount(); self.sow_admin_table.insertRow(r)
            put(self.sow_admin_table, r, 0, sow.id)
            put(self.sow_admin_table, r, 1, sow.name)
            put(self.sow_admin_table, r, 2, "Active" if sow.active else "Inactive")

    def _save_sow_names(self) -> None:
        try:
            for row in range(self.sow_admin_table.rowCount()):
                sow_id = self.sow_admin_table.item(row, 0).text()
                name = self.sow_admin_table.item(row, 1).text()
                self.admin_service.rename_sow(sow_id, name)
            self._reload_sow_combo(); self._reload_manager_sow_combo(); self._refresh_sow_admin(); self._refresh_manager_if_present()
            self._sync_excel(show_success=False)
            QMessageBox.information(self, "SOWs updated", "SOW display names have been saved. Stable SOW IDs were retained.")
        except Exception as exc:
            QMessageBox.warning(self, "SOW update failed", str(exc))


def apply_style(app) -> None:
    app.setStyle("Fusion")
    app.setStyleSheet("""
        QMainWindow { background: #F4F6F8; }
        QWidget { font-family: Segoe UI; font-size: 10pt; color: #1F2937; }
        QTabWidget::pane { border: 1px solid #D5DCE3; background: white; }
        QTabBar::tab { background: #E7EBF0; padding: 9px 18px; margin-right: 2px; }
        QTabBar::tab:selected { background: white; border-bottom: 3px solid #1F6E8C; }
        QLabel#pageTitle { font-size: 19pt; font-weight: 650; color: #17324D; padding: 8px 0; }
        QLabel#muted { color: #637381; }
        QLabel#preview { background: #EAF2F8; padding: 9px; border-radius: 5px; color: #174A6E; }
        QLabel#kpiValue { font-size: 20pt; font-weight: 700; color: #155E75; }
        QGroupBox { border: 1px solid #D5DCE3; border-radius: 7px; margin-top: 10px; padding: 10px; background: white; }
        QGroupBox::title { subcontrol-origin: margin; left: 10px; padding: 0 4px; font-weight: 600; }
        QLineEdit, QComboBox, QDateEdit, QDoubleSpinBox, QTextEdit { background: white; border: 1px solid #C7D0D9; border-radius: 4px; padding: 6px; }
        QPushButton { background: #E8EDF2; border: 1px solid #C7D0D9; border-radius: 5px; padding: 8px 14px; }
        QPushButton:hover { background: #DCE6EF; }
        QPushButton#primaryButton { background: #155E75; color: white; border: none; font-weight: 600; }
        QPushButton#primaryButton:hover { background: #0E4D63; }
        QTableWidget { background: white; gridline-color: #E0E5EA; border: 1px solid #D5DCE3; }
        QHeaderView::section { background: #E6ECF2; padding: 6px; border: none; border-right: 1px solid #D5DCE3; font-weight: 600; }
        QStatusBar { background: #E8EDF2; color: #4B5563; }
    """)
