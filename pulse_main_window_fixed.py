from __future__ import annotations

from datetime import date, time
from pathlib import Path
from uuid import uuid4

from PySide6.QtCore import QDate, QTimer, Qt
from PySide6.QtWidgets import (
    QComboBox,
    QDateEdit,
    QDoubleSpinBox,
    QFileDialog,
    QFormLayout,
    QGridLayout,
    QGroupBox,
    QHBoxLayout,
    QHeaderView,
    QInputDialog,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMessageBox,
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
    QTabWidget,
    QTextEdit,
    QVBoxLayout,
    QWidget,
)
from sqlalchemy import select
from sqlalchemy.orm import Session, joinedload

from ..config import AppConfig
from ..models import (
    CorrectionRequest,
    DailyEntry,
    Employee,
    LeaveEntry,
    SOW,
    Task,
    Workgroup,
)
from ..services.admin_service import AdminService
from ..services.analytics_service import AnalyticsService
from ..services.correction_service import CorrectionService
from ..services.excel_exporter import ExcelExportError, ExcelExporter
from ..services.outlook_service import (
    OutlookService,
    OutlookUnavailable,
)
from ..services.sync_state import (
    mark_workbook_dirty,
    workbook_sync_status,
)
from ..services.task_service import (
    OverrunConfirmationRequired,
    TaskService,
)
from .dialogs import CorrectionDialog, RejectReasonDialog


MANAGER_ROLES = {
    "MANAGER",
    "ADMIN",
    "ADMINISTRATOR",
}

ADMIN_ROLES = {
    "ADMIN",
    "ADMINISTRATOR",
}

REVIEW_ROLES = MANAGER_ROLES | {"TEAM LEAD"}

SOW_DISPLAY_NAMES = {
    "SOW_01": "SUS",
    "SOW_02": "METDI",
    "SOW_03": "MEOSS",
    "SOW_04": "DP",
    "SOW_05": "787 Support",
    "SOW_06": "777 Support",
}


def display_sow(sow_id: str | None) -> str:
    if not sow_id:
        return "Unassigned"
    return SOW_DISPLAY_NAMES.get(sow_id, sow_id)


def make_table(headers: list[str]) -> QTableWidget:
    table = QTableWidget(0, len(headers))
    table.setHorizontalHeaderLabels(headers)
    table.horizontalHeader().setSectionResizeMode(
        QHeaderView.ResizeToContents
    )
    table.horizontalHeader().setStretchLastSection(True)
    table.setAlternatingRowColors(True)
    table.setSelectionBehavior(QTableWidget.SelectRows)
    table.setEditTriggers(QTableWidget.NoEditTriggers)
    return table


def put(table: QTableWidget, row: int, column: int, value) -> None:
    table.setItem(
        row,
        column,
        QTableWidgetItem(
            "" if value is None else str(value)
        ),
    )


class MainWindow(QMainWindow):
    def __init__(
        self,
        session: Session,
        employee: Employee,
        config: AppConfig,
    ):
        super().__init__()

        self.session = session
        self.employee = employee
        self.config = config

        self.task_service = TaskService(session)
        self.correction_service = CorrectionService(session)
        self.admin_service = AdminService(session)

        self.setWindowTitle(
            f"PULSE | {employee.display_name}"
        )
        self.resize(1280, 820)
        self.setMinimumSize(1000, 680)

        self.tabs = QTabWidget()
        self.setCentralWidget(self.tabs)

        self._build_work_tab()
        self._build_history_tab()
        self._build_leave_tab()

        role = employee.role.upper()

        if role in REVIEW_ROLES:
            self._build_corrections_tab()

        if role in MANAGER_ROLES or role == "TEAM LEAD":
            self._build_manager_tab()

        if role in ADMIN_ROLES:
            self._build_admin_tab()

        self.statusBar().showMessage(
            f"Signed in as {employee.display_name} | "
            f"{employee.role} | {display_sow(employee.sow_id)}"
        )

        QTimer.singleShot(
            350,
            self._startup_continuation_prompt,
        )

    # ------------------------------------------------------------------
    # Work
    # ------------------------------------------------------------------

    def _build_work_tab(self) -> None:
        page = QWidget()
        layout = QVBoxLayout(page)

        title = QLabel("Daily Work Entry")
        title.setObjectName("pageTitle")
        layout.addWidget(title)

        layout.addWidget(
            QLabel("Record a task and the hours worked today.")
        )

        box = QGroupBox("Task details")
        form = QFormLayout(box)

        self.task_selector = QComboBox()
        self.task_selector.currentIndexChanged.connect(
            self._task_selection_changed
        )

        self.task_name = QLineEdit()
        self.task_name.setPlaceholderText(
            "Enter task description"
        )

        self.sow_combo = QComboBox()
        self._reload_sow_combo()

        self.estimate = QDoubleSpinBox()
        self.estimate.setRange(0.25, 10000)
        self.estimate.setDecimals(2)
        self.estimate.setValue(8)

        self.work_date = QDateEdit(calendarPopup=True)
        self.work_date.setDisplayFormat("dd-MMM-yyyy")
        self.work_date.setDate(QDate.currentDate())

        self.daily_hours = QDoubleSpinBox()
        self.daily_hours.setRange(0.25, 24)
        self.daily_hours.setDecimals(2)
        self.daily_hours.setValue(8)

        self.preview_label = QLabel(
            "Enter an estimate and today's hours."
        )
        self.preview_label.setObjectName("preview")

        self.estimate.valueChanged.connect(
            self._update_preview
        )
        self.daily_hours.valueChanged.connect(
            self._update_preview
        )

        self.task_selector.addItem("+ New task", None)

        form.addRow("Continue open task", self.task_selector)
        form.addRow("Task name", self.task_name)
        form.addRow("SOW", self.sow_combo)
        form.addRow("Estimated hours", self.estimate)
        form.addRow("Work date", self.work_date)
        form.addRow("Hours worked today", self.daily_hours)
        form.addRow("Calculation preview", self.preview_label)

        layout.addWidget(box)

        actions = QHBoxLayout()

        save = QPushButton("Save daily entry")
        save.setObjectName("primaryButton")
        save.clicked.connect(self._save_task)

        refresh = QPushButton("Refresh open tasks")
        refresh.clicked.connect(self._refresh_open_tasks)

        hold = QPushButton("Put task on hold")
        hold.clicked.connect(self._hold_selected_task)

        resume = QPushButton("Resume selected task")
        resume.clicked.connect(self._resume_selected_task)

        end = QPushButton("End selected task")
        end.clicked.connect(self._complete_selected_task)

        actions.addWidget(save)
        actions.addWidget(refresh)
        actions.addWidget(hold)
        actions.addWidget(resume)
        actions.addWidget(end)
        actions.addStretch()

        layout.addLayout(actions)


        self.open_tasks_table = make_table(
            [
                "Task",
                "SOW",
                "Estimate",
                "Cumulative effort",
                "Remaining",
                "Status",
            ]
        )
        layout.addWidget(self.open_tasks_table, 1)

        self.tabs.addTab(page, "My Work")
        self._refresh_open_tasks()

    def _reload_sow_combo(self) -> None:
        self.sow_combo.clear()

        for sow in self.session.scalars(
            select(SOW)
            .where(SOW.active.is_(True))
            .order_by(SOW.id)
        ):
            self.sow_combo.addItem(
                display_sow(sow.id),
                sow.id,
            )

    def _refresh_open_tasks(self) -> None:
        tasks = self.task_service.list_open_tasks(
            self.employee.id
        )

        self.task_selector.blockSignals(True)
        self.task_selector.clear()
        self.task_selector.addItem("+ New task", None)

        for task in tasks:
            self.task_selector.addItem(
                f"{task.task_name} | {display_sow(task.sow_id)}",
                task.id,
            )

        self.task_selector.blockSignals(False)
        self.open_tasks_table.setRowCount(0)

        for task in tasks:
            entries = list(
                self.session.scalars(
                    select(DailyEntry)
                    .where(DailyEntry.task_id == task.id)
                    .order_by(DailyEntry.work_date)
                )
            )

            latest = entries[-1] if entries else None
            row = self.open_tasks_table.rowCount()
            self.open_tasks_table.insertRow(row)

            values = [
                task.task_name,
                display_sow(task.sow_id),
                task.estimate_hours,
                latest.cumulative_effort if latest else 0,
                latest.remaining_hours
                if latest
                else task.estimate_hours,
                task.status,
            ]

            for column, value in enumerate(values):
                put(self.open_tasks_table, row, column, value)

            item = self.open_tasks_table.item(row, 0)
            if item is not None:
                item.setData(Qt.UserRole, task.id)

        self._task_selection_changed(
            self.task_selector.currentIndex()
        )

    def _selected_task_id(self) -> str | None:
        task_id = self.task_selector.currentData()

        if task_id:
            return str(task_id)

        row = self.open_tasks_table.currentRow()

        if row >= 0:
            item = self.open_tasks_table.item(row, 0)

            if item is not None:
                value = item.data(Qt.UserRole)
                if value:
                    return str(value)

        return None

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

            index = self.sow_combo.findData(task.sow_id)
            if index >= 0:
                self.sow_combo.setCurrentIndex(index)
        else:
            self.task_name.clear()
            self.estimate.setValue(8)
            self.sow_combo.setEnabled(True)

        self._update_preview()

    def _update_preview(self) -> None:
        try:
            preview = self.task_service.preview(
                self.employee.id,
                self.estimate.value(),
                self.daily_hours.value(),
                self.task_selector.currentData(),
            )

            self.preview_label.setText(
                f"Cumulative: {preview['cumulative_effort']:g} hrs | "
                f"Act: {preview['act_hours']:g} hrs | "
                f"Remaining: {preview['remaining_hours']:g} hrs"
            )
        except Exception:
            self.preview_label.setText(
                "Enter valid estimate and hours."
            )

    def _save_task(self) -> None:
        task_name = self.task_name.text().strip()
        sow_id = self.sow_combo.currentData()
        task_id = self.task_selector.currentData()

        if not task_name:
            QMessageBox.warning(
                self,
                "Task required",
                "Enter a task name.",
            )
            return

        if not sow_id:
            QMessageBox.warning(
                self,
                "SOW required",
                "Select a SOW.",
            )
            return

        selected = self.work_date.date()
        work_day = date(
            selected.year(),
            selected.month(),
            selected.day(),
        )

        try:
            task, _ = self.task_service.save_entry(
                self.employee,
                task_name,
                sow_id,
                self.estimate.value(),
                work_day,
                self.daily_hours.value(),
                task_id,
                confirm_overrun=False,
            )
        except OverrunConfirmationRequired as exc:
            answer = QMessageBox.question(
                self,
                "Confirm overrun",
                f"Projected effort: {exc.projected_effort:g} hours\n"
                f"Overrun: {exc.projected_overrun:g} hours\n\n"
                "Record the extra effort?",
                QMessageBox.Yes | QMessageBox.No,
            )

            if answer != QMessageBox.Yes:
                return

            try:
                task, _ = self.task_service.save_entry(
                    self.employee,
                    task_name,
                    sow_id,
                    self.estimate.value(),
                    work_day,
                    self.daily_hours.value(),
                    task_id,
                    confirm_overrun=True,
                )
            except Exception as exc2:
                self.session.rollback()
                QMessageBox.warning(
                    self,
                    "Unable to save",
                    str(exc2),
                )
                return
        except Exception as exc:
            self.session.rollback()
            QMessageBox.warning(
                self,
                "Unable to save",
                str(exc),
            )
            return

        self._sync_excel()
        self._refresh_open_tasks()
        self._refresh_history()
        self._refresh_manager_if_present()

        QMessageBox.information(
            self,
            "Entry saved",
            f"Saved {task.task_name}.",
        )
    def _hold_selected_task(self) -> None:
        task_id = self._selected_task_id()

        if not task_id:
            QMessageBox.information(
                self,
                "Select a task",
                "Select a task from the dropdown or open-task table first.",
            )
            return

        task = self.session.get(Task, task_id)

        if task is None:
            QMessageBox.warning(
                self,
                "Task not found",
                "The selected task could not be found.",
            )
            return

        if task.status == "COMPLETED":
            QMessageBox.information(
                self,
                "Task already completed",
                "A completed task cannot be put on hold.",
            )
            return

        answer = QMessageBox.question(
            self,
            "Put task on hold",
            (
                f"Put this task on hold?\n\n"
                f"{task.task_name}\n\n"
                "You can resume it later."
            ),
            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.No,
        )

        if answer != QMessageBox.Yes:
            return

        try:
            self.task_service.mark_on_hold(
                self.employee,
                task_id,
            )

            self.session.commit()
            self._refresh_open_tasks()
            self._refresh_history()
            self._refresh_manager_if_present()
            self._sync_excel(show_success=False)

            QMessageBox.information(
                self,
                "Task on hold",
                (
                    f"'{task.task_name}' is now on hold.\n\n"
                    "You can resume it later or start another task."
                ),
            )

        except Exception as exc:
            self.session.rollback()

            QMessageBox.warning(
                self,
                "Unable to put task on hold",
                str(exc),
            )
    def _complete_selected_task(self) -> None:
        task_id = self._selected_task_id()

        if not task_id:
            QMessageBox.information(
                self,
                "Select a task",
                "Select a task from the dropdown or table first.",
            )
            return

        task = self.session.get(Task, task_id)

        if task is None:
            QMessageBox.warning(
                self,
                "Task not found",
                "The selected task could not be found.",
            )
            return

        answer = QMessageBox.question(
            self,
            "End task",
            f"End this task?\n\n{task.task_name}",
            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.No,
        )

        if answer != QMessageBox.Yes:
            return

        try:
            self.task_service.mark_completed(
                self.employee,
                task_id,
            )
            self.session.commit()

            self._refresh_open_tasks()
            self._refresh_history()
            self._refresh_manager_if_present()
            self._sync_excel()

            self.task_selector.setCurrentIndex(0)
            self.task_name.clear()
            self.estimate.setValue(8)
            self.daily_hours.setValue(8)
            self.task_name.setReadOnly(False)
            self.estimate.setReadOnly(False)
            self.sow_combo.setEnabled(True)

            QMessageBox.information(
                self,
                "Task ended",
                "The task was ended. You can now create another task.",
            )
        except Exception as exc:
            self.session.rollback()
            QMessageBox.warning(
                self,
                "Unable to end task",
                str(exc),
            )

    def _startup_continuation_prompt(self) -> None:
        return

    # ------------------------------------------------------------------
    # History
    # ------------------------------------------------------------------

    def _build_history_tab(self) -> None:
        page = QWidget()
        layout = QVBoxLayout(page)

        title = QLabel("My Submitted History")
        title.setObjectName("pageTitle")
        layout.addWidget(title)

        self.history_table = make_table(
            [
                "Date",
                "Task",
                "SOW",
                "Daily hours",
                "Cumulative",
                "Act",
                "Remaining",
                "Correction",
                "Entry ID",
            ]
        )
        self.history_table.setColumnHidden(8, True)
        layout.addWidget(self.history_table, 1)

        actions = QHBoxLayout()

        save = QPushButton("Save daily entry")
        save.setObjectName("primaryButton")
        save.clicked.connect(self._save_task)

        refresh = QPushButton("Refresh open tasks")
        refresh.clicked.connect(self._refresh_open_tasks)

        hold = QPushButton("Put task on hold")
        hold.clicked.connect(self._hold_selected_task)

        resume = QPushButton("Resume selected task")
        resume.clicked.connect(self._resume_selected_task)

        end = QPushButton("End selected task")
        end.clicked.connect(self._complete_selected_task)

        actions.addWidget(save)
        actions.addWidget(refresh)
        actions.addWidget(hold)
        actions.addWidget(resume)
        actions.addWidget(end)
        actions.addStretch()

        layout.addLayout(actions)

        self.tabs.addTab(page, "My History")
        self._refresh_history()

    def _refresh_history(self) -> None:
        entries = self.task_service.list_employee_entries(
            self.employee.id
        )

        corrections = list(
            self.session.scalars(
                select(CorrectionRequest)
                .where(
                    CorrectionRequest.requester_employee_id
                    == self.employee.id
                )
                .order_by(CorrectionRequest.requested_at.desc())
            )
        )

        statuses = {
            correction.entry_id: correction.status
            for correction in corrections
        }

        self.history_table.setRowCount(0)

        for entry in entries:
            row = self.history_table.rowCount()
            self.history_table.insertRow(row)

            values = [
                entry.work_date,
                entry.task.task_name,
                display_sow(entry.task.sow_id),
                entry.daily_hours,
                entry.cumulative_effort,
                entry.act_hours,
                entry.remaining_hours,
                statuses.get(entry.id, "—"),
                entry.id,
            ]

            for column, value in enumerate(values):
                put(self.history_table, row, column, value)

    def _request_correction(self) -> None:
        row = self.history_table.currentRow()

        if row < 0:
            QMessageBox.information(
                self,
                "Select entry",
                "Select an entry first.",
            )
            return

        entry_id = self.history_table.item(row, 8).text()

        entry = self.session.scalar(
            select(DailyEntry)
            .options(joinedload(DailyEntry.task))
            .where(DailyEntry.id == entry_id)
        )

        if entry is None:
            QMessageBox.warning(
                self,
                "Entry not found",
                "The selected entry was not found.",
            )
            return

        sows = list(
            self.session.scalars(
                select(SOW)
                .where(SOW.active.is_(True))
                .order_by(SOW.id)
            )
        )

        dialog = CorrectionDialog(entry, sows, self)

        if dialog.exec():
            try:
                self.correction_service.request(
                    self.employee,
                    entry.id,
                    dialog.proposed,
                    dialog.reason_text,
                )
                self._refresh_history()
            except Exception as exc:
                QMessageBox.warning(
                    self,
                    "Correction failed",
                    str(exc),
                )

    # ------------------------------------------------------------------
    # Leave and Outlook
    # ------------------------------------------------------------------

    def _build_leave_tab(self) -> None:
        page = QWidget()
        layout = QVBoxLayout(page)

        title = QLabel("Leave, Training and Availability")
        title.setObjectName("pageTitle")
        layout.addWidget(title)

        instructions = QLabel(
            "Save the request and optionally create an Outlook "
            "email or calendar draft."
        )
        instructions.setObjectName("muted")
        instructions.setWordWrap(True)
        layout.addWidget(instructions)

        box = QGroupBox("Leave or training request")
        form = QFormLayout(box)

        self.leave_date = QDateEdit(calendarPopup=True)
        self.leave_date.setDisplayFormat("dd-MMM-yyyy")
        self.leave_date.setDate(QDate.currentDate())

        self.leave_category = QComboBox()
        self.leave_category.addItems(
            [
                "Leave",
                "Half Day",
                "Training",
                "PTO",
                "OOO",
                "Holiday",
                "Other",
            ]
        )
        self.leave_category.currentTextChanged.connect(
            self._leave_category_changed
        )

        self.half_day = QComboBox()
        self.half_day.addItems(
            ["First Half", "Second Half"]
        )
        self.half_day.setVisible(False)

        self.leave_start = QLineEdit(
            self.config.working_hours.get(
                "start",
                "09:00",
            )
        )
        self.leave_start.setPlaceholderText("HH:MM")

        self.leave_end = QLineEdit(
            self.config.working_hours.get(
                "end",
                "18:00",
            )
        )
        self.leave_end.setPlaceholderText("HH:MM")

        self.leave_recipient_1 = QLineEdit()
        self.leave_recipient_1.setPlaceholderText(
            "First recipient email"
        )

        self.leave_recipient_2 = QLineEdit()
        self.leave_recipient_2.setPlaceholderText(
            "Second recipient email"
        )

        self.leave_message = QTextEdit()
        self.leave_message.setPlaceholderText(
            "Enter your message"
        )
        self.leave_message.setMaximumHeight(100)

        form.addRow("Date", self.leave_date)
        form.addRow("Category", self.leave_category)
        form.addRow("Half-day period", self.half_day)
        form.addRow("Start time", self.leave_start)
        form.addRow("End time", self.leave_end)
        form.addRow("Recipient 1", self.leave_recipient_1)
        form.addRow("Recipient 2", self.leave_recipient_2)
        form.addRow("Message", self.leave_message)

        layout.addWidget(box)

        save = QPushButton("Save leave / training entry")
        save.setObjectName("primaryButton")
        save.clicked.connect(self._save_leave)

        email = QPushButton("Draft Outlook email")
        email.clicked.connect(self._draft_leave_email)

        calendar = QPushButton("Draft Outlook calendar event")
        calendar.clicked.connect(self._draft_leave_calendar)

        buttons = QHBoxLayout()
        buttons.addWidget(save)
        buttons.addWidget(email)
        buttons.addWidget(calendar)
        buttons.addStretch()

        layout.addLayout(buttons)
        layout.addStretch()

        self.tabs.addTab(page, "Leave / Training")

    def _leave_category_changed(self, category: str) -> None:
        self.half_day.setVisible(category == "Half Day")

    def _leave_recipients(self) -> list[str]:
        return [
            address
            for address in [
                self.leave_recipient_1.text().strip(),
                self.leave_recipient_2.text().strip(),
            ]
            if address
        ]

    def _leave_values(self) -> tuple[date, str, str, str, str]:
        selected = self.leave_date.date()

        work_day = date(
            selected.year(),
            selected.month(),
            selected.day(),
        )

        return (
            work_day,
            self.leave_category.currentText(),
            self.leave_start.text().strip(),
            self.leave_end.text().strip(),
            self.leave_message.toPlainText().strip(),
        )

    def _valid_leave_times(
        self,
        start_text: str,
        end_text: str,
    ) -> bool:
        try:
            start = time.fromisoformat(start_text)
            end = time.fromisoformat(end_text)
        except ValueError:
            QMessageBox.warning(
                self,
                "Invalid time",
                "Use HH:MM format, for example 09:00.",
            )
            return False

        if end <= start:
            QMessageBox.warning(
                self,
                "Invalid time range",
                "End time must be later than start time.",
            )
            return False

        return True

    def _save_leave(self) -> None:
        (
            work_day,
            category,
            start_text,
            end_text,
            message,
        ) = self._leave_values()

        if not self._valid_leave_times(
            start_text,
            end_text,
        ):
            return

        half_day = (
            self.half_day.currentText()
            if category == "Half Day"
            else None
        )

        leave = LeaveEntry(
            id=str(uuid4()),
            employee_id=self.employee.id,
            workgroup_id=self.employee.workgroup_id,
            work_date=work_day,
            category=category,
            half_day=half_day,
            start_time=start_text,
            end_time=end_text,
            notes=message,
        )

        try:
            self.session.add(leave)
            mark_workbook_dirty(self.session)
            self.session.commit()
            self._sync_excel()

            QMessageBox.information(
                self,
                "Entry saved",
                "The leave or training entry was saved.",
            )
        except Exception as exc:
            self.session.rollback()
            QMessageBox.warning(
                self,
                "Unable to save",
                str(exc),
            )

    def _draft_leave_email(self) -> None:
        recipients = self._leave_recipients()

        if not recipients:
            QMessageBox.warning(
                self,
                "Recipients required",
                "Enter at least one recipient email.",
            )
            return

        (
            work_day,
            category,
            start_text,
            end_text,
            message,
        ) = self._leave_values()

        if not self._valid_leave_times(
            start_text,
            end_text,
        ):
            return

        subject = (
            f"{category} request - "
            f"{self.employee.display_name} - "
            f"{work_day:%d-%b-%Y}"
        )

        body = (
            "Hello,\n\n"
            "Please see my request below.\n\n"
            f"Employee: {self.employee.display_name}\n"
            f"Employee ID: {self.employee.id}\n"
            f"Category: {category}\n"
            f"Date: {work_day:%d-%b-%Y}\n"
            f"Start time: {start_text}\n"
            f"End time: {end_text}\n\n"
            f"Message:\n{message or '(No message entered)'}\n\n"
            "Regards,\n"
            f"{self.employee.display_name}"
        )

        try:
            OutlookService().create_email_draft(
                recipients=recipients,
                subject=subject,
                body=body,
            )

            QMessageBox.information(
                self,
                "Outlook draft created",
                "The email draft was opened in Outlook.",
            )
        except OutlookUnavailable as exc:
            QMessageBox.warning(
                self,
                "Outlook unavailable",
                str(exc),
            )
        except Exception as exc:
            QMessageBox.warning(
                self,
                "Email draft failed",
                str(exc),
            )

    def _draft_leave_calendar(self) -> None:
        recipients = self._leave_recipients()

        if not recipients:
            QMessageBox.warning(
                self,
                "Recipients required",
                "Enter at least one recipient email.",
            )
            return

        (
            work_day,
            category,
            start_text,
            end_text,
            message,
        ) = self._leave_values()

        if not self._valid_leave_times(
            start_text,
            end_text,
        ):
            return

        subject = (
            f"{category} - "
            f"{self.employee.display_name}"
        )

        body = (
            f"Employee: {self.employee.display_name}\n"
            f"Employee ID: {self.employee.id}\n"
            f"Category: {category}\n"
            f"Date: {work_day:%d-%b-%Y}\n"
            f"Time: {start_text} - {end_text}\n\n"
            f"Message:\n{message or '(No message entered)'}"
        )

        try:
            OutlookService().create_calendar_draft(
                recipients=recipients,
                subject=subject,
                body=body,
                work_date=work_day,
                start_time=start_text,
                end_time=end_text,
            )

            QMessageBox.information(
                self,
                "Calendar draft created",
                (
                    "The Outlook calendar draft was opened "
                    "with Busy status."
                ),
            )
        except OutlookUnavailable as exc:
            QMessageBox.warning(
                self,
                "Outlook unavailable",
                str(exc),
            )
        except Exception as exc:
            QMessageBox.warning(
                self,
                "Calendar draft failed",
                str(exc),
            )

    # ------------------------------------------------------------------
    # Corrections
    # ------------------------------------------------------------------

    def _build_corrections_tab(self) -> None:
        page = QWidget()
        layout = QVBoxLayout(page)

        title = QLabel("Correction Review")
        title.setObjectName("pageTitle")
        layout.addWidget(title)

        self.corrections_table = make_table(
            [
                "Requested",
                "Employee ID",
                "Entry ID",
                "Reason",
                "Proposed values",
                "Correction ID",
            ]
        )
        self.corrections_table.setColumnHidden(5, True)
        layout.addWidget(self.corrections_table, 1)

        approve = QPushButton("Approve selected")
        approve.clicked.connect(self._approve_correction)

        reject = QPushButton("Reject selected")
        reject.clicked.connect(self._reject_correction)

        refresh = QPushButton("Refresh requests")
        refresh.clicked.connect(self._refresh_corrections)

        actions = QHBoxLayout()
        actions.addWidget(approve)
        actions.addWidget(reject)
        actions.addWidget(refresh)
        actions.addStretch()

        layout.addLayout(actions)
        self.tabs.addTab(page, "Corrections")
        self._refresh_corrections()

    def _refresh_corrections(self) -> None:
        if not hasattr(self, "corrections_table"):
            return

        rows = self.correction_service.pending(self.employee)
        self.corrections_table.setRowCount(0)

        for correction in rows:
            row = self.corrections_table.rowCount()
            self.corrections_table.insertRow(row)

            values = [
                correction.requested_at,
                correction.requester_employee_id,
                correction.entry_id,
                correction.reason,
                correction.proposed_values_json,
                correction.id,
            ]

            for column, value in enumerate(values):
                put(self.corrections_table, row, column, value)

    def _selected_correction_id(self) -> str | None:
        row = self.corrections_table.currentRow()

        if row < 0:
            return None

        item = self.corrections_table.item(row, 5)
        return item.text() if item else None

    def _approve_correction(self) -> None:
        correction_id = self._selected_correction_id()

        if not correction_id:
            return

        try:
            self.correction_service.review(
                self.employee,
                correction_id,
                True,
            )
            self._refresh_corrections()
            self._refresh_history()
            self._sync_excel()
        except Exception as exc:
            self.session.rollback()
            QMessageBox.warning(
                self,
                "Approval failed",
                str(exc),
            )

    def _reject_correction(self) -> None:
        correction_id = self._selected_correction_id()

        if not correction_id:
            return

        dialog = RejectReasonDialog(self)

        if not dialog.exec():
            return

        try:
            self.correction_service.review(
                self.employee,
                correction_id,
                False,
                dialog.reason.toPlainText(),
            )
            self._refresh_corrections()
        except Exception as exc:
            self.session.rollback()
            QMessageBox.warning(
                self,
                "Rejection failed",
                str(exc),
            )

    # ------------------------------------------------------------------
    # Manager analytics
    # ------------------------------------------------------------------

    def _build_manager_tab(self) -> None:
        page = QWidget()
        layout = QVBoxLayout(page)

        title = QLabel("PULSE Analytics Dashboard")
        title.setObjectName("pageTitle")
        layout.addWidget(title)

        self.workbook_sync_label = QLabel(
            "Workbook status: checking..."
        )
        layout.addWidget(self.workbook_sync_label)

        filters = QHBoxLayout()

        self.manager_group = QComboBox()

        if self.employee.role.upper() in MANAGER_ROLES:
            self.manager_group.addItem(
                "All workgroups",
                None,
            )
            groups = self.session.scalars(
                select(Workgroup)
                .where(Workgroup.active.is_(True))
                .order_by(Workgroup.name)
            )
        else:
            groups = [self.employee.workgroup]

        for group in groups:
            self.manager_group.addItem(
                group.name,
                group.id,
            )

        self.manager_employee = QComboBox()

        self.manager_sow = QComboBox()
        self.manager_sow.addItem("All SOWs", None)

        for sow in self.session.scalars(
            select(SOW)
            .where(SOW.active.is_(True))
            .order_by(SOW.id)
        ):
            self.manager_sow.addItem(
                display_sow(sow.id),
                sow.id,
            )

        self.manager_start = QDateEdit(calendarPopup=True)
        self.manager_start.setDate(
            QDate.currentDate().addDays(-30)
        )

        self.manager_end = QDateEdit(calendarPopup=True)
        self.manager_end.setDate(QDate.currentDate())

        self.manager_group.currentIndexChanged.connect(
            self._reload_manager_employee_filter
        )
        self._reload_manager_employee_filter()

        refresh = QPushButton("Refresh analytics")
        refresh.clicked.connect(self._refresh_manager)

        export = QPushButton("Export daily data to Excel")
        export.clicked.connect(self._export_excel)

        workbook = QPushButton("Refresh master workbook")
        workbook.clicked.connect(
            lambda: self._sync_excel(show_success=True)
        )

        for label, widget in [
            ("Workgroup", self.manager_group),
            ("Employee", self.manager_employee),
            ("SOW", self.manager_sow),
            ("From", self.manager_start),
            ("To", self.manager_end),
        ]:
            filters.addWidget(QLabel(label))
            filters.addWidget(widget)

        filters.addWidget(refresh)
        filters.addWidget(export)
        filters.addWidget(workbook)
        layout.addLayout(filters)

        self.kpi_labels = {}
        grid = QGridLayout()

        for column, label in enumerate(
            [
                "Tasks",
                "Actual effort (hrs)",
                "Overrun tasks",
                "Unreported workdays",
                "Leave entries",
                "Pending corrections",
            ]
        ):
            value = QLabel("0")
            value.setObjectName("kpiValue")

            caption = QLabel(label)
            caption.setWordWrap(True)
            caption.setAlignment(Qt.AlignCenter)

            if label == "Unreported workdays":
                value.setToolTip(
                    "Expected employee workdays with no task, leave, "
                    "PTO, training, or OOO entry."
                )
                caption.setToolTip(
                    "Expected employee workdays with no task, leave, "
                    "PTO, training, or OOO entry."
                )

            card = QGroupBox()
            card_layout = QVBoxLayout(card)
            card_layout.addWidget(value)
            card_layout.addWidget(caption)

            grid.addWidget(card, 0, column)
            self.kpi_labels[label] = value

        layout.addLayout(grid)

        self.manager_detail = make_table(
            [
                "Date",
                "Employee",
                "Workgroup",
                "Task ID",
                "Task",
                "SOW",
                "Estimate",
                "Today",
                "Cumulative",
                "Act",
                "Remaining",
            ]
        )
        layout.addWidget(self.manager_detail, 1)

        self.sow_summary_table = make_table(
            ["SOW", "Actual effort (hrs)"]
        )
        layout.addWidget(self.sow_summary_table)

        self.manager_leave_table = make_table(
            [
                "Date",
                "Employee",
                "Workgroup",
                "Category",
                "Half Day",
                "Start",
                "End",
                "Notes",
            ]
        )
        layout.addWidget(self.manager_leave_table)

        self.tabs.addTab(page, "Manager")
        self._refresh_manager()

    def _reload_manager_employee_filter(self) -> None:
        if not hasattr(self, "manager_employee"):
            return

        self.manager_employee.clear()
        self.manager_employee.addItem(
            "All employees",
            None,
        )

        query = select(Employee).where(
            Employee.active.is_(True)
        )

        group_id = self.manager_group.currentData()

        if self.employee.role.upper() == "TEAM LEAD":
            group_id = self.employee.workgroup_id

        if group_id:
            query = query.where(
                Employee.workgroup_id == group_id
            )

        for employee in self.session.scalars(
            query.order_by(Employee.display_name)
        ):
            self.manager_employee.addItem(
                employee.display_name,
                employee.id,
            )

    def _refresh_manager(self) -> None:
        if not hasattr(self, "manager_detail"):
            return

        start_q = self.manager_start.date()
        end_q = self.manager_end.date()

        start = date(
            start_q.year(),
            start_q.month(),
            start_q.day(),
        )
        end = date(
            end_q.year(),
            end_q.month(),
            end_q.day(),
        )

        if end < start:
            QMessageBox.warning(
                self,
                "Invalid range",
                "End date must be on or after start date.",
            )
            return

        group_id = self.manager_group.currentData()
        sow_id = self.manager_sow.currentData()
        employee_id = self.manager_employee.currentData()

        if self.employee.role.upper() == "TEAM LEAD":
            group_id = self.employee.workgroup_id

        dirty, change_version, exported_version, _, exported_at = (
            workbook_sync_status(self.session)
        )

        if dirty:
            self.workbook_sync_label.setText(
                f"Workbook refresh required | "
                f"data version {change_version} | "
                f"exported version {exported_version}"
            )
        else:
            self.workbook_sync_label.setText(
                f"Workbook synchronized | version "
                f"{exported_version} | "
                f"last export: {exported_at or 'not yet exported'}"
            )

        service = AnalyticsService(self.session)

        holidays = [
            date.fromisoformat(value)
            for value in self.config.raw.get(
                "holidays",
                [],
            )
        ]

        summary = service.team_summary(
            start,
            end,
            group_id,
            sow_id,
            holidays,
            employee_id,
        )

        mappings = {
            "Tasks": "tasks",
            "Actual effort (hrs)": "effort_hours",
            "Overrun tasks": "overrun_tasks",
            "Unreported workdays": "missing_employee_days",
            "Leave entries": "leave_entries",
            "Pending corrections": "pending_corrections",
        }

        for label, key in mappings.items():
            self.kpi_labels[label].setText(
                str(summary.get(key, 0))
            )

        rows = service.detail_rows(
            start,
            end,
            group_id,
            sow_id,
            employee_id,
        )

        self.manager_detail.setRowCount(0)

        for item in rows:
            row = self.manager_detail.rowCount()
            self.manager_detail.insertRow(row)

            values = [
                item["date"],
                item["employee"],
                item["workgroup"],
                item["task_id"],
                item["task"],
                display_sow(item["sow"]),
                item["estimate"],
                item["daily_hours"],
                item["cumulative"],
                item["act"],
                item["remaining"],
            ]

            for column, value in enumerate(values):
                put(self.manager_detail, row, column, value)

        self.sow_summary_table.setRowCount(0)

        for item in service.sow_summary(
            start,
            end,
            group_id,
            employee_id,
        ):
            row = self.sow_summary_table.rowCount()
            self.sow_summary_table.insertRow(row)

            put(
                self.sow_summary_table,
                row,
                0,
                display_sow(item["sow_id"]),
            )
            put(
                self.sow_summary_table,
                row,
                1,
                item["effort_hours"],
            )

        self.manager_leave_table.setRowCount(0)

        for item in service.leave_rows(
            start,
            end,
            group_id,
            employee_id,
        ):
            row = self.manager_leave_table.rowCount()
            self.manager_leave_table.insertRow(row)

            values = [
                item["date"],
                item["employee"],
                item["workgroup"],
                item["category"],
                item["half_day"],
                item["start"],
                item["end"],
                item["notes"],
            ]

            for column, value in enumerate(values):
                put(self.manager_leave_table, row, column, value)

    def _refresh_manager_if_present(self) -> None:
        if hasattr(self, "manager_detail"):
            self._refresh_manager()

    # ------------------------------------------------------------------
    # Administration
    # ------------------------------------------------------------------

    def _build_admin_tab(self) -> None:
        page = QWidget()
        layout = QVBoxLayout(page)

        title = QLabel("Administration")
        title.setObjectName("pageTitle")
        layout.addWidget(title)

        layout.addWidget(
            QLabel(
                "Add employees using a unique seven-digit numeric ID."
            )
        )

        box = QGroupBox("Add employee")
        form = QFormLayout(box)

        self.new_emp_id = QLineEdit()
        self.new_emp_id.setMaxLength(7)
        self.new_emp_id.setPlaceholderText("Example: 3914001")

        self.new_emp_username = QLineEdit()
        self.new_emp_name = QLineEdit()
        self.new_emp_group = QComboBox()

        for group in self.session.scalars(
            select(Workgroup)
            .where(Workgroup.active.is_(True))
            .order_by(Workgroup.name)
        ):
            self.new_emp_group.addItem(
                group.name,
                group.id,
            )

        self.new_emp_sow = QComboBox()
        self.new_emp_sow.addItem("Select SOW", None)

        for sow in self.session.scalars(
            select(SOW)
            .where(SOW.active.is_(True))
            .order_by(SOW.id)
        ):
            self.new_emp_sow.addItem(
                display_sow(sow.id),
                sow.id,
            )

        self.new_emp_role = QComboBox()
        self.new_emp_role.addItems(
            [
                "Employee",
                "Team Lead",
                "Manager",
                "Administrator",
            ]
        )

        form.addRow("Employee ID", self.new_emp_id)
        form.addRow("Windows username", self.new_emp_username)
        form.addRow("Display name", self.new_emp_name)
        form.addRow("Workgroup", self.new_emp_group)
        form.addRow("SOW", self.new_emp_sow)
        form.addRow("Role", self.new_emp_role)

        add = QPushButton("Add employee")
        add.setObjectName("primaryButton")
        add.clicked.connect(self._add_employee)
        form.addRow("", add)

        layout.addWidget(box)

        self.employee_registry = make_table(
            [
                "Employee ID",
                "Windows username",
                "Display name",
                "Workgroup",
                "SOW",
                "Role",
                "Active",
            ]
        )
        layout.addWidget(self.employee_registry, 1)

        actions = QHBoxLayout()

        change_role = QPushButton("Change selected role")
        change_role.clicked.connect(self._change_employee_role)

        deactivate = QPushButton("Deactivate selected employee")
        deactivate.clicked.connect(self._deactivate_employee)

        actions.addWidget(change_role)
        actions.addWidget(deactivate)
        actions.addStretch()

        layout.addLayout(actions)

        self.tabs.addTab(page, "Administration")
        self._refresh_employee_registry()

    def _add_employee(self) -> None:
        employee_id = self.new_emp_id.text().strip()

        if not employee_id.isdigit() or len(employee_id) != 7:
            QMessageBox.warning(
                self,
                "Invalid employee ID",
                "Employee ID must contain exactly 7 numeric digits.",
            )
            return

        if not self.new_emp_sow.currentData():
            QMessageBox.warning(
                self,
                "SOW required",
                "Select a SOW.",
            )
            return

        try:
            employee = self.admin_service.add_employee(
                employee_id=employee_id,
                windows_username=self.new_emp_username.text(),
                display_name=self.new_emp_name.text(),
                workgroup_id=self.new_emp_group.currentData(),
                sow_id=self.new_emp_sow.currentData(),
                role=self.new_emp_role.currentText(),
            )

            self._refresh_employee_registry()
            self.new_emp_id.clear()
            self.new_emp_username.clear()
            self.new_emp_name.clear()
            self.new_emp_sow.setCurrentIndex(0)
            self._sync_excel()

            QMessageBox.information(
                self,
                "Employee added",
                f"{employee.display_name} was added.\n"
                f"Employee ID: {employee.id}",
            )
        except Exception as exc:
            self.session.rollback()
            QMessageBox.warning(
                self,
                "Unable to add employee",
                str(exc),
            )

    def _refresh_employee_registry(self) -> None:
        employees = list(
            self.session.scalars(
                select(Employee)
                .options(
                    joinedload(Employee.workgroup),
                    joinedload(Employee.sow),
                )
                .order_by(Employee.display_name)
            )
        )

        self.employee_registry.setRowCount(0)

        for employee in employees:
            row = self.employee_registry.rowCount()
            self.employee_registry.insertRow(row)

            values = [
                employee.id,
                employee.windows_username,
                employee.display_name,
                employee.workgroup.name
                if employee.workgroup
                else "",
                display_sow(employee.sow_id),
                employee.role,
                "Active" if employee.active else "Inactive",
            ]

            for column, value in enumerate(values):
                put(self.employee_registry, row, column, value)

    def _selected_employee_id(self) -> str | None:
        row = self.employee_registry.currentRow()

        if row < 0:
            return None

        item = self.employee_registry.item(row, 0)
        return item.text().strip() if item else None

    def _change_employee_role(self) -> None:
        employee_id = self._selected_employee_id()

        if not employee_id:
            return

        roles = [
            "Employee",
            "Team Lead",
            "Manager",
            "Administrator",
        ]

        role, accepted = QInputDialog.getItem(
            self,
            "Change role",
            "New role:",
            roles,
            0,
            False,
        )

        if not accepted:
            return

        try:
            self.admin_service.update_employee_role(
                employee_id,
                role,
            )
            self._refresh_employee_registry()
        except Exception as exc:
            self.session.rollback()
            QMessageBox.warning(
                self,
                "Role update failed",
                str(exc),
            )

    def _deactivate_employee(self) -> None:
        employee_id = self._selected_employee_id()

        if not employee_id:
            return

        if employee_id == self.employee.id:
            QMessageBox.warning(
                self,
                "Operation blocked",
                "You cannot deactivate yourself.",
            )
            return

        answer = QMessageBox.question(
            self,
            "Deactivate employee",
            "Deactivate this employee?",
            QMessageBox.Yes | QMessageBox.No,
        )

        if answer != QMessageBox.Yes:
            return

        try:
            self.admin_service.deactivate_employee(employee_id)
            self._refresh_employee_registry()
            self._sync_excel()
        except Exception as exc:
            self.session.rollback()
            QMessageBox.warning(
                self,
                "Deactivation failed",
                str(exc),
            )

    # ------------------------------------------------------------------
    # Excel
    # ------------------------------------------------------------------

    def _export_excel(self) -> None:
        path, _ = QFileDialog.getSaveFileName(
            self,
            "Export PULSE daily data",
            str(self.config.master_workbook_path),
            "Excel workbooks (*.xlsx *.xlsm)",
        )

        if path:
            self._sync_excel(
                show_success=True,
                output_path=Path(path),
            )

    def _sync_excel(
        self,
        show_success: bool = False,
        output_path: Path | None = None,
    ) -> bool:
        try:
            result = ExcelExporter(
                self.session,
                self.config.workbook_template_path,
            ).export(
                output_path
                or self.config.master_workbook_path,
                self.config.tracker_year,
            )

            if show_success:
                QMessageBox.information(
                    self,
                    "Excel export complete",
                    f"Workbook updated:\n\n{result}",
                )

            return True

        except ExcelExportError as exc:
            QMessageBox.warning(
                self,
                "Excel export failed",
                str(exc),
            )
            return False

        except Exception as exc:
            QMessageBox.warning(
                self,
                "Excel export failed",
                str(exc),
            )
            return False


def apply_style(app) -> None:
    app.setStyle("Fusion")
    app.setStyleSheet(
        """
        QMainWindow {
            background: #F4F6F8;
        }

        QWidget {
            font-family: Segoe UI;
            font-size: 10pt;
            color: #1F2937;
        }

        QTabWidget::pane {
            border: 1px solid #D5DCE3;
            background: white;
        }

        QTabBar::tab {
            background: #E7EBF0;
            padding: 9px 18px;
        }

        QTabBar::tab:selected {
            background: white;
            border-bottom: 3px solid #1F6E8C;
        }

        QLabel#pageTitle {
            font-size: 19pt;
            font-weight: 650;
            color: #17324D;
            padding: 8px 0;
        }

        QLabel#muted {
            color: #637381;
        }

        QLabel#preview {
            background: #EAF2F8;
            padding: 9px;
            border-radius: 5px;
            color: #174A6E;
        }

        QLabel#kpiValue {
            font-size: 20pt;
            font-weight: 700;
            color: #155E75;
        }

        QGroupBox {
            border: 1px solid #D5DCE3;
            border-radius: 7px;
            margin-top: 10px;
            padding: 10px;
            background: white;
        }

        QLineEdit,
        QComboBox,
        QDateEdit,
        QDoubleSpinBox,
        QTextEdit {
            background: white;
            border: 1px solid #C7D0D9;
            border-radius: 4px;
            padding: 6px;
        }

        QPushButton {
            background: #E8EDF2;
            border: 1px solid #C7D0D9;
            border-radius: 5px;
            padding: 8px 14px;
        }

        QPushButton#primaryButton {
            background: #155E75;
            color: white;
            border: none;
            font-weight: 600;
        }

        QTableWidget {
            background: white;
            gridline-color: #E0E5EA;
            border: 1px solid #D5DCE3;
        }

        QHeaderView::section {
            background: #E6ECF2;
            padding: 6px;
            font-weight: 600;
        }

        QStatusBar {
            background: #E8EDF2;
            color: #4B5563;
        }
        """
    )
