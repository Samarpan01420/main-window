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
