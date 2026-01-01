"""
========================================================
ConflictResolutionDialog.py — Visual Conflict Resolution
========================================================

VERSION: GAP #4 Implementation

PURPOSE:
Provide users visibility and control when Excel edits conflict with database changes.

FEATURES:
- Visual diff display (Excel vs DB values)
- Explicit user decisions (Keep DB / Overwrite DB / Skip)
- One conflict at a time (simplicity + safety)
- Transactional resolution
- Complete audit trail

========================================================
"""

import json
from typing import Any, Dict, List, Optional

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QDialog, QVBoxLayout, QHBoxLayout, QLabel, QPushButton,
    QRadioButton, QButtonGroup, QTableWidget, QTableWidgetItem,
    QMessageBox, QGroupBox
)
from PySide6.QtGui import QFont, QColor

# ============================================================
# Conflict Resolution Dialog
# ============================================================
class ConflictResolutionDialog(QDialog):
    """
    GAP #4: Visual conflict resolution UI.
    
    Displays conflicts one at a time, shows column-level diffs,
    requires explicit user decision for each row.
    """
    
    def __init__(self, conflicts: List[Dict], pk_cols: List[str], col_types: Dict[str, str], parent=None):
        super().__init__(parent)
        
        self.conflicts = conflicts
        self.pk_cols = pk_cols
        self.col_types = col_types
        self.current_index = 0
        self.resolutions = []  # [{conflict, decision}]
        
        self.setWindowTitle("Conflict Resolution")
        self.setModal(True)
        self.resize(700, 500)
        
        self._setup_ui()
        self._display_current_conflict()
    
    def _setup_ui(self):
        """Build the UI layout."""
        layout = QVBoxLayout(self)
        
        # Header
        self.lbl_header = QLabel()
        font = QFont()
        font.setBold(True)
        font.setPointSize(12)
        self.lbl_header.setFont(font)
        layout.addWidget(self.lbl_header)
        
        # PK Display
        self.lbl_pk = QLabel()
        layout.addWidget(self.lbl_pk)
        
        # Reason
        self.lbl_reason = QLabel()
        self.lbl_reason.setStyleSheet("color: #d9534f; font-weight: bold;")
        layout.addWidget(self.lbl_reason)
        
        layout.addSpacing(10)
        
        # Diff Table
        lbl_diff_title = QLabel("Differences:")
        lbl_diff_title.setStyleSheet("font-weight: bold;")
        layout.addWidget(lbl_diff_title)
        
        self.tbl_diff = QTableWidget()
        self.tbl_diff.setColumnCount(3)
        self.tbl_diff.setHorizontalHeaderLabels(["Column", "Excel Value", "Database Value"])
        self.tbl_diff.horizontalHeader().setStretchLastSection(True)
        self.tbl_diff.setEditTriggers(QTableWidget.NoEditTriggers)
        self.tbl_diff.setSelectionMode(QTableWidget.NoSelection)
        layout.addWidget(self.tbl_diff)
        
        layout.addSpacing(10)
        
        # Decision Group
        decision_group = QGroupBox("Resolution:")
        decision_layout = QVBoxLayout()
        
        self.btn_group = QButtonGroup()
        
        self.rb_keep_db = QRadioButton("Keep Database values (discard Excel edits)")
        self.rb_overwrite = QRadioButton("Overwrite Database (use Excel values)")
        self.rb_skip = QRadioButton("Skip this row (do nothing)")
        
        self.btn_group.addButton(self.rb_keep_db, 1)
        self.btn_group.addButton(self.rb_overwrite, 2)
        self.btn_group.addButton(self.rb_skip, 3)
        
        decision_layout.addWidget(self.rb_keep_db)
        decision_layout.addWidget(self.rb_overwrite)
        decision_layout.addWidget(self.rb_skip)
        
        decision_group.setLayout(decision_layout)
        layout.addWidget(decision_group)
        
        layout.addSpacing(10)
        
        # Button Row
        btn_layout = QHBoxLayout()
        
        self.btn_previous = QPushButton("< Previous")
        self.btn_previous.clicked.connect(self._on_previous)
        btn_layout.addWidget(self.btn_previous)
        
        self.btn_next = QPushButton("Next >")
        self.btn_next.clicked.connect(self._on_next)
        btn_layout.addWidget(self.btn_next)
        
        btn_layout.addStretch()
        
        self.btn_apply = QPushButton("Apply Resolution")
        self.btn_apply.clicked.connect(self._on_apply)
        self.btn_apply.setEnabled(False)  # Disabled until decision made
        self.btn_apply.setStyleSheet("background-color: #5cb85c; color: white; font-weight: bold; padding: 8px;")
        btn_layout.addWidget(self.btn_apply)
        
        self.btn_cancel = QPushButton("Cancel Save")
        self.btn_cancel.clicked.connect(self.reject)
        self.btn_cancel.setStyleSheet("background-color: #d9534f; color: white; font-weight: bold; padding: 8px;")
        btn_layout.addWidget(self.btn_cancel)
        
        layout.addLayout(btn_layout)
        
        # Connect decision change to enable Apply
        self.btn_group.buttonClicked.connect(self._on_decision_changed)
    
    def _display_current_conflict(self):
        """Display the current conflict."""
        if self.current_index >= len(self.conflicts):
            # All conflicts resolved
            self.accept()
            return
        
        conflict = self.conflicts[self.current_index]
        
        # Update header
        self.lbl_header.setText(f"Conflict {self.current_index + 1} of {len(self.conflicts)}")
        
        # Display PK
        pk_values = [conflict["excel_row"].get(pk) for pk in self.pk_cols]
        pk_display = ", ".join([f"{pk}={repr(val)}" for pk, val in zip(self.pk_cols, pk_values)])
        self.lbl_pk.setText(f"Primary Key: {pk_display}")
        
        # Display reason
        self.lbl_reason.setText(f"⚠️ Reason: {conflict['reason']}")
        
        # Display diff table
        diff_cols = conflict["diff_columns"]
        self.tbl_diff.setRowCount(len(diff_cols))
        
        row = 0
        for col_name, values in diff_cols.items():
            # Column name
            item_col = QTableWidgetItem(col_name)
            item_col.setFont(QFont("", -1, QFont.Bold))
            self.tbl_diff.setItem(row, 0, item_col)
            
            # Excel value (green background)
            excel_val = str(values["excel"]) if values["excel"] is not None else "NULL"
            item_excel = QTableWidgetItem(excel_val)
            item_excel.setBackground(QColor("#d4edda"))  # Light green
            self.tbl_diff.setItem(row, 1, item_excel)
            
            # DB value (red background)
            db_val = str(values["db"]) if values["db"] is not None else "NULL"
            item_db = QTableWidgetItem(db_val)
            item_db.setBackground(QColor("#f8d7da"))  # Light red
            self.tbl_diff.setItem(row, 2, item_db)
            
            row += 1
        
        self.tbl_diff.resizeColumnsToContents()
        
        # Clear decision
        self.btn_group.setExclusive(False)
        self.rb_keep_db.setChecked(False)
        self.rb_overwrite.setChecked(False)
        self.rb_skip.setChecked(False)
        self.btn_group.setExclusive(True)
        
        self.btn_apply.setEnabled(False)
        
        # Update navigation buttons
        self.btn_previous.setEnabled(self.current_index > 0)
        self.btn_next.setEnabled(self.current_index < len(self.conflicts) - 1)
    
    def _on_decision_changed(self):
        """Enable Apply button when decision is made."""
        self.btn_apply.setEnabled(True)
    
    def _on_previous(self):
        """Navigate to previous conflict."""
        if self.current_index > 0:
            self.current_index -= 1
            self._display_current_conflict()
    
    def _on_next(self):
        """Navigate to next conflict."""
        if self.current_index < len(self.conflicts) - 1:
            self.current_index += 1
            self._display_current_conflict()
    
    def _on_apply(self):
        """Apply the current decision and move to next."""
        # Get decision
        decision = None
        if self.rb_keep_db.isChecked():
            decision = "KEEP_DB"
        elif self.rb_overwrite.isChecked():
            decision = "OVERWRITE"
            # Confirm overwrite
            ans = QMessageBox.warning(
                self,
                "Confirm Overwrite",
                "This will overwrite the database with Excel values.\n\n"
                "The database has changed since you loaded this data.\n\n"
                "Are you sure you want to proceed?",
                QMessageBox.Yes | QMessageBox.No,
                QMessageBox.No
            )
            if ans != QMessageBox.Yes:
                return  # Cancel overwrite
        elif self.rb_skip.isChecked():
            decision = "SKIP"
        
        if not decision:
            QMessageBox.warning(self, "No Decision", "Please select a resolution option.")
            return
        
        # Store resolution
        conflict = self.conflicts[self.current_index]
        self.resolutions.append({
            "conflict": conflict,
            "decision": decision
        })
        
        # Move to next conflict
        self.current_index += 1
        
        if self.current_index >= len(self.conflicts):
            # All conflicts resolved
            self.accept()
        else:
            self._display_current_conflict()
    
    def get_resolutions(self) -> List[Dict]:
        """Return the list of resolutions."""
        return self.resolutions


# ============================================================
# Test Harness (for development)
# ============================================================
if __name__ == "__main__":
    import sys
    from PySide6.QtWidgets import QApplication
    
    app = QApplication(sys.argv)
    
    # Mock conflicts
    conflicts = [
        {
            "pk": (101, "West"),
            "pk_cols": ["id", "region"],
            "excel_row": {"id": 101, "region": "West", "quantity": 10, "price": 1200.00},
            "db_row": {"id": 101, "region": "West", "quantity": 25, "price": 1300.00},
            "diff_columns": {
                "quantity": {"excel": 10, "db": 25},
                "price": {"excel": 1200.00, "db": 1300.00}
            },
            "reason": "DB_CHANGED_SINCE_LOAD"
        },
        {
            "pk": (102, "East"),
            "pk_cols": ["id", "region"],
            "excel_row": {"id": 102, "region": "East", "quantity": 50, "price": 2000.00},
            "db_row": {"id": 102, "region": "East", "quantity": 50, "price": 2500.00},
            "diff_columns": {
                "price": {"excel": 2000.00, "db": 2500.00}
            },
            "reason": "DB_CHANGED_SINCE_LOAD"
        }
    ]
    
    dialog = ConflictResolutionDialog(conflicts, ["id", "region"], {}, None)
    result = dialog.exec()
    
    if result == QDialog.Accepted:
        print("Resolutions:")
        for res in dialog.get_resolutions():
            print(f"  PK {res['conflict']['pk']}: {res['decision']}")
    else:
        print("Cancelled")
    
    sys.exit(0)
