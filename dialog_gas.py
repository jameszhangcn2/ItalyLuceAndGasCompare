# dialog_gas.py
from PyQt5.QtWidgets import (
    QDialog, QVBoxLayout, QScrollArea, QWidget, QLabel, QLineEdit, QDialogButtonBox, QFrame, QTextEdit
)
from config_const import DEFAULT_GAS_ACCISE, DEFAULT_GAS_SYSFEE


class GasProviderEditDialog(QDialog):
    """燃气新增/编辑弹窗"""
    def __init__(self, data=None, parent=None):
        super().__init__(parent)
        self.setWindowTitle("燃气套餐信息｜Pacchetto Gas")
        self.resize(540, 680)
        outer = QVBoxLayout(self)
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.NoFrame)
        inner = QWidget()
        layout = QVBoxLayout(inner)

        self.le_name = QLineEdit()
        self.le_fixed_supplier = QLineEdit()
        self.le_fixed_grid = QLineEdit()
        self.le_price_sm3 = QLineEdit()
        self.le_iva_percent = QLineEdit()
        self.le_accise_sm3 = QLineEdit()
        self.le_system_fee_sm3 = QLineEdit()
        self.le_annual_discount = QLineEdit()
        self.le_contract_months = QLineEdit()
        self.le_early_terminate_fee = QLineEdit()
        # 多行备注文本框
        self.te_note = QTextEdit()
        self.te_note.setMaximumHeight(140)

        fields = [
            ("套餐名称 | Nome offerta gas:", self.le_name),
            ("①供应商固定月租€ | Quota fissa fornitore €/mese:", self.le_fixed_supplier),
            ("②燃气管网固定月租€ | Quota rete gas €/mese:", self.le_fixed_grid),
            ("燃气单价 €/sm³ | Prezzo gas €/sm³:", self.le_price_sm3),
            ("IVA税率 % | Aliquota IVA %:", self.le_iva_percent),
            ("燃气Accise €/sm³ | Accise gas €/sm³:", self.le_accise_sm3),
            ("燃气系统费 €/sm³ | Oneri sistema gas €/sm³:", self.le_system_fee_sm3),
            ("每年折扣返现€ | Sconto annuo €:", self.le_annual_discount),
            ("合约期限(月) | Durata contratto (mesi):", self.le_contract_months),
            ("提前解约罚金€ | Penale recesso anticipato €:", self.le_early_terminate_fee),
        ]
        for label, widget in fields:
            layout.addWidget(QLabel(label))
            layout.addWidget(widget)

        layout.addWidget(QLabel("备注 | Note:"))
        layout.addWidget(self.te_note)

        scroll.setWidget(inner)
        outer.addWidget(scroll)
        btn_box = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        btn_box.accepted.connect(self.accept)
        btn_box.rejected.connect(self.reject)
        outer.addWidget(btn_box)

        if data:
            self.le_name.setText(data.get("name", ""))
            fs = data.get("gas_fixed_supplier")
            fg = data.get("gas_fixed_grid")
            if fs is None and fg is None:
                fs = data.get("gas_fixed_month", 0.0)
                fg = 0.0
            self.le_fixed_supplier.setText(str(fs if fs is not None else 0.0))
            self.le_fixed_grid.setText(str(fg if fg is not None else 0.0))
            self.le_price_sm3.setText(str(data.get("price_sm3", "")))
            self.le_iva_percent.setText(str(data.get("gas_iva", 10.0)))
            self.le_accise_sm3.setText(str(data.get("gas_accise", DEFAULT_GAS_ACCISE)))
            self.le_system_fee_sm3.setText(str(data.get("gas_sysfee", DEFAULT_GAS_SYSFEE)))
            self.le_annual_discount.setText(str(data.get("gas_annual_discount",0.0)))
            self.le_contract_months.setText(str(data.get("gas_contract_months",0)))
            self.le_early_terminate_fee.setText(str(data.get("gas_early_fee",0.0)))
            self.te_note.setPlainText(data.get("note",""))

    @staticmethod
    def _f(le, fallback=None):
        txt = le.text().strip()
        if txt == "" and fallback is not None:
            return float(fallback)
        return float(txt)

    def get_data(self):
        try:
            sup = float(self.le_fixed_supplier.text().strip())
            grid = float(self.le_fixed_grid.text().strip())
            return {
                "name": self.le_name.text().strip(),
                "gas_fixed_supplier": sup,
                "gas_fixed_grid": grid,
                "gas_fixed_month": round(sup+grid,4),
                "price_sm3": float(self.le_price_sm3.text().strip()),
                "gas_iva": float(self.le_iva_percent.text().strip()),
                "gas_accise": float(self.le_accise_sm3.text().strip()),
                "gas_sysfee": float(self.le_system_fee_sm3.text().strip()),
                "gas_annual_discount": float(self.le_annual_discount.text().strip()),
                "gas_contract_months": int(self.le_contract_months.text().strip()),
                "gas_early_fee": float(self.le_early_terminate_fee.text().strip()),
                "note": self.te_note.toPlainText().strip()
            }
        except ValueError:
            return None
