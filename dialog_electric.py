# dialog_electric.py
from PyQt5.QtWidgets import (
    QDialog, QVBoxLayout, QScrollArea, QWidget, QLabel, QLineEdit, QDialogButtonBox, QFrame, QTextEdit
)
from config_const import DEFAULT_ACCISE, DEFAULT_SYSTEM_FEE


class ProviderEditDialog(QDialog):
    """电费新增/编辑弹窗"""
    def __init__(self, data=None, parent=None):
        super().__init__(parent)
        self.setWindowTitle("运营商套餐信息｜Pacchetto fornitore energia")
        self.resize(580, 820)
        outer = QVBoxLayout(self)
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.NoFrame)
        inner = QWidget()
        layout = QVBoxLayout(inner)

        self.le_name = QLineEdit()
        self.le_fixed_supplier = QLineEdit()
        self.le_fixed_grid = QLineEdit()
        self.le_price_kwh = QLineEdit()
        self.le_price_f1 = QLineEdit()
        self.le_price_f2 = QLineEdit()
        self.le_price_f3 = QLineEdit()
        self.le_power_kw = QLineEdit()
        self.le_iva_percent = QLineEdit()
        self.le_accise_kwh = QLineEdit()
        self.le_system_fee_kwh = QLineEdit()
        self.le_annual_discount = QLineEdit()
        self.le_contract_months = QLineEdit()
        self.le_early_terminate_fee = QLineEdit()
        # 改为多行文本框
        self.te_note = QTextEdit()
        self.te_note.setMaximumHeight(140)

        fields = [
            ("套餐/运营商名称 | Nome offerta:", self.le_name),
            ("① 供应商固定月租€/月（Quota fissa 商业费，可议价）:", self.le_fixed_supplier),
            ("② 电网功率固定月租€/月（Quota potenza + DispBT，ARERA 定）:", self.le_fixed_grid),
            ("统一能源单价 €/kWh | Prezzo energia unico €/kWh:", self.le_price_kwh),
            ("F1 电价 €/kWh (周一至周五 8‑19) | Prezzo F1:", self.le_price_f1),
            ("F2 电价 €/kWh (工作日 7‑8、19‑23 及周六 7‑23) | Prezzo F2:", self.le_price_f2),
            ("F3 电价 €/kWh (夜间、周日及节假日) | Prezzo F3:", self.le_price_f3),
            ("签约功率(kW) | Potenza impegnata (kW):", self.le_power_kw),
            ("IVA 税率 % | Aliquota IVA %:", self.le_iva_percent),
            ("Accise消费税 €/kWh (国家收) | Accise €/kWh:", self.le_accise_kwh),
            ("系统附加费 €/kWh (ARERA收) | Oneri di sistema €/kWh:", self.le_system_fee_kwh),
            ("每年折扣/返现 € | Sconto/rimborso annuale €:", self.le_annual_discount),
            ("合约期限(月),0=无固定合约 | Durata contratto (mesi):", self.le_contract_months),
            ("提前解约罚金 € | Penale recesso anticipato €:", self.le_early_terminate_fee),
        ]
        for label, widget in fields:
            layout.addWidget(QLabel(label))
            layout.addWidget(widget)

        # 单独添加备注多行框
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
            fs = data.get("fixed_supplier")
            fg = data.get("fixed_grid")
            if fs is None and fg is None:
                fs = data.get("fixed_month", 0.0)
                fg = 0.0
            self.le_fixed_supplier.setText(str(fs if fs is not None else 0.0))
            self.le_fixed_grid.setText(str(fg if fg is not None else 0.0))
            self.le_price_kwh.setText(str(data.get("price_kwh", "")))
            self.le_price_f1.setText(str(data.get("price_f1", data.get("price_kwh", ""))))
            self.le_price_f2.setText(str(data.get("price_f2", data.get("price_kwh", ""))))
            self.le_price_f3.setText(str(data.get("price_f3", data.get("price_kwh", ""))))
            self.le_power_kw.setText(str(data.get("power_kw", "")))
            self.le_iva_percent.setText(str(data.get("iva_percent", 10.0)))
            self.le_accise_kwh.setText(str(data.get("accise_kwh", DEFAULT_ACCISE)))
            self.le_system_fee_kwh.setText(str(data.get("system_fee_kwh", DEFAULT_SYSTEM_FEE)))
            self.le_annual_discount.setText(str(data.get("annual_discount", 0.0)))
            self.le_contract_months.setText(str(data.get("contract_months", 0)))
            self.le_early_terminate_fee.setText(str(data.get("early_terminate_fee", 0.0)))
            self.te_note.setPlainText(data.get("note", ""))

    @staticmethod
    def _f(le, fallback=None):
        txt = le.text().strip()
        if txt == "" and fallback is not None:
            return float(fallback)
        return float(txt)

    def get_data(self):
        try:
            base = float(self.le_price_kwh.text().strip())
            sup = float(self.le_fixed_supplier.text().strip())
            grid = float(self.le_fixed_grid.text().strip())
            return {
                "name": self.le_name.text().strip(),
                "fixed_supplier": sup,
                "fixed_grid": grid,
                "fixed_month": round(sup + grid, 4),
                "price_kwh": base,
                "price_f1": self._f(self.le_price_f1, base),
                "price_f2": self._f(self.le_price_f2, base),
                "price_f3": self._f(self.le_price_f3, base),
                "power_kw": float(self.le_power_kw.text().strip()),
                "iva_percent": float(self.le_iva_percent.text().strip()),
                "accise_kwh": float(self.le_accise_kwh.text().strip()),
                "system_fee_kwh": float(self.le_system_fee_kwh.text().strip()),
                "annual_discount": float(self.le_annual_discount.text().strip()),
                "contract_months": int(self.le_contract_months.text().strip()),
                "early_terminate_fee": float(self.le_early_terminate_fee.text().strip()),
                "note": self.te_note.toPlainText().strip()
            }
        except ValueError:
            return None
