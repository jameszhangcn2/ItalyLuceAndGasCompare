import sys
import os
import yaml
from PyQt5.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QTableWidget, QTableWidgetItem, QPushButton, QLineEdit, QLabel,
    QFileDialog, QMessageBox, QColorDialog, QComboBox, QInputDialog,
    QTabWidget, QTextEdit, QHeaderView
)
from PyQt5.QtGui import QColor, QFontMetrics
from PyQt5.QtCore import Qt
from config_const import (
    ANNUAL_KWH_BASE, DEFAULT_F1_RATIO, DEFAULT_F2_RATIO, DEFAULT_F3_RATIO,
    DEFAULT_ACCISE, DEFAULT_SYSTEM_FEE,
    ANNUAL_SM3_BASE, DEFAULT_GAS_ACCISE, DEFAULT_GAS_SYSFEE,
    C_NAME, C_TOTAL
)
from dialog_electric import ProviderEditDialog
from dialog_gas import GasProviderEditDialog

try:
    import openpyxl
    HAS_XLSX = True
except ImportError:
    HAS_XLSX = False

from PyQt5.QtWidgets import QTableWidget, QFrame, QHeaderView
from PyQt5.QtCore import Qt

class FrozenFirstColumnOverlayTableWidget(QTableWidget):
    def __init__(self, parent=None):
        super().__init__(parent)
        self._frozen_table = QTableWidget(self.viewport())
        self._frozen_table.setFocusPolicy(Qt.NoFocus)
        self._frozen_table.horizontalHeader().hide()
        self._frozen_table.verticalHeader().hide()
        self._frozen_table.setFrameShape(QFrame.NoFrame)
        self._frozen_table.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self._frozen_table.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self._frozen_table.setEditTriggers(QTableWidget.NoEditTriggers)

        # 垂直滚动同步
        self.verticalScrollBar().valueChanged.connect(self._frozen_table.verticalScrollBar().setValue)
        self._frozen_table.verticalScrollBar().valueChanged.connect(self.verticalScrollBar().setValue)

        # 点击冻结列选中行
        self._frozen_table.mousePressEvent = self._on_frozen_mouse_press

        # 信号绑定
        self.horizontalScrollBar().valueChanged.connect(self._update_frozen_geo)
        self.viewport().resizeEvent = self._viewport_resize
        self.model().rowsInserted.connect(self._update_frozen_data)
        self.model().rowsRemoved.connect(self._update_frozen_data)
        self.model().dataChanged.connect(self._update_frozen_data)
        self.selectionModel().selectionChanged.connect(self._sync_frozen_selection)
        # 表头拖动列宽变化时刷新
        self.horizontalHeader().sectionResized.connect(self._on_col_resize)

        # 第一列最小宽度保护
        self.horizontalHeader().setMinimumSectionSize(220)
        self.setColumnWidth(0, 300)

        self._frozen_table.show()
        self._update_frozen_geo()
        self._update_frozen_data()

    def _on_frozen_mouse_press(self, event):
        idx = self._frozen_table.indexAt(event.pos())
        if idx.isValid():
            self.selectRow(idx.row())

    def _viewport_resize(self, event):
        QTableWidget.viewportEvent(self, event)
        self._update_frozen_geo()

    def _on_col_resize(self, section, old, new):
        if section == 0:
            self._update_frozen_geo()
            self._update_frozen_data()

    def _update_frozen_geo(self):
        col0_width = self.columnWidth(0)
        rect = self.viewport().rect()
        self._frozen_table.setGeometry(rect.x(), rect.y(), col0_width, rect.height())
        # 悬浮内部那一列强制和主表第一列一样宽
        self._frozen_table.setColumnWidth(0, col0_width)

    def _update_frozen_data(self):
        row_cnt = self.rowCount()
        self._frozen_table.setRowCount(row_cnt)
        self._frozen_table.setColumnCount(1)
        for r in range(row_cnt):
            src_item = self.item(r, 0)
            if src_item:
                it = QTableWidgetItem(src_item.text())
                it.setBackground(src_item.background())
                it.setForeground(src_item.foreground())
                it.setFont(src_item.font())
                it.setFlags(Qt.NoItemFlags)
                self._frozen_table.setItem(r, 0, it)
        self._frozen_table.verticalScrollBar().setValue(self.verticalScrollBar().value())
        self._sync_frozen_selection()

    def _sync_frozen_selection(self):
        self._frozen_table.clearSelection()
        for idx in self.selectedIndexes():
            if idx.column() == 0:
                self._frozen_table.selectRow(idx.row())

    def resizeColumnToContents(self, column):
        super().resizeColumnToContents(column)
        if column == 0:
            self._update_frozen_geo()
            self._update_frozen_data()

    def setColumnWidth(self, col, width):
        super().setColumnWidth(col, width)
        if col == 0:
            self._update_frozen_geo()
            self._update_frozen_data()


class MainCompareWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle(f"意大利电+燃气比价工具｜Energia & Gas Compare")
        self.resize(2100, 900)
        # ========== 电费数据 ==========
        self.provider_list = []
        self.sort_column = 0
        self.sort_asc = True
        self.usage_years = 2.0
        self.highlight_color = QColor(200, 255, 200)
        self.filter_note_text = ""
        self.kwh_f1 = round(ANNUAL_KWH_BASE * DEFAULT_F1_RATIO, 2)
        self.kwh_f2 = round(ANNUAL_KWH_BASE * DEFAULT_F2_RATIO, 2)
        self.kwh_f3 = round(ANNUAL_KWH_BASE * DEFAULT_F3_RATIO, 2)
        # ========== 燃气数据 ==========
        self.gas_list = []
        self.gas_sort_col = 0
        self.gas_sort_asc = True
        self.gas_usage_years = 2.0
        self.gas_highlight = QColor(210, 240, 255)
        self.gas_filter_note = ""
        self.annual_sm3 = ANNUAL_SM3_BASE
        self.current_gas_bill_data = None

        central = QWidget()
        self.setCentralWidget(central)
        main_layout = QVBoxLayout(central)

        # ==========全局操作按钮栏：导入/保存YAML，全部导入导出 ==========
        global_btn_layout = QHBoxLayout()
        self.btn_import_yaml = QPushButton("📂导入YAML")
        self.btn_save_yaml = QPushButton("💾手动保存YAML")
        self.btn_export_all_excel = QPushButton("📊导出全部(电+气)Excel")
        self.btn_import_excel = QPushButton("📥导入Excel")
        global_btn_layout.addWidget(self.btn_import_yaml)
        global_btn_layout.addWidget(self.btn_save_yaml)
        global_btn_layout.addWidget(self.btn_export_all_excel)
        global_btn_layout.addWidget(self.btn_import_excel)
        global_btn_layout.addStretch()
        main_layout.addLayout(global_btn_layout)

        # 绑定全局按钮信号
        self.btn_import_yaml.clicked.connect(self.import_yaml)
        self.btn_save_yaml.clicked.connect(self.save_yaml_manual)
        self.btn_export_all_excel.clicked.connect(self.export_all_excel)
        self.btn_import_excel.clicked.connect(self.import_excel_all)

        self.tab_widget = QTabWidget()
        # Tab0 电费比价
        self.tab_electric = QWidget()
        # Tab1 电费账单详解
        self.tab_electric_bill = QWidget()
        # Tab2 燃气比价
        self.tab_gas = QWidget()
        # Tab3 燃气账单详解
        self.tab_gas_bill = QWidget()
        self.tab_widget.addTab(self.tab_electric, "📊电费比价｜Confronto Luce")
        self.tab_widget.addTab(self.tab_electric_bill, "📄电费账单详解｜Bolletta Luce")
        self.tab_widget.addTab(self.tab_gas, "⛽燃气比价｜Confronto Gas")
        self.tab_widget.addTab(self.tab_gas_bill, "📄燃气账单详解｜Bolletta Gas")

        self.setup_electric_tab()
        self.setup_electric_bill_tab()
        self.setup_gas_tab()
        self.setup_gas_bill_tab()

        main_layout.addWidget(self.tab_widget)

        self.load_yaml()
        self.refresh_electric_table()
        self.refresh_gas_table()
    # ==================== 电费页面初始化 ====================
    def setup_electric_tab(self):
        tab1_layout = QVBoxLayout(self.tab_electric)
        top_layout = QHBoxLayout()
        top_layout.addWidget(QLabel("⏱使用年限(年) | Durata utilizzo:"))
        self.le_usage_year = QLineEdit(str(self.usage_years))
        self.le_usage_year.setMaximumWidth(80)
        top_layout.addWidget(self.le_usage_year)
        top_layout.addSpacing(16)
        top_layout.addWidget(QLabel("🔍备注过滤 | Filtro note:"))
        self.le_filter_note = QLineEdit()
        self.le_filter_note.setPlaceholderText("关键词过滤备注，清空显示全部")
        self.le_filter_note.setMaximumWidth(220)
        top_layout.addWidget(self.le_filter_note)
        top_layout.addSpacing(16)
        self.cmb_color_preset = QComboBox()
        self.cmb_color_preset.addItems(["浅绿色(默认)", "浅蓝色", "浅黄色", "浅粉色"])
        top_layout.addWidget(self.cmb_color_preset)
        self.btn_pick_color = QPushButton("自定义取色 | Scegli colore")
        top_layout.addWidget(self.btn_pick_color)
        top_layout.addStretch()
        tab1_layout.addLayout(top_layout)

        kwh_layout = QHBoxLayout()
        kwh_layout.addWidget(QLabel("年用电量拆分 | Consumo annuo per fascia:"))
        kwh_layout.addWidget(QLabel("F1 kWh:"))
        self.le_kwh_f1 = QLineEdit(str(self.kwh_f1))
        self.le_kwh_f1.setMaximumWidth(90)
        kwh_layout.addWidget(self.le_kwh_f1)
        kwh_layout.addWidget(QLabel("F2 kWh:"))
        self.le_kwh_f2 = QLineEdit(str(self.kwh_f2))
        self.le_kwh_f2.setMaximumWidth(90)
        kwh_layout.addWidget(self.le_kwh_f2)
        kwh_layout.addWidget(QLabel("F3 kWh:"))
        self.le_kwh_f3 = QLineEdit(str(self.kwh_f3))
        self.le_kwh_f3.setMaximumWidth(90)
        kwh_layout.addWidget(self.le_kwh_f3)
        self.lbl_kwh_total = QLabel("")
        kwh_layout.addWidget(self.lbl_kwh_total)
        self.btn_reset_kwh = QPushButton("按基准重置 | Ripristina")
        kwh_layout.addWidget(self.btn_reset_kwh)
        kwh_layout.addStretch()
        tab1_layout.addLayout(kwh_layout)

        btn_layout = QHBoxLayout()
        self.btn_add = QPushButton("新增套餐 | Aggiungi offerta")
        self.btn_edit = QPushButton("编辑选中 | Modifica")
        self.btn_del = QPushButton("删除选中 | Elimina")
        self.btn_tax_all = QPushButton("批量设置税费 | Accise+Oneri a tutti")
        self.btn_export_excel = QPushButton("导出Excel | Esporta Excel")
        btn_layout.addWidget(self.btn_add)
        btn_layout.addWidget(self.btn_edit)
        btn_layout.addWidget(self.btn_del)
        btn_layout.addWidget(self.btn_tax_all)
        btn_layout.addStretch()
        btn_layout.addWidget(self.btn_export_excel)

        self.table = FrozenFirstColumnOverlayTableWidget()
        self.headers = [
            "套餐名称\nNome offerta",
            "①供应商固定月租€\nQuota fissa €",
            "②电网功率月租€\nQuota potenza €",
            "固定月租合计€\nTotale fisso €",
            "统一单价€/kWh\nPrezzo unico",
            "F1电价€/kWh\nPrezzo F1",
            "F2电价€/kWh\nPrezzo F2",
            "F3电价€/kWh\nPrezzo F3",
            "Accise€/kWh\nAccise",
            "系统费€/kWh\nOneri sistema",
            "全含单价€/kWh\nPrezzo tutto incluso",
            "签约功率kW\nPotenza kW",
            "IVA%\nAliquota IVA",
            "合约期(月)\nDurata contr.",
            "解约罚金€\nPenale recesso",
            "🏷供应商年费€\nCosto fornitore €",
            "⚡系统附加年费€\nOneri sistema €",
            "裸年费合计€\nTotale lordo €",
            "含税年费€\nCosto IVA incl. €",
            "年返现折扣€\nSconto annuo €",
            "✅最终实际年费€\nCosto annuo finale €",
            "📌总支出(含解约罚金)€\nSpesa totale €",
            "备注\nNote"
        ]
        self.table.setColumnCount(len(self.headers))
        self.table.setHorizontalHeaderLabels(self.headers)
        h_header = self.table.horizontalHeader()
        h_header.setDefaultAlignment(Qt.AlignHCenter | Qt.AlignVCenter)
        h_header.setSectionResizeMode(QHeaderView.Interactive)
        h_header.setMinimumHeight(62)
        self.table.setHorizontalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        self.table.setVerticalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        self.table.setSortingEnabled(False)
        self.table.horizontalHeader().sectionClicked.connect(self.on_header_click)
        self.table.itemSelectionChanged.connect(self.on_table_selection_changed)
        self.preset_electric_col_width()
        tab1_layout.addLayout(btn_layout)
        tab1_layout.addWidget(self.table)

        self.le_usage_year.textChanged.connect(self.on_usage_year_change)
        self.le_filter_note.textChanged.connect(self.on_note_filter_change)
        for le in (self.le_kwh_f1, self.le_kwh_f2, self.le_kwh_f3):
            le.textChanged.connect(self.on_usage_year_change)
        self.btn_reset_kwh.clicked.connect(self.reset_kwh_split)
        self.cmb_color_preset.currentIndexChanged.connect(self.on_preset_color_select)
        self.btn_pick_color.clicked.connect(self.open_color_dialog)
        self.btn_add.clicked.connect(self.add_provider)
        self.btn_edit.clicked.connect(self.edit_selected)
        self.btn_del.clicked.connect(self.delete_selected)
        self.btn_tax_all.clicked.connect(self.set_tax_for_all)
        self.btn_export_excel.clicked.connect(self.export_to_excel)

    def setup_electric_bill_tab(self):
        tab2_layout = QVBoxLayout(self.tab_electric_bill)
        lbl_title = QLabel("📄 Bolletta Dettaglio｜电费账单详解（ARERA新规）")
        f_title = lbl_title.font()
        f_title.setPointSize(13)
        f_title.setBold(True)
        lbl_title.setFont(f_title)
        tab2_layout.addWidget(lbl_title)
        self.txt_rule_e = QTextEdit()
        self.txt_rule_e.setReadOnly(True)
        self.txt_rule_e.setMaximumHeight(240)
        rule_text = """【ARERA Cosa cambia 新规说明】
✅ Prezzo luce (€/kWh)
    合并：Componente Energia + Corrispettivo di Sbilanciamento
✅ Quota fissa (€/POD/anno)
    合并：Corrispettivo di Commercializzazione e Vendita + DispBT
✅ CDispD (€/kWh)
    合并：Oneri di approvvigionamento della capacità + Corrispettivo di dispacciamento
法定固定类项目（所有供应商一致）：
• Accise：电力消费税
• Oneri di sistema：ARERA系统附加费
• IVA：增值税（居民一般 10%）
👉 供应商可协商：Prezzo luce、供应商部分Quota fissa
👉 ARERA国家统一：电网功率费、Accise、系统附加费
💡使用方法：回到【电费比价】Tab，点击表格任意一行套餐，本面板自动生成年度账单分项测算。
"""
        self.txt_rule_e.setText(rule_text)
        tab2_layout.addWidget(self.txt_rule_e)
        lbl_sub = QLabel("📊 选中套餐年度分项测算")
        f_sub = lbl_sub.font()
        f_sub.setBold(True)
        lbl_sub.setFont(f_sub)
        tab2_layout.addWidget(lbl_sub)
        self.table_bill_e = QTableWidget()
        bill_headers = ["项目 Voce", "金额 Importo (€)", "说明 Note"]
        self.table_bill_e.setColumnCount(len(bill_headers))
        self.table_bill_e.setHorizontalHeaderLabels(bill_headers)
        bh = self.table_bill_e.horizontalHeader()
        bh.setSectionResizeMode(QHeaderView.Stretch)
        self.table_bill_e.setWordWrap(True)
        self.table_bill_e.setTextElideMode(Qt.ElideNone)
        tab2_layout.addWidget(self.table_bill_e)
        self.lbl_bill_warn_e = QLabel("⚠️仅为程序估算，最终以供应商正式纸质账单为准；部分套餐罚金为动态值需要人工评估风险。")
        self.lbl_bill_warn_e.setStyleSheet("color:#882222;")
        tab2_layout.addWidget(self.lbl_bill_warn_e)

    def setup_gas_tab(self):
        tab_g_layout = QVBoxLayout(self.tab_gas)
        top_g_layout = QHBoxLayout()
        top_g_layout.addWidget(QLabel("⏱燃气预计使用年限 | Durata utilizzo gas(anni):"))
        self.le_gas_year = QLineEdit(str(self.gas_usage_years))
        self.le_gas_year.setMaximumWidth(80)
        top_g_layout.addWidget(self.le_gas_year)
        top_g_layout.addSpacing(16)
        top_g_layout.addWidget(QLabel("📅年燃气消耗量 sm³ | Consumo annuo sm³:"))
        self.le_annual_sm3 = QLineEdit(str(self.annual_sm3))
        self.le_annual_sm3.setMaximumWidth(100)
        top_g_layout.addWidget(self.le_annual_sm3)
        top_g_layout.addSpacing(16)
        top_g_layout.addWidget(QLabel("🔍备注过滤 | Filtro note:"))
        self.le_gas_filter = QLineEdit()
        self.le_gas_filter.setMaximumWidth(220)
        top_g_layout.addWidget(self.le_gas_filter)
        top_g_layout.addStretch()
        tab_g_layout.addLayout(top_g_layout)

        btn_g_layout = QHBoxLayout()
        self.btn_gas_add = QPushButton("新增燃气套餐 | Aggiungi Gas")
        self.btn_gas_edit = QPushButton("编辑选中 | Modifica")
        self.btn_gas_del = QPushButton("删除选中 | Elimina")
        self.btn_gas_tax = QPushButton("批量设置燃气税费｜Imposta tutti")
        self.btn_gas_export = QPushButton("导出Excel｜Esporta Excel")
        btn_g_layout.addWidget(self.btn_gas_add)
        btn_g_layout.addWidget(self.btn_gas_edit)
        btn_g_layout.addWidget(self.btn_gas_del)
        btn_g_layout.addWidget(self.btn_gas_tax)
        btn_g_layout.addStretch()
        btn_g_layout.addWidget(self.btn_gas_export)

        self.table_gas = FrozenFirstColumnOverlayTableWidget()
        gas_headers = [
            "套餐名称\nNome offerta",
            "①供应商固定月租€\nQuota fissa fornitore €",
            "②管网固定月租€\nQuota rete gas €",
            "固定月租合计€\nTotale fisso €",
            "燃气单价€/sm³\nPrezzo gas €/sm³",
            "Gas Accise€/sm³\nAccise gas",
            "Gas系统费€/sm³\nOneri sistema gas",
            "IVA%\nAliquota IVA",
            "合约期(月)\nDurata contr.",
            "解约罚金€\nPenale recesso",
            "🏷燃气供应商年费€\nCosto fornitore gas €",
            "⚡燃气系统附加年费€\nOneri sistema gas €",
            "裸年费合计€\nTotale lordo €",
            "含税年费€\nCosto IVA incl. €",
            "年返现折扣€\nSconto annuo €",
            "✅燃气最终年费€\nCosto annuo finale €",
            "📌总支出(含罚金)€\nSpesa totale €",
            "备注\nNote"
        ]
        self.table_gas.setColumnCount(len(gas_headers))
        self.table_gas.setHorizontalHeaderLabels(gas_headers)
        gh = self.table_gas.horizontalHeader()
        gh.setDefaultAlignment(Qt.AlignHCenter | Qt.AlignVCenter)
        gh.setSectionResizeMode(QHeaderView.Interactive)
        gh.setMinimumHeight(62)
        self.table_gas.setHorizontalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        self.table_gas.setVerticalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        self.table_gas.setSortingEnabled(False)
        self.table_gas.horizontalHeader().sectionClicked.connect(self.on_gas_header_click)
        self.table_gas.itemSelectionChanged.connect(self.on_gas_table_sel_changed)
        self.preset_gas_col_width(gas_headers)
        tab_g_layout.addLayout(btn_g_layout)
        tab_g_layout.addWidget(self.table_gas)

        self.le_gas_year.textChanged.connect(self.gas_param_change)
        self.le_annual_sm3.textChanged.connect(self.gas_param_change)
        self.le_gas_filter.textChanged.connect(self.gas_param_change)
        self.btn_gas_add.clicked.connect(self.gas_add)
        self.btn_gas_edit.clicked.connect(self.gas_edit)
        self.btn_gas_del.clicked.connect(self.gas_delete)
        self.btn_gas_tax.clicked.connect(self.gas_batch_tax)
        self.btn_gas_export.clicked.connect(self.gas_export_excel)

    def setup_gas_bill_tab(self):
        tab_gb_layout = QVBoxLayout(self.tab_gas_bill)
        lbl_gb_title = QLabel("📄燃气账单详解｜Bolletta Gas Dettaglio")
        ft = lbl_gb_title.font()
        ft.setPointSize(13)
        ft.setBold(True)
        lbl_gb_title.setFont(ft)
        tab_gb_layout.addWidget(lbl_gb_title)
        self.txt_gas_note = QTextEdit()
        self.txt_gas_note.setReadOnly(True)
        self.txt_gas_note.setMaximumHeight(180)
        gas_text = """意大利民用燃气账单说明：
• Quota fissa fornitore：供应商商业固定费（可议价）
• Quota rete gas：管网固定费，ARERA监管统一
• Prezzo gas €/sm³：燃气每立方米单价
• Accise gas：燃气消费税，国家统一
• Oneri sistema gas：燃气系统附加费
• IVA居民燃气常用10%税率
💡回到【⛽燃气比价】Tab点击表格行，自动生成本面板测算。
⚠️仅程序估算，实际以燃气公司正式账单为准。
"""
        self.txt_gas_note.setText(gas_text)
        tab_gb_layout.addWidget(self.txt_gas_note)
        btn_row = QHBoxLayout()
        self.btn_export_gas_bill = QPushButton("💾导出燃气账单明细｜Esporta bolletta gas")
        btn_row.addWidget(self.btn_export_gas_bill)
        btn_row.addStretch()
        tab_gb_layout.addLayout(btn_row)
        self.table_gas_bill = QTableWidget()
        gbill_head = ["项目 Voce", "金额 Importo (€)", "说明 Note"]
        self.table_gas_bill.setColumnCount(len(gbill_head))
        self.table_gas_bill.setHorizontalHeaderLabels(gbill_head)
        gbh = self.table_gas_bill.horizontalHeader()
        gbh.setSectionResizeMode(QHeaderView.Stretch)
        self.table_gas_bill.setWordWrap(True)
        self.table_gas_bill.setTextElideMode(Qt.ElideNone)
        tab_gb_layout.addWidget(self.table_gas_bill)
        self.lbl_gas_warn = QLabel("⚠️本测算仅用于比价，最终以供应商正式燃气账单为准。")
        self.lbl_gas_warn.setStyleSheet("color:#882222;")
        tab_gb_layout.addWidget(self.lbl_gas_warn)
        self.btn_export_gas_bill.clicked.connect(self.export_current_gas_bill)
    # ========= 电费工具 =========
    def preset_electric_col_width(self):
        fm = QFontMetrics(self.table.horizontalHeader().font())
        for i, h in enumerate(self.headers):
            lines = h.split("\n")
            try:
                w = max(fm.horizontalAdvance(line) for line in lines)
            except AttributeError:
                w = max(fm.width(line) for line in lines)
            self.table.setColumnWidth(i, w + 26)
        self.table.horizontalHeader().setMinimumSectionSize(180)
        self.table.setColumnWidth(0, 240)
        last = len(self.headers) - 1
        self.table.setColumnWidth(last, self.table.columnWidth(last) * 10)

    def parse_usage_year(self):
        try:
            return max(0.01, float(self.le_usage_year.text().strip()))
        except ValueError:
            return 2.0

    def parse_kwhs(self):
        def _p(le):
            try:
                return max(0.0, float(le.text().strip()))
            except ValueError:
                return 0.0
        self.kwh_f1 = _p(self.le_kwh_f1)
        self.kwh_f2 = _p(self.le_kwh_f2)
        self.kwh_f3 = _p(self.le_kwh_f3)
        total = self.kwh_f1 + self.kwh_f2 + self.kwh_f3
        self.lbl_kwh_total.setText(f"合计 Total: {total:.2f} kWh")
        return total

    def reset_kwh_split(self):
        self.le_kwh_f1.setText(str(round(ANNUAL_KWH_BASE * DEFAULT_F1_RATIO, 2)))
        self.le_kwh_f2.setText(str(round(ANNUAL_KWH_BASE * DEFAULT_F2_RATIO, 2)))
        self.le_kwh_f3.setText(str(round(ANNUAL_KWH_BASE * DEFAULT_F3_RATIO, 2)))

    def on_usage_year_change(self):
        self.usage_years = self.parse_usage_year()
        self.refresh_electric_table()

    def on_note_filter_change(self, text):
        self.filter_note_text = text.strip().lower()
        self.refresh_electric_table()

    def on_preset_color_select(self, idx):
        cmap = {0: QColor(200, 255, 200), 1: QColor(200, 230, 255), 2: QColor(255, 255, 200), 3: QColor(255, 220, 230)}
        self.highlight_color = cmap.get(idx, QColor(200, 255, 200))
        self.refresh_electric_table()

    def open_color_dialog(self):
        dlg = QColorDialog(self.highlight_color, self)
        dlg.setOption(QColorDialog.DontUseNativeDialog)
        if dlg.exec_():
            self.highlight_color = dlg.currentColor()
            self.refresh_electric_table()

    def set_tax_for_all(self):
        if not self.provider_list:
            QMessageBox.information(self, "提示 | Info", "还没有套餐数据")
            return
        accise, ok1 = QInputDialog.getDouble(self, "Accise 消费税 | Accise", "统一 Accise €/kWh:", DEFAULT_ACCISE, 0, 1, 6)
        if not ok1:
            return
        sysfee, ok2 = QInputDialog.getDouble(self, "系统附加费 | Oneri di sistema", "统一系统费 €/kWh:", DEFAULT_SYSTEM_FEE, 0, 1, 6)
        if not ok2:
            return
        for rec in self.provider_list:
            rec["accise_kwh"] = accise
            rec["system_fee_kwh"] = sysfee
        self.refresh_electric_table()
        QMessageBox.information(self, "完成 | Completato", f"已设置 Accise={accise}, 系统费={sysfee}")

    def get_fixed(self, rec):
        fs = rec.get("fixed_supplier")
        fg = rec.get("fixed_grid")
        if fs is None and fg is None:
            fs = rec.get("fixed_month", 0.0)
            fg = 0.0
        fs = fs or 0.0
        fg = fg or 0.0
        return round(fs, 4), round(fg, 4), round(fs + fg, 4)

    def get_prices(self, rec):
        base = rec.get("price_kwh", 0.0)
        return (rec.get("price_f1", base), rec.get("price_f2", base), rec.get("price_f3", base))

    def get_all_in_price(self, rec):
        total = self.kwh_f1 + self.kwh_f2 + self.kwh_f3
        p1, p2, p3 = self.get_prices(rec)
        if total <= 0:
            ep = rec.get("price_kwh", 0.0)
        else:
            ep = (self.kwh_f1 * p1 + self.kwh_f2 * p2 + self.kwh_f3 * p3) / total
        return ep + rec.get("accise_kwh", 0) + rec.get("system_fee_kwh", 0)

    def split_cost(self, rec):
        fs, fg, _ = self.get_fixed(rec)
        total_kwh = self.kwh_f1 + self.kwh_f2 + self.kwh_f3
        p1, p2, p3 = self.get_prices(rec)
        if total_kwh <= 0:
            eff_kwh = ANNUAL_KWH_BASE
            energy_supplier = ANNUAL_KWH_BASE * rec.get("price_kwh", 0.0)
        else:
            eff_kwh = total_kwh
            energy_supplier = self.kwh_f1 * p1 + self.kwh_f2 * p2 + self.kwh_f3 * p3
        supplier_cost = fs * 12 + energy_supplier
        system_cost = fg * 12 + eff_kwh * (rec.get("accise_kwh", 0) + rec.get("system_fee_kwh", 0))
        return round(supplier_cost, 2), round(system_cost, 2), round(supplier_cost + system_cost, 2)

    def calc_all_cost(self, rec):
        supplier, system, bare = self.split_cost(rec)
        tax_inc = bare * (1 + rec.get("iva_percent", 0) / 100)
        final = tax_inc - rec.get("annual_discount", 0)
        return bare, round(tax_inc, 2), round(final, 2)

    def calc_total_with_penalty(self, rec, final_annual, use_years):
        cy = rec.get("contract_months", 0) / 12.0
        total = final_annual * use_years
        if cy > 0 and use_years < cy:
            total += rec.get("early_terminate_fee", 0)
        return round(total, 2)

    def refresh_electric_table(self):
        self.usage_years = self.parse_usage_year()
        self.parse_kwhs()
        self.table.setRowCount(0)
        temp = []
        for item in self.provider_list:
            nl = item.get("note", "").lower()
            if self.filter_note_text and self.filter_note_text not in nl:
                continue
            sup, sysc, bare = self.split_cost(item)
            ti = round(bare * (1 + item.get("iva_percent", 0) / 100), 2)
            fin = round(ti - item.get("annual_discount", 0), 2)
            tp = self.calc_total_with_penalty(item, fin, self.usage_years)
            temp.append((item, sup, sysc, bare, ti, fin, tp))
        min_t = min((x[6] for x in temp), default=None)
        for item, sup, sysc, bare, ti, fin, tp in temp:
            row = self.table.rowCount()
            self.table.insertRow(row)
            fs, fg, ftot = self.get_fixed(item)
            p1, p2, p3 = self.get_prices(item)
            allin = self.get_all_in_price(item)
            cols = [
                item.get("name", ""),
                f"{fs:.2f}", f"{fg:.2f}", f"{ftot:.2f}",
                f"{item.get('price_kwh', 0):.4f}",
                f"{p1:.4f}", f"{p2:.4f}", f"{p3:.4f}",
                f"{item.get('accise_kwh', 0):.4f}",
                f"{item.get('system_fee_kwh', 0):.4f}",
                f"{allin:.4f}",
                f"{item.get('power_kw', 0):.1f}",
                f"{item.get('iva_percent', 0):.1f}",
                f"{item.get('contract_months', 0)}",
                f"{item.get('early_terminate_fee', 0):.2f}",
                f"{sup:.2f}", f"{sysc:.2f}", f"{bare:.2f}",
                f"{ti:.2f}", f"{item.get('annual_discount', 0):.2f}",
                f"{fin:.2f}", f"{tp:.2f}",
                item.get("note", "")
            ]
            numcols = list(range(1, 22))
            ismin = (min_t is not None) and abs(tp - min_t) < 0.001
            for ci, val in enumerate(cols):
                cell = QTableWidgetItem(val)
                cell.setFlags(cell.flags() & ~Qt.ItemIsEditable)
                if ci in numcols:
                    try:
                        cell.setData(Qt.UserRole, float(val))
                    except:
                        cell.setData(Qt.UserRole, 0)
                if ismin:
                    cell.setBackground(self.highlight_color)
                self.table.setItem(row, ci, cell)

    def on_header_click(self, col):
        if self.sort_column == col:
            self.sort_asc = not self.sort_asc
        else:
            self.sort_column = col
            self.sort_asc = True
        self.provider_list.sort(key=lambda x: self._sort_key(x, col), reverse=not self.sort_asc)
        self.refresh_electric_table()

    def _sort_key(self, rec, col):
        fs, fg, ftot = self.get_fixed(rec)
        sup, sysc, bare = self.split_cost(rec)
        ti = round(bare * (1 + rec.get("iva_percent", 0) / 100), 2)
        fin = round(ti - rec.get("annual_discount", 0), 2)
        tp = self.calc_total_with_penalty(rec, fin, self.usage_years)
        p1, p2, p3 = self.get_prices(rec)
        mapping = {
            0: rec.get("name", "").lower(), 1: fs, 2: fg, 3: ftot,
            4: rec.get("price_kwh", 0), 5: p1, 6: p2, 7: p3,
            8: rec.get("accise_kwh", 0), 9: rec.get("system_fee_kwh", 0),
            10: self.get_all_in_price(rec), 11: rec.get("power_kw", 0),
            12: rec.get("iva_percent", 0), 13: rec.get("contract_months", 0),
            14: rec.get("early_terminate_fee", 0), 15: sup, 16: sysc, 17: bare,
            18: ti, 19: rec.get("annual_discount", 0), 20: fin, 21: tp, 22: rec.get("note", "").lower()
        }
        return mapping.get(col, 0)

    def _selected_electric_rec(self):
        sel = self.table.selectedItems()
        if not sel:
            return None
        row = sel[0].row()
        name_cell = self.table.item(row, C_NAME)
        total_cell = self.table.item(row, C_TOTAL)
        if not name_cell or not total_cell:
            return None
        tname = name_cell.text()
        try:
            ttot = float(total_cell.text())
        except:
            return None
        for it in self.provider_list:
            nl = it.get("note", "").lower()
            if self.filter_note_text and self.filter_note_text not in nl:
                continue
            _, _, fin = self.calc_all_cost(it)
            tp = self.calc_total_with_penalty(it, fin, self.usage_years)
            if it.get("name", "") == tname and abs(tp - ttot) < 0.01:
                return it
        return None

    def on_table_selection_changed(self):
        rec = self._selected_electric_rec()
        self.table_bill_e.setRowCount(0)
        if rec is None:
            return
        total_kwh = self.kwh_f1 + self.kwh_f2 + self.kwh_f3
        fs, fg, _ = self.get_fixed(rec)
        p1, p2, p3 = self.get_prices(rec)
        if total_kwh <= 0:
            energy_fee = ANNUAL_KWH_BASE * rec.get("price_kwh", 0.0)
            eff_kwh = ANNUAL_KWH_BASE
        else:
            energy_fee = self.kwh_f1 * p1 + self.kwh_f2 * p2 + self.kwh_f3 * p3
            eff_kwh = total_kwh
        fix_supp_year = fs * 12
        fix_grid_year = fg * 12
        accise_year = eff_kwh * rec.get("accise_kwh", 0.0)
        sysfee_year = eff_kwh * rec.get("system_fee_kwh", 0.0)
        imponibile = fix_supp_year + fix_grid_year + energy_fee + accise_year + sysfee_year
        iva_rate = rec.get("iva_percent", 0) / 100.0
        iva_val = imponibile * iva_rate
        discount = rec.get("annual_discount", 0.0)
        final_year = imponibile + iva_val - discount
        note_text = rec.get("note", "").strip()
        rows = [
            ["供应商固定年费 Quota fissa(fornitore)", f"{fix_supp_year:.2f}", "商业销售费"],
            ["电网功率年费 Quota potenza(DispBT)", f"{fix_grid_year:.2f}", "ARERA电网固定部分"],
            ["分时能源费 Prezzo luce(F1/F2/F3)", f"{energy_fee:.2f}", "按F1/F2/F3用电量计算"],
            ["Accise消费税", f"{accise_year:.2f}", "国家法定/kWh"],
            ["Oneri sistema系统附加费", f"{sysfee_year:.2f}", "ARERA电量附加"],
            ["Imponibile lordo 税前总额", f"{imponibile:.2f}", "税前合计"],
            [f"IVA增值税 {rec.get('iva_percent', 0)}%", f"{iva_val:.2f}", "增值税"],
            ["Sconto/Bonus年度返现折扣", f"-{discount:.2f}", "合约优惠"],
            ["📌年度预估含税总成本 Costo annuo finale", f"{final_year:.2f}", "程序测算，仅供对比"],
            ["套餐备注 Note", "", note_text if note_text else "（无备注）"]
        ]
        for voce, val, note in rows:
            r = self.table_bill_e.rowCount()
            self.table_bill_e.insertRow(r)
            self.table_bill_e.setItem(r, 0, QTableWidgetItem(voce))
            self.table_bill_e.setItem(r, 1, QTableWidgetItem(val))
            self.table_bill_e.setItem(r, 2, QTableWidgetItem(note))
        self.table_bill_e.resizeRowsToContents()
        note_row = self.table_bill_e.rowCount() - 1
        if note_row >= 0:
            it = self.table_bill_e.item(note_row, 2)
            if it:
                it.setTextAlignment(Qt.AlignLeft | Qt.AlignTop)

    def add_provider(self):
        sel_rec = self._selected_electric_rec()
        dlg = ProviderEditDialog(data=sel_rec)
        if dlg.exec_():
            d = dlg.get_data()
            if not d:
                QMessageBox.warning(self, "输入错误 | Errore input", "检查数字输入！")
                return
            self.provider_list.append(d)
            self.refresh_electric_table()

    def edit_selected(self):
        old = self._selected_electric_rec()
        if old is None:
            QMessageBox.information(self, "提示 | Info", "请选中一行")
            return
        dlg = ProviderEditDialog(old)
        if dlg.exec_():
            nd = dlg.get_data()
            if not nd:
                QMessageBox.warning(self, "输入错误 | Errore input", "数字格式错误")
                return
            idx = self.provider_list.index(old)
            self.provider_list[idx] = nd
            self.refresh_electric_table()

    def delete_selected(self):
        old = self._selected_electric_rec()
        if old is None:
            QMessageBox.information(self, "提示 | Info", "请选中一行")
            return
        ans = QMessageBox.question(self, "确认删除 | Conferma eliminazione", f"删除套餐：{old.get('name', '')}", QMessageBox.Yes | QMessageBox.No)
        if ans == QMessageBox.Yes:
            self.provider_list.remove(old)
            self.refresh_electric_table()

    def export_to_excel(self):
        if not HAS_XLSX:
            QMessageBox.critical(self, "缺少依赖 | Dipendenza mancante", "pip install openpyxl")
            return
        path, _ = QFileDialog.getSaveFileName(self, "导出电费Excel | Esporta Luce", "electric_compare.xlsx", "Excel(*.xlsx)")
        if not path:
            return
        import openpyxl
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append([
            "套餐名称 | Nome offerta",
            "①供应商固定月租€ | Quota fissa €",
            "②电网功率月租€ | Quota potenza €",
            "固定月租合计€ | Totale fisso €",
            "统一单价€/kWh | Prezzo unico",
            "F1电价€/kWh | Prezzo F1",
            "F2电价€/kWh | Prezzo F2",
            "F3电价€/kWh | Prezzo F3",
            "Accise€/kWh | Accise",
            "系统费€/kWh | Oneri sistema",
            "全含单价€/kWh | Prezzo tutto incluso",
            "签约功率kW | Potenza kW",
            "IVA% | Aliquota IVA",
            "合约期(月) | Durata contratto",
            "解约罚金€ | Penale recesso €",
            "供应商年费€ | Costo fornitore €",
            "系统附加年费€ | Oneri sistema €",
            "裸年费合计€ | Totale lordo €",
            "含税年费€ | Costo IVA inclusa €",
            "年返现折扣€ | Sconto annuo €",
            "最终实际年费€ | Costo annuo finale €",
            "总支出(含解约罚金)€ | Spesa totale €",
            "备注 | Note"
        ])
        self.parse_kwhs()
        uy = self.parse_usage_year()
        for rec in self.provider_list:
            fs, fg, ftot = self.get_fixed(rec)
            p1, p2, p3 = self.get_prices(rec)
            allin = self.get_all_in_price(rec)
            sup, sysc, bare = self.split_cost(rec)
            ti = round(bare * (1 + rec.get("iva_percent", 0) / 100), 2)
            fin = round(ti - rec.get("annual_discount", 0), 2)
            tp = self.calc_total_with_penalty(rec, fin, uy)
            ws.append([
                rec.get("name", ""), fs, fg, ftot,
                rec.get("price_kwh", 0), p1, p2, p3,
                rec.get("accise_kwh", 0), rec.get("system_fee_kwh", 0), round(allin, 4),
                rec.get("power_kw", 0), rec.get("iva_percent", 0),
                rec.get("contract_months", 0), rec.get("early_terminate_fee", 0),
                sup, sysc, bare, ti, rec.get("annual_discount", 0), fin, tp,
                rec.get("note", "")
            ])
        wb.save(path)
        QMessageBox.information(self, "导出完成 | Completato", f"保存:{path}")

    # ========= GAS业务 =========
    def preset_gas_col_width(self, headers):
        fm = QFontMetrics(self.table_gas.horizontalHeader().font())
        for i, h in enumerate(headers):
            lines = h.split("\n")
            try:
                w = max(fm.horizontalAdvance(line) for line in lines)
            except AttributeError:
                w = max(fm.width(line) for line in lines)
            self.table_gas.setColumnWidth(i, w + 26)
        self.table_gas.horizontalHeader().setMinimumSectionSize(180)
        self.table_gas.setColumnWidth(0, 240)
        last = len(headers) - 1
        self.table_gas.setColumnWidth(last, self.table_gas.columnWidth(last) * 10)

    def gas_param_change(self):
        try:
            self.gas_usage_years = max(0.01, float(self.le_gas_year.text().strip()))
        except:
            self.gas_usage_years = 2.0
        try:
            self.annual_sm3 = max(0, float(self.le_annual_sm3.text().strip()))
        except:
            self.annual_sm3 = ANNUAL_SM3_BASE
        self.gas_filter_note = self.le_gas_filter.text().strip().lower()
        self.refresh_gas_table()

    def calc_gas_cost(self, rec, sm3_year):
        fs = rec.get("gas_fixed_supplier", 0.0)
        fg = rec.get("gas_fixed_grid", 0.0)
        fix_supp_year = fs * 12
        fix_grid_year = fg * 12
        energy_cost = sm3_year * rec.get("price_sm3", 0.0)
        accise_total = sm3_year * rec.get("gas_accise", 0.0)
        sysfee_total = sm3_year * rec.get("gas_sysfee", 0.0)
        supplier_gas = fix_supp_year + energy_cost
        system_gas = fix_grid_year + accise_total + sysfee_total
        bare = supplier_gas + system_gas
        iva_rate = rec.get("gas_iva", 10.0) / 100.0
        tax_inc = bare * (1 + iva_rate)
        final = tax_inc - rec.get("gas_annual_discount", 0.0)
        return round(supplier_gas, 2), round(system_gas, 2), round(bare, 2), round(tax_inc, 2), round(final, 2)

    def calc_gas_total_penalty(self, rec, final_year, use_year):
        contract_year = rec.get("gas_contract_months", 0) / 12.0
        total = final_year * use_year
        if contract_year > 0 and use_year < contract_year:
            total += rec.get("gas_early_fee", 0.0)
        return round(total, 2)

    def refresh_gas_table(self):
        self.table_gas.setRowCount(0)
        sm3 = self.annual_sm3
        temp = []
        for item in self.gas_list:
            nl = item.get("note", "").lower()
            if self.gas_filter_note and self.gas_filter_note not in nl:
                continue
            sup_g, sys_g, bare_g, ti_g, fin_g = self.calc_gas_cost(item, sm3)
            tp_g = self.calc_gas_total_penalty(item, fin_g, self.gas_usage_years)
            temp.append((item, sup_g, sys_g, bare_g, ti_g, fin_g, tp_g))
        min_tp = min((x[6] for x in temp), default=None)
        for item, sup_g, sys_g, bare_g, ti_g, fin_g, tp_g in temp:
            row = self.table_gas.rowCount()
            self.table_gas.insertRow(row)
            fs = item.get("gas_fixed_supplier", 0.0)
            fg = item.get("gas_fixed_grid", 0.0)
            ftot = round(fs + fg, 2)
            cols = [
                item.get("name", ""),
                f"{fs:.2f}", f"{fg:.2f}", f"{ftot:.2f}",
                f"{item.get('price_sm3', 0):.4f}",
                f"{item.get('gas_accise', 0):.4f}",
                f"{item.get('gas_sysfee', 0):.4f}",
                f"{item.get('gas_iva', 0):.1f}",
                f"{item.get('gas_contract_months', 0)}",
                f"{item.get('gas_early_fee', 0):.2f}",
                f"{sup_g:.2f}", f"{sys_g:.2f}", f"{bare_g:.2f}",
                f"{ti_g:.2f}", f"{item.get('gas_annual_discount', 0):.2f}",
                f"{fin_g:.2f}", f"{tp_g:.2f}",
                item.get("note", "")
            ]
            numcols = list(range(1, 17))
            ismin = (min_tp is not None) and abs(tp_g - min_tp) < 0.001
            for ci, val in enumerate(cols):
                cell = QTableWidgetItem(val)
                cell.setFlags(cell.flags() & ~Qt.ItemIsEditable)
                if ci in numcols:
                    try:
                        cell.setData(Qt.UserRole, float(val))
                    except:
                        cell.setData(Qt.UserRole, 0)
                if ismin:
                    cell.setBackground(self.gas_highlight)
                self.table_gas.setItem(row, ci, cell)

    def on_gas_header_click(self, col):
        if self.gas_sort_col == col:
            self.gas_sort_asc = not self.gas_sort_asc
        else:
            self.gas_sort_col = col
            self.gas_sort_asc = True
        sm3 = self.annual_sm3
        def gas_sort_key(rec):
            sup_g, sys_g, bare_g, ti_g, fin_g = self.calc_gas_cost(rec, sm3)
            tp_g = self.calc_gas_total_penalty(rec, fin_g, self.gas_usage_years)
            fs = rec.get("gas_fixed_supplier", 0.0)
            fg = rec.get("gas_fixed_grid", 0.0)
            ftot = fs + fg
            mapping = {
                0: rec.get("name", "").lower(), 1: fs, 2: fg, 3: ftot,
                4: rec.get("price_sm3", 0), 5: rec.get("gas_accise", 0),
                6: rec.get("gas_sysfee", 0), 7: rec.get("gas_iva", 0),
                8: rec.get("gas_contract_months", 0), 9: rec.get("gas_early_fee", 0),
                10: sup_g, 11: sys_g, 12: bare_g, 13: ti_g,
                14: rec.get("gas_annual_discount", 0), 15: fin_g, 16: tp_g, 17: rec.get("note", "").lower()
            }
            return mapping.get(col, 0)
        self.gas_list.sort(key=gas_sort_key, reverse=not self.gas_sort_asc)
        self.refresh_gas_table()

    def _selected_gas_rec(self):
        sel = self.table_gas.selectedItems()
        if not sel:
            return None
        row = sel[0].row()
        name_cell = self.table_gas.item(row, 0)
        total_cell = self.table_gas.item(row, 16)
        if not name_cell or not total_cell:
            return None
        tname = name_cell.text()
        try:
            ttot = float(total_cell.text())
        except:
            return None
        sm3 = self.annual_sm3
        for it in self.gas_list:
            nl = it.get("note", "").lower()
            if self.gas_filter_note and self.gas_filter_note not in nl:
                continue
            _, _, _, _, fin_g = self.calc_gas_cost(it, sm3)
            tp_g = self.calc_gas_total_penalty(it, fin_g, self.gas_usage_years)
            if it.get("name", "") == tname and abs(tp_g - ttot) < 0.01:
                return it
        return None

    def on_gas_table_sel_changed(self):
        rec = self._selected_gas_rec()
        self.table_gas_bill.setRowCount(0)
        self.current_gas_bill_data = None
        if rec is None:
            return
        sm3 = self.annual_sm3
        fs = rec.get("gas_fixed_supplier", 0.0)
        fg = rec.get("gas_fixed_grid", 0.0)
        fix_supp_year = fs * 12
        fix_grid_year = fg * 12
        energy_cost = sm3 * rec.get("price_sm3", 0.0)
        accise_total = sm3 * rec.get("gas_accise", 0.0)
        sysfee_total = sm3 * rec.get("gas_sysfee", 0.0)
        bare = fix_supp_year + fix_grid_year + energy_cost + accise_total + sysfee_total
        iva_rate = rec.get("gas_iva", 10.0) / 100.0
        iva_val = bare * iva_rate
        discount = rec.get("gas_annual_discount", 0.0)
        final_year = bare + iva_val - discount
        note_text = rec.get("note", "").strip()
        self.current_gas_bill_data = [
            ["供应商固定年费 Quota fissa(fornitore)", f"{fix_supp_year:.2f}", "燃气供应商商业固定费"],
            ["管网固定年费 Quota rete gas", f"{fix_grid_year:.2f}", "ARERA管网固定"],
            ["燃气能源费 Prezzo gas", f"{energy_cost:.2f}", f"消耗量 {sm3:.1f} sm³ ×单价"],
            ["Gas Accise消费税", f"{accise_total:.2f}", "燃气国家消费税"],
            ["Gas系统附加费", f"{sysfee_total:.2f}", "燃气系统费用"],
            ["Imponibile lordo 税前合计", f"{bare:.2f}", "税前总额"],
            [f"IVA增值税 {rec.get('gas_iva',0)}%", f"{iva_val:.2f}", "增值税"],
            ["Sconto/Bonus年度返现", f"-{discount:.2f}", "合约优惠"],
            ["📌燃气年度预估总成本", f"{final_year:.2f}", "程序测算仅供比价"],
            ["套餐备注 Note", "", note_text if note_text else "（无备注）"]
        ]
        for voce, val, note in self.current_gas_bill_data:
            r = self.table_gas_bill.rowCount()
            self.table_gas_bill.insertRow(r)
            self.table_gas_bill.setItem(r, 0, QTableWidgetItem(voce))
            self.table_gas_bill.setItem(r, 1, QTableWidgetItem(val))
            self.table_gas_bill.setItem(r, 2, QTableWidgetItem(note))
        self.table_gas_bill.resizeRowsToContents()
        note_row = self.table_gas_bill.rowCount() - 1
        if note_row >= 0:
            it = self.table_gas_bill.item(note_row, 2)
            if it:
                it.setTextAlignment(Qt.AlignLeft | Qt.AlignTop)

    def export_current_gas_bill(self):
        if not HAS_XLSX:
            QMessageBox.critical(self, "缺少依赖", "pip install openpyxl")
            return
        if not hasattr(self, "current_gas_bill_data") or not self.current_gas_bill_data:
            QMessageBox.information(self, "提示", "请先在燃气比价页选中一行套餐")
            return
        path, _ = QFileDialog.getSaveFileName(self, "保存燃气账单明细｜Salva bolletta gas", "gas_bill_detail.xlsx", "Excel(*.xlsx)")
        if not path:
            return
        import openpyxl
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["项目 Voce", "金额 Importo (€)", "说明 Note"])
        for row in self.current_gas_bill_data:
            ws.append(row)
        ws.append([])
        ws.append([f"测算年消耗量 Consumo annuo sm³: {self.annual_sm3:.2f}"])
        wb.save(path)
        QMessageBox.information(self, "导出完成 | Completato", f"账单明细保存到 {path}")

    def gas_add(self):
        sel_gas_rec = self._selected_gas_rec()
        dlg = GasProviderEditDialog(data=sel_gas_rec)
        if dlg.exec_():
            d = dlg.get_data()
            if not d:
                QMessageBox.warning(self, "输入错误 | Errore input", "检查数字")
                return
            self.gas_list.append(d)
            self.refresh_gas_table()

    def gas_edit(self):
        old = self._selected_gas_rec()
        if old is None:
            QMessageBox.information(self, "提示", "选中燃气表格一行")
            return
        dlg = GasProviderEditDialog(old)
        if dlg.exec_():
            nd = dlg.get_data()
            if not nd:
                QMessageBox.warning(self, "输入错误", "数字格式错误")
                return
            idx = self.gas_list.index(old)
            self.gas_list[idx] = nd
            self.refresh_gas_table()

    def gas_delete(self):
        old = self._selected_gas_rec()
        if old is None:
            QMessageBox.information(self, "提示", "选中燃气表格一行")
            return
        ans = QMessageBox.question(self, "确认删除", f"删除燃气套餐 {old.get('name','')}", QMessageBox.Yes|QMessageBox.No)
        if ans == QMessageBox.Yes:
            self.gas_list.remove(old)
            self.refresh_gas_table()

    def gas_batch_tax(self):
        if not self.gas_list:
            QMessageBox.information(self, "提示", "暂无燃气套餐")
            return
        accise,ok1 = QInputDialog.getDouble(self,"Gas Accise","燃气Accise €/sm³",DEFAULT_GAS_ACCISE,0,1,6)
        if not ok1:
            return
        sysfee,ok2 = QInputDialog.getDouble(self,"Gas Oneri sistema","燃气系统费 €/sm³",DEFAULT_GAS_SYSFEE,0,1,6)
        if not ok2:
            return
        for rec in self.gas_list:
            rec["gas_accise"] = accise
            rec["gas_sysfee"] = sysfee
        self.refresh_gas_table()
        QMessageBox.information(self,"完成",f"燃气税费已批量设置 Accise={accise}, Sysfee={sysfee}")

    def gas_export_excel(self):
        if not HAS_XLSX:
            QMessageBox.critical(self,"缺少依赖","pip install openpyxl")
            return
        path,_ = QFileDialog.getSaveFileName(self,"导出燃气Excel｜Esporta Gas","gas_compare.xlsx","Excel(*.xlsx)")
        if not path:
            return
        import openpyxl
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append([
            "套餐名称 | Nome offerta",
            "①供应商固定月租€ | Quota fissa fornitore €",
            "②管网固定月租€ | Quota rete gas €",
            "固定月租合计€ | Totale fisso €",
            "燃气单价€/sm³ | Prezzo gas €/sm³",
            "Gas Accise€/sm³ | Accise gas",
            "Gas系统费€/sm³ | Oneri sistema gas",
            "IVA% | Aliquota IVA",
            "合约期(月) | Durata contratto",
            "解约罚金€ | Penale recesso €",
            "燃气供应商年费€ | Costo fornitore gas €",
            "燃气系统附加年费€ | Oneri sistema gas €",
            "裸年费合计€ | Totale lordo €",
            "含税年费€ | Costo IVA inclusa €",
            "年返现折扣€ | Sconto annuo €",
            "燃气最终年费€ | Costo annuo finale €",
            "总支出(含罚金)€ | Spesa totale €",
            "备注 | Note"
        ])
        sm3 = self.annual_sm3
        uy_gas = self.gas_usage_years
        for rec in self.gas_list:
            fs = rec.get("gas_fixed_supplier",0.0)
            fg = rec.get("gas_fixed_grid",0.0)
            ftot = round(fs+fg,2)
            sup_g,sys_g,bare_g,ti_g,fin_g = self.calc_gas_cost(rec,sm3)
            tp_g = self.calc_gas_total_penalty(rec,fin_g,uy_gas)
            ws.append([
                rec.get("name",""),fs,fg,ftot,
                rec.get("price_sm3",0),
                rec.get("gas_accise",0),rec.get("gas_sysfee",0),
                rec.get("gas_iva",0),
                rec.get("gas_contract_months",0),rec.get("gas_early_fee",0),
                sup_g,sys_g,bare_g,ti_g,
                rec.get("gas_annual_discount",0),fin_g,tp_g,
                rec.get("note","")
            ])
        wb.save(path)
        QMessageBox.information(self,"导出完成 | Completato",f"保存:{path}")
    def load_yaml(self):
        fname = "electric_gas_compare.yaml"
        if not os.path.exists(fname):
            sample_electric = {
                "name": "Enel Fix Star Luce",
                "fixed_supplier": 13.96,
                "fixed_grid": 6.30,
                "fixed_month": 20.26,
                "price_kwh": 0.171026,
                "price_f1": 0.171026,
                "price_f2": 0.171026,
                "price_f3": 0.171026,
                "power_kw": 3.0,
                "iva_percent": 10.0,
                "accise_kwh": DEFAULT_ACCISE,
                "system_fee_kwh": DEFAULT_SYSTEM_FEE,
                "annual_discount": 0.0,
                "contract_months": 0,
                "early_terminate_fee": 0.00,
                "note": "现有合同｜到期2027‑02‑27｜实付口径"
            }
            sample_gas = {
                "name":"Enel Fix Star Gas",
                "gas_fixed_supplier":12.00,
                "gas_fixed_grid":6.30,
                "gas_fixed_month":18.30,
                "price_sm3":0.633750,
                "gas_iva":10.0,
                "gas_accise":DEFAULT_GAS_ACCISE,
                "gas_sysfee":DEFAULT_GAS_SYSFEE,
                "gas_annual_discount":0.0,
                "gas_contract_months":0,
                "gas_early_fee":0.0,
                "note":"Enel Fix Star Gas｜参考账单数据"
            }
            self.provider_list.append(sample_electric)
            self.gas_list.append(sample_gas)
            QMessageBox.information(self,"提示｜Info","electric_gas_compare.yaml不存在，已加载内存样例，请手动点【保存YAML】生成文件。")
            return
        try:
            with open(fname,"r",encoding="utf-8") as f:
                raw = yaml.safe_load(f) or {}
            self.provider_list = raw.get("providers",[])
            self.gas_list = raw.get("gas_providers",[])
            # 电费老数据兼容
            for rec in self.provider_list:
                rec.setdefault("accise_kwh",DEFAULT_ACCISE)
                rec.setdefault("system_fee_kwh",DEFAULT_SYSTEM_FEE)
                rec.setdefault("price_f1",rec.get("price_kwh",0.0))
                rec.setdefault("price_f2",rec.get("price_kwh",0.0))
                rec.setdefault("price_f3",rec.get("price_kwh",0.0))
                if "fixed_supplier" not in rec and "fixed_grid" not in rec:
                    rec["fixed_supplier"] = rec.get("fixed_month",0.0)
                    rec["fixed_grid"] = 0.0
                rec.setdefault("fixed_supplier",0.0)
                rec.setdefault("fixed_grid",0.0)
                rec["fixed_month"] = round(rec["fixed_supplier"]+rec["fixed_grid"],4)
            # 燃气老数据兼容
            for g_rec in self.gas_list:
                g_rec.setdefault("gas_accise",DEFAULT_GAS_ACCISE)
                g_rec.setdefault("gas_sysfee",DEFAULT_GAS_SYSFEE)
                if "gas_fixed_supplier" not in g_rec and "gas_fixed_grid" not in g_rec:
                    g_rec["gas_fixed_supplier"] = g_rec.get("gas_fixed_month",0.0)
                    g_rec["gas_fixed_grid"] =0.0
                g_rec.setdefault("gas_fixed_supplier",0.0)
                g_rec.setdefault("gas_fixed_grid",0.0)
                g_rec["gas_fixed_month"] = round(g_rec["gas_fixed_supplier"]+g_rec["gas_fixed_grid"],4)
                g_rec.setdefault("gas_iva",10.0)
                g_rec.setdefault("gas_annual_discount",0.0)
                g_rec.setdefault("gas_contract_months",0)
                g_rec.setdefault("gas_early_fee",0.0)
        except Exception as e:
            QMessageBox.warning(self,"加载配置失败 | Errore caricamento",str(e))

    def save_yaml_manual(self):
        fname = "electric_gas_compare.yaml"
        out = {
            "providers": self.provider_list,
            "gas_providers": self.gas_list
        }
        try:
            with open(fname,"w",encoding="utf-8") as f:
                yaml.dump(out,f,allow_unicode=True,sort_keys=False)
            QMessageBox.information(self,"保存成功｜Salvato",f"已保存到：{os.path.abspath(fname)}")
        except Exception as e:
            QMessageBox.critical(self,"保存失败｜Errore salvataggio",str(e))

    def import_yaml(self):
        path,_ = QFileDialog.getOpenFileName(self,"选择YAML导入｜Importa YAML",".","YAML(*.yaml *.yml)")
        if not path:
            return
        try:
            with open(path,"r",encoding="utf-8") as f:
                raw = yaml.safe_load(f) or {}
            new_e = raw.get("providers",[])
            new_g = raw.get("gas_providers",[])
            for rec in new_e:
                rec.setdefault("accise_kwh",DEFAULT_ACCISE)
                rec.setdefault("system_fee_kwh",DEFAULT_SYSTEM_FEE)
                rec.setdefault("price_f1",rec.get("price_kwh",0.0))
                rec.setdefault("price_f2",rec.get("price_kwh",0.0))
                rec.setdefault("price_f3",rec.get("price_kwh",0.0))
                if "fixed_supplier" not in rec and "fixed_grid" not in rec:
                    rec["fixed_supplier"] = rec.get("fixed_month",0.0)
                    rec["fixed_grid"] = 0.0
                rec.setdefault("fixed_supplier",0.0)
                rec.setdefault("fixed_grid",0.0)
                rec["fixed_month"] = round(rec["fixed_supplier"]+rec["fixed_grid"],4)
            for g_rec in new_g:
                g_rec.setdefault("gas_accise",DEFAULT_GAS_ACCISE)
                g_rec.setdefault("gas_sysfee",DEFAULT_GAS_SYSFEE)
                if "gas_fixed_supplier" not in g_rec and "gas_fixed_grid" not in g_rec:
                    g_rec["gas_fixed_supplier"] = g_rec.get("gas_fixed_month",0.0)
                    g_rec["gas_fixed_grid"] =0.0
                g_rec.setdefault("gas_fixed_supplier",0.0)
                g_rec.setdefault("gas_fixed_grid",0.0)
                g_rec["gas_fixed_month"] = round(g_rec["gas_fixed_supplier"]+g_rec["gas_fixed_grid"],4)
                g_rec.setdefault("gas_iva",10.0)
                g_rec.setdefault("gas_annual_discount",0.0)
                g_rec.setdefault("gas_contract_months",0)
                g_rec.setdefault("gas_early_fee",0.0)
            ans = QMessageBox.question(self,"确认导入｜Conferma import",f"导入电:{len(new_e)}条，燃气:{len(new_g)}条，会覆盖当前内存数据，确定继续？",QMessageBox.Yes|QMessageBox.No)
            if ans == QMessageBox.Yes:
                self.provider_list = new_e
                self.gas_list = new_g
                self.refresh_electric_table()
                self.refresh_gas_table()
                QMessageBox.information(self,"导入完成｜Importato","⚠️数据仅保存在内存，记得点【💾手动保存YAML】写入磁盘！")
        except Exception as e:
            QMessageBox.critical(self,"YAML导入失败｜Errore import yaml",str(e))

    def export_all_excel(self):
        """一次性导出全部：电费sheet + 燃气sheet，单xlsx文件"""
        if not HAS_XLSX:
            QMessageBox.critical(self,"缺少依赖 | Dipendenza mancante","pip install openpyxl")
            return
        path,_ = QFileDialog.getSaveFileName(self,"📊导出全部(电+气)Excel","electric_gas_all.xlsx","Excel(*.xlsx)")
        if not path:
            return
        import openpyxl
        wb = openpyxl.Workbook()
        wb.remove(wb.active)
        ws_e = wb.create_sheet("Luce 电费")
        ws_g = wb.create_sheet("Gas 燃气")

        # 电费表头
        e_header = [
            "套餐名称","①供应商固定月租€","②电网功率月租€","固定月租合计€",
            "统一单价€/kWh","F1电价€/kWh","F2电价€/kWh","F3电价€/kWh",
            "Accise€/kWh","系统费€/kWh","全含单价€/kWh","签约功率kW",
            "IVA%","合约期(月)","解约罚金€","供应商年费€",
            "系统附加年费€","裸年费合计€","含税年费€","年返现折扣€",
            "最终实际年费€","总支出(含解约罚金)€","备注"
        ]
        ws_e.append(e_header)
        self.parse_kwhs()
        uy = self.parse_usage_year()
        for rec in self.provider_list:
            fs,fg,ftot = self.get_fixed(rec)
            p1,p2,p3 = self.get_prices(rec)
            allin = self.get_all_in_price(rec)
            sup,sysc,bare = self.split_cost(rec)
            ti = round(bare*(1+rec.get("iva_percent",0)/100),2)
            fin = round(ti-rec.get("annual_discount",0),2)
            tp = self.calc_total_with_penalty(rec,fin,uy)
            ws_e.append([
                rec.get("name",""),fs,fg,ftot,
                rec.get("price_kwh",0),p1,p2,p3,
                rec.get("accise_kwh",0),rec.get("system_fee_kwh",0),round(allin,4),
                rec.get("power_kw",0),rec.get("iva_percent",0),
                rec.get("contract_months",0),rec.get("early_terminate_fee",0),
                sup,sysc,bare,ti,rec.get("annual_discount",0),fin,tp,
                rec.get("note","")
            ])

        # 燃气表头
        g_header = [
            "套餐名称","①供应商固定月租€","②管网固定月租€","固定月租合计€",
            "燃气单价€/sm³","Gas Accise€/sm³","Gas系统费€/sm³","IVA%",
            "合约期(月)","解约罚金€","燃气供应商年费€","燃气系统附加年费€",
            "裸年费合计€","含税年费€","年返现折扣€","燃气最终年费€",
            "总支出(含罚金)€","备注"
        ]
        ws_g.append(g_header)
        sm3 = self.annual_sm3
        uy_gas = self.gas_usage_years
        for rec in self.gas_list:
            fs = rec.get("gas_fixed_supplier",0.0)
            fg = rec.get("gas_fixed_grid",0.0)
            ftot = round(fs+fg,2)
            sup_g,sys_g,bare_g,ti_g,fin_g = self.calc_gas_cost(rec,sm3)
            tp_g = self.calc_gas_total_penalty(rec,fin_g,uy_gas)
            ws_g.append([
                rec.get("name",""),fs,fg,ftot,
                rec.get("price_sm3",0),
                rec.get("gas_accise",0),rec.get("gas_sysfee",0),
                rec.get("gas_iva",0),
                rec.get("gas_contract_months",0),rec.get("gas_early_fee",0),
                sup_g,sys_g,bare_g,ti_g,
                rec.get("gas_annual_discount",0),fin_g,tp_g,
                rec.get("note","")
            ])
        wb.save(path)
        QMessageBox.information(self,"导出完成｜Completato",f"文件已保存：{path}")

    def import_excel_all(self):
        """导入本工具导出的双sheet Excel，覆盖内存套餐"""
        if not HAS_XLSX:
            QMessageBox.critical(self,"缺少依赖 | Dipendenza mancante","pip install openpyxl")
            return
        path,_ = QFileDialog.getOpenFileName(self,"📥选择Excel导入","","Excel(*.xlsx)")
        if not path:
            return
        import openpyxl
        try:
            wb = openpyxl.load_workbook(path,read_only=True)
            new_e = []
            new_g = []
            if "Luce 电费" in wb.sheetnames:
                ws_e = wb["Luce 电费"]
                rows = list(ws_e.iter_rows(min_row=2,values_only=True))
                for r in rows:
                    if not r or not r[0]:
                        continue
                    item = {
                        "name":str(r[0]),
                        "fixed_supplier":float(r[1]) if r[1] is not None else 0.0,
                        "fixed_grid":float(r[2]) if r[2] is not None else 0.0,
                        "fixed_month":0.0,
                        "price_kwh":float(r[4]) if r[4] is not None else 0.0,
                        "price_f1":float(r[5]) if r[5] is not None else 0.0,
                        "price_f2":float(r[6]) if r[6] is not None else 0.0,
                        "price_f3":float(r[7]) if r[7] is not None else 0.0,
                        "accise_kwh":float(r[8]) if r[8] is not None else 0.0,
                        "system_fee_kwh":float(r[9]) if r[9] is not None else 0.0,
                        "power_kw":float(r[11]) if r[11] is not None else 3.0,
                        "iva_percent":float(r[12]) if r[12] is not None else 10.0,
                        "contract_months":int(r[13]) if r[13] is not None else 0,
                        "early_terminate_fee":float(r[14]) if r[14] is not None else 0.0,
                        "annual_discount":float(r[19]) if r[19] is not None else 0.0,
                        "note":str(r[22]) if r[22] is not None else ""
                    }
                    item["fixed_month"] = round(item["fixed_supplier"]+item["fixed_grid"],4)
                    new_e.append(item)
            if "Gas 燃气" in wb.sheetnames:
                ws_g = wb["Gas 燃气"]
                rows_g = list(ws_g.iter_rows(min_row=2,values_only=True))
                for r in rows_g:
                    if not r or not r[0]:
                        continue
                    gitem = {
                        "name":str(r[0]),
                        "gas_fixed_supplier":float(r[1]) if r[1] is not None else 0.0,
                        "gas_fixed_grid":float(r[2]) if r[2] is not None else 0.0,
                        "gas_fixed_month":0.0,
                        "price_sm3":float(r[4]) if r[4] is not None else 0.0,
                        "gas_accise":float(r[5]) if r[5] is not None else 0.0,
                        "gas_sysfee":float(r[6]) if r[6] is not None else 0.0,
                        "gas_iva":float(r[7]) if r[7] is not None else 10.0,
                        "gas_contract_months":int(r[8]) if r[8] is not None else 0,
                        "gas_early_fee":float(r[9]) if r[9] is not None else 0.0,
                        "gas_annual_discount":float(r[14]) if r[14] is not None else 0.0,
                        "note":str(r[17]) if r[17] is not None else ""
                    }
                    gitem["gas_fixed_month"] = round(gitem["gas_fixed_supplier"]+gitem["gas_fixed_grid"],4)
                    new_g.append(gitem)
            wb.close()
            ans = QMessageBox.question(self,"确认导入｜Conferma import",f"读取：电 {len(new_e)}条，燃气 {len(new_g)}条；导入覆盖内存，确定？",QMessageBox.Yes|QMessageBox.No)
            if ans == QMessageBox.Yes:
                self.provider_list = new_e
                self.gas_list = new_g
                self.refresh_electric_table()
                self.refresh_gas_table()
                QMessageBox.information(self,"导入完成｜Importato","⚠️仅内存生效，务必点【💾手动保存YAML】写入磁盘！")
        except Exception as e:
            QMessageBox.critical(self,"Excel导入失败｜Errore import excel",f"{str(e)}\n⚠️仅支持本程序导出的xlsx文件")


if __name__ == "__main__":
    app = QApplication(sys.argv)
    win = MainCompareWindow()
    win.show()
    sys.exit(app.exec_())
