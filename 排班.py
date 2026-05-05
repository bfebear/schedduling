import os
from PyQt6.QtGui import QGuiApplication
from PyQt6.QtWidgets import QSizePolicy
from PyQt6.QtWidgets import QDialog, QFormLayout, QLineEdit, QPushButton
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter
import hashlib
from PyQt6.QtWidgets import QColorDialog
from PyQt6.QtWidgets import QFileDialog
from PyQt6.QtGui import QColor, QFont
import sys
import json
import os
from functools import partial
from PyQt6.QtCore import Qt, QDate
from PyQt6.QtWidgets import (QApplication, QMainWindow, QWidget, QVBoxLayout,
                             QHBoxLayout, QPushButton, QTableWidget, QTableWidgetItem,
                             QLabel, QLineEdit, QCheckBox, QMessageBox,
                             QHeaderView, QGroupBox, QDateEdit, QComboBox,QDialogButtonBox,QGridLayout,QTextEdit)
import re



# --- 常量定义 ---
DISPLAY_ORDER = ["进口一", "进口二", "值机室一","进港大厅", "出口", "值机室二", ]

SHIFT_TIMES = ["08:00-11:00", "11:00-14:00", "14:00-17:00", "17:00-20:00", "20:00-23:00", "23:00-02:00", "02:00-05：00", "05:00-8:00"]
CONFIG_FILE = "shift_config_v2.json"
USERS = {
    "admin": {
        "password": "123456",
        "role": "admin"
    },
    "viewer": {
        "password": "111111",
        "role": "viewer"
    }
}

class LoginDialog(QDialog):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("登录系统")
        self.resize(300, 150)

        layout = QFormLayout()

        self.input_user = QLineEdit()
        self.input_pwd = QLineEdit()
        self.input_pwd.setEchoMode(QLineEdit.EchoMode.Password)

        btn_login = QPushButton("登录")
        btn_login.clicked.connect(self.handle_login)

        layout.addRow("用户名:", self.input_user)
        layout.addRow("密码:", self.input_pwd)
        layout.addRow(btn_login)

        self.setLayout(layout)

        self.user_role = None

    def handle_login(self):
        username = self.input_user.text()
        password = self.input_pwd.text()

        if username in USERS and USERS[username]["password"] == password:
            self.user_role = USERS[username]["role"]
            self.accept()
        else:
            QMessageBox.warning(self, "错误", "用户名或密码错误")
class PortShiftSystem(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("港口排班系统 - 独立轮排修复版")
        screen = QGuiApplication.primaryScreen()
        geometry = screen.availableGeometry()

        screen_width = geometry.width()
        screen_height = geometry.height()

        # 设置为屏幕70%
        self.resize(int(screen_width * 0.5), int(screen_height * 0.8))

        self.staff_list = []
        # 记录两种模式下，上一次最后一个班次（05:00）在“值机室二”的人员ID
        self.full_last_id = ""
        self.leave_last_id = ""
        self.last_export_path = ""
        self.history = {}
        self.temp_schedule = None
        self.closed_post_slots = {}
        self.note_content_html = ""

        self.init_ui()
        self.load_data()

    def init_ui(self):
        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        main_layout = QVBoxLayout(central_widget)


        # 顶部栏
        top_bar = QHBoxLayout()
        btn_prev = QPushButton("<");
        btn_prev.setFixedWidth(40);
        btn_prev.clicked.connect(lambda: self.change_day(-1))
        self.date_edit = QDateEdit(QDate.currentDate())
        self.date_edit.setCalendarPopup(True)
        self.date_edit.dateChanged.connect(self.check_history)
        btn_next = QPushButton(">");
        btn_next.setFixedWidth(40);
        btn_next.clicked.connect(lambda: self.change_day(1))

        self.anchor_box = QComboBox();
        self.anchor_box.setFixedWidth(200)



        top_bar.addWidget(QLabel("日期:"));
        top_bar.addWidget(btn_prev);
        top_bar.addWidget(self.date_edit);
        top_bar.addWidget(btn_next)
        top_bar.addSpacing(20);
        top_bar.addWidget(QLabel("手动指定首班进港大厅(校准用):"));
        top_bar.addWidget(self.anchor_box)
        self.btn_closed_slots = QPushButton("设置关闭时段")
        self.btn_closed_slots.clicked.connect(self.open_closed_slots_dialog)
        top_bar.addWidget(self.btn_closed_slots)
        top_bar.addStretch()

        main_layout.addLayout(top_bar)
        self.chk_import1_hall_rotate = QCheckBox("进口一+进港大厅参与轮岗")
        top_bar.addWidget(self.chk_import1_hall_rotate)


        # 人员管理
        staff_group = QGroupBox("人员管理")
        staff_lyt = QVBoxLayout()

        # ✅ 新增：添加人员输入区
        add_layout = QHBoxLayout()
        self.input_id = QLineEdit()
        self.input_id.setPlaceholderText("编号")
        self.input_name = QLineEdit()
        self.input_name.setPlaceholderText("姓名")
        self.btn_color = QPushButton("选择颜色")
        self.btn_color.setStyleSheet("background:#3498db;color:white;")

        self.selected_color = "#3498db"  # 默认颜色

        self.btn_color.clicked.connect(self.choose_color)


        add_layout.addWidget(self.btn_color)

        btn_add = QPushButton("添加人员")
        btn_add.clicked.connect(self.add_staff)

        add_layout.addWidget(self.input_id)
        add_layout.addWidget(self.input_name)
        add_layout.addWidget(btn_add)

        staff_lyt.addLayout(add_layout)

        self.chk_import1_rotate = QCheckBox("进口一参与轮岗")
        self.chk_import1_rotate.setChecked(False)  # 默认仍是固定岗
        top_bar.addWidget(self.chk_import1_rotate)

        # 表格
        self.staff_table = QTableWidget(0, 5)  # ❗列数改为5
        self.staff_table.setHorizontalHeaderLabels(["编号", "姓名", "在岗", "编辑","删除" ])
        self.staff_table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)


        staff_lyt.addWidget(self.staff_table)
        staff_group.setLayout(staff_lyt)
        main_layout.addWidget(staff_group)

        # 排班表
        self.res_table = QTableWidget(8, len(DISPLAY_ORDER) + 1)
        self.res_table.setHorizontalHeaderLabels(["时间"] + DISPLAY_ORDER)
        self.res_table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        self.res_table.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.res_table.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.res_table.verticalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        self.res_table.setMinimumHeight(250)
        main_layout.addWidget(self.res_table)

        # 备注表格
        notes_group = QGroupBox("备注说明")
        notes_layout = QVBoxLayout()
        notes_toolbar = QHBoxLayout()
        btn_note_text_color = QPushButton("文字颜色")
        btn_note_text_color.clicked.connect(self.set_note_text_color)
        btn_note_bg_color = QPushButton("背景颜色")
        btn_note_bg_color.clicked.connect(self.set_note_bg_color)
        btn_note_bold = QPushButton("加粗")
        btn_note_bold.clicked.connect(self.toggle_note_bold)
        notes_toolbar.addWidget(btn_note_text_color)
        notes_toolbar.addWidget(btn_note_bg_color)
        notes_toolbar.addWidget(btn_note_bold)
        notes_toolbar.addStretch()
        notes_layout.addLayout(notes_toolbar)

        self.note_editor = QTextEdit()
        self.note_editor.setPlaceholderText("请输入备注说明...")
        self.note_editor.textChanged.connect(self.on_note_changed)
        notes_layout.addWidget(self.note_editor)
        notes_group.setLayout(notes_layout)
        main_layout.addWidget(notes_group)

        # 底部按钮
        btn_lyt = QHBoxLayout()
        btn_gen = QPushButton("生成今日排班预览");
        btn_gen.setStyleSheet("background: #3498db; color: white; height: 40px;")
        btn_gen.clicked.connect(self.generate_schedule)
        btn_save = QPushButton("确认并锁定保存 (更新下班接替点)");
        btn_save.setStyleSheet("background: #2ecc71; color: white; height: 40px;")
        btn_save.clicked.connect(self.lock_and_save)
        btn_lyt.addWidget(btn_gen);
        btn_lyt.addWidget(btn_save)
        main_layout.addLayout(btn_lyt)

        btn_export = QPushButton("导出Excel")
        btn_export.setStyleSheet("background:#9b59b6;color:white;height:40px;")
        btn_export.clicked.connect(self.export_excel)

        btn_lyt.addWidget(btn_export)

        self.chk_import1_rotate.stateChanged.connect(self.update_mode_lock)
        self.chk_import1_hall_rotate.stateChanged.connect(self.update_mode_lock)

    def apply_permission(self):
        if getattr(self, "user_role", "viewer") == "viewer":
            # 禁用所有修改操作
            self.input_id.setDisabled(True)
            self.input_name.setDisabled(True)

            for btn in self.findChildren(QPushButton):
                if btn.text() not in ["<", ">"]:
                    btn.setDisabled(True)

    def update_mode_lock(self):
        if self.chk_import1_rotate.isChecked():
            self.chk_import1_hall_rotate.setDisabled(True)
        else:
            self.chk_import1_hall_rotate.setDisabled(False)

        if self.chk_import1_hall_rotate.isChecked():
            self.chk_import1_rotate.setDisabled(True)
        else:
            self.chk_import1_rotate.setDisabled(False)
    def load_data(self):
        if os.path.exists(CONFIG_FILE):
            try:
                with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                    d = json.load(f)
                    self.staff_list = d.get("staff", [])
                    self.full_last_id = d.get("full_last_id", "")
                    self.leave_last_id = d.get("leave_last_id", "")
                    self.history = d.get("history", {})
                    self.last_export_path = d.get("last_export_path", "")
                    self.closed_post_slots = d.get("closed_post_slots", {})
                    self.note_content_html = d.get("note_content_html", "")
                    # 兼容旧版本备注存储（notes_data）
                    if not self.note_content_html and d.get("notes_data"):
                        texts = []
                        for v in d.get("notes_data", {}).values():
                            t = (v or {}).get("text", "").strip()
                            if t:
                                texts.append(t)
                        self.note_content_html = "<br>".join(texts)
                    # 兼容旧版本：纯时间段关闭 -> 应用到全部岗位
                    legacy_closed_slots = d.get("closed_slots", [])
                    if legacy_closed_slots and not self.closed_post_slots:
                        self.closed_post_slots = {post: legacy_closed_slots[:] for post in DISPLAY_ORDER}
            except:
                pass
        self.refresh_ui()
        self.load_note_editor()

    def export_excel(self):
        if not self.temp_schedule:
            QMessageBox.warning(self, "提示", "请先生成排班")
            return

        date_str = self.date_edit.date().toString("yyyy-MM-dd")
        default_name = f"排班_{date_str}.xlsx"

        # ✅ 如果有历史路径，用它
        if self.last_export_path and os.path.exists(self.last_export_path):
            default_full_path = os.path.join(self.last_export_path, default_name)
        else:
            default_full_path = default_name

        path, _ = QFileDialog.getSaveFileName(
            self,
            "保存Excel",
            default_full_path,
            "Excel Files (*.xlsx)"
        )
        if not path.endswith(".xlsx"):
            path += ".xlsx"
            return

        wb = Workbook()
        ws = wb.active
        ws.title = "排班表"

        headers = ["时间"] + DISPLAY_ORDER

        # ✅ 写表头
        for col, h in enumerate(headers, start=1):
            cell = ws.cell(row=1, column=col, value=h)
            cell.font = Font(bold=True)
            cell.alignment = Alignment(horizontal="center", vertical="center")

        # ✅ 写内容
        for row_idx, row_data in enumerate(self.temp_schedule, start=2):
            for col_idx, key in enumerate(headers, start=1):
                source_row_idx = row_idx - 2
                if key != "时间" and self.is_post_slot_closed(key, source_row_idx):
                    value = "关闭"
                else:
                    value = row_data.get(key, "")
                cell = ws.cell(row=row_idx, column=col_idx, value=value)

                cell.alignment = Alignment(horizontal="center", vertical="center")

                # 👇 处理人员颜色
                if "(" in value and ")" in value:
                    sid = value.split("(")[-1].strip(")")
                    staff = next((s for s in self.staff_list if s['id'] == sid), None)

                    if staff and 'color' in staff:
                        qcolor = QColor(staff['color'])

                        hex_color = "{:02X}{:02X}{:02X}".format(
                            qcolor.red(), qcolor.green(), qcolor.blue()
                        )

                        # 背景色
                        cell.fill = PatternFill(start_color=hex_color,
                                                end_color=hex_color,
                                                fill_type="solid")

                        # 自动文字颜色（黑/白）
                        brightness = (qcolor.red() * 0.299 +
                                      qcolor.green() * 0.587 +
                                      qcolor.blue() * 0.114)

                        font_color = "000000" if brightness > 186 else "FFFFFF"

                        cell.font = Font(color=font_color, bold=True)

        # ✅ 自动列宽
        for col in range(1, len(headers) + 1):
            ws.column_dimensions[get_column_letter(col)].width = 18

        # ✅ 边框可选（简单版）
        from openpyxl.styles import Border, Side
        thin = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )

        for row in ws.iter_rows():
            for cell in row:
                cell.border = thin

        wb.save(path)
        # ✅ 记录路径（只存目录）
        self.last_export_path = os.path.dirname(path)
        self.save_data()

        QMessageBox.information(self, "成功", f"已导出：{path}")

    def open_closed_slots_dialog(self):
        dialog = QDialog(self)
        dialog.setWindowTitle("设置关闭岗位与时段")
        layout = QVBoxLayout(dialog)
        grid = QGridLayout()
        grid.addWidget(QLabel("岗位\\时段"), 0, 0)
        for col, slot in enumerate(SHIFT_TIMES, start=1):
            grid.addWidget(QLabel(slot), 0, col)

        cbs = {}
        for row, post in enumerate(DISPLAY_ORDER, start=1):
            grid.addWidget(QLabel(post), row, 0)
            for col, _slot in enumerate(SHIFT_TIMES, start=1):
                cb = QCheckBox()
                cb.setChecked((col - 1) in self.closed_post_slots.get(post, []))
                grid.addWidget(cb, row, col, alignment=Qt.AlignmentFlag.AlignCenter)
                cbs[(post, col - 1)] = cb

        layout.addLayout(grid)

        buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        layout.addWidget(buttons)
        buttons.accepted.connect(dialog.accept)
        buttons.rejected.connect(dialog.reject)

        if dialog.exec() == QDialog.DialogCode.Accepted:
            new_config = {}
            for post in DISPLAY_ORDER:
                slots = [idx for (p, idx), cb in cbs.items() if p == post and cb.isChecked()]
                if slots:
                    new_config[post] = slots
            self.closed_post_slots = new_config
            self.save_data()
            if self.temp_schedule:
                self.draw_table(self.temp_schedule)
            else:
                self.check_history()

    def is_slot_closed(self, row_idx):
        return row_idx in self.closed_slots

    def choose_color(self):
        color = QColorDialog.getColor()
        if color.isValid():
            self.selected_color = color.name()
            self.btn_color.setStyleSheet(f"background:{self.selected_color};color:white;")
    def get_color_by_id(self, sid):
        # 用MD5保证稳定
        h = int(hashlib.md5(sid.encode()).hexdigest(), 16)

        # HSV色彩空间（更均匀）
        hue = h % 360  # 色相（0-359）
        saturation = 180 + (h % 60)  # 饱和度（更鲜艳）
        value = 200 + (h % 55)  # 明度（更亮）

        color = QColor()
        color.setHsv(hue, saturation, value)
        return color

    def get_text_color(self, bg_color: QColor):
        # 计算亮度（决定用黑字还是白字）
        brightness = (bg_color.red() * 0.299 +
                      bg_color.green() * 0.587 +
                      bg_color.blue() * 0.114)

        return QColor("black") if brightness > 186 else QColor("white")
    def add_staff(self):
        sid = self.input_id.text().strip()
        name = self.input_name.text().strip()

        if not sid or not name:
            QMessageBox.warning(self, "错误", "编号和姓名不能为空")
            return

        # 防重复ID
        if any(s['id'] == sid for s in self.staff_list):
            QMessageBox.warning(self, "错误", "编号已存在")
            return

        self.staff_list.append({
            "id": sid,
            "name": name,
            "on_leave": False,
            "color": self.selected_color  # ✅ 新增
        })

        self.input_id.clear()
        self.input_name.clear()

        self.refresh_ui()
        self.save_data()

    def save_data(self):
        data = {
            "staff": self.staff_list,
            "full_last_id": self.full_last_id,
            "leave_last_id": self.leave_last_id,
            "history": self.history,
            "last_export_path": self.last_export_path,  # ✅ 新增
            "closed_post_slots": self.closed_post_slots,
            "note_content_html": self.note_content_html
        }
        with open(CONFIG_FILE, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=4)

    def smart_sort_key(s):
        parts = re.split(r'(\d+)', s['id'])
        return [int(p) if p.isdigit() else p for p in parts]

    def generate_schedule(self):
        active = [s for s in self.staff_list if not s.get('on_leave', False)]
        if len(active) < 5:
            QMessageBox.warning(self, "警告", "在岗人数不足5人")
            return

        active_ids = [s['id'] for s in active]

        # 锚点
        last_id = self.leave_last_id if any(s.get('on_leave', False) for s in self.staff_list) else self.full_last_id
        anchor_staff = self.anchor_box.currentData()

        if anchor_staff:
            start_idx = active_ids.index(anchor_staff['id'])
        else:
            start_idx = active_ids.index(last_id) if last_id in active_ids else 0

        # 跨天接力点
        self.today_next_anchor_id = active_ids[(start_idx - 1) % len(active_ids)]

        mode_pair = self.chk_import1_hall_rotate.isChecked()
        mode_import1 = self.chk_import1_rotate.isChecked()

        schedule = []
        self.last_shift_map = {}

        try:
            for i in range(8):
                row = {"时间": SHIFT_TIMES[i]}

                # =====================
                # 🔴 模式3：大厅↔进口一
                # =====================
                if mode_pair:
                    if i == 0:
                        hall_idx = start_idx % len(active_ids)
                        import1_idx = (hall_idx + 3) % len(active_ids)

                        self.hall_pair_ids = [
                            active_ids[hall_idx],
                            active_ids[import1_idx]
                        ]
                    else:
                        self.hall_pair_ids[0], self.hall_pair_ids[1] = self.hall_pair_ids[1], self.hall_pair_ids[0]

                    row["进港大厅"] = self.format_staff(self.hall_pair_ids[0])
                    row["进口一"] = self.format_staff(self.hall_pair_ids[1])


                # =====================
                # 🟢 / 🔵 默认
                # =====================
                else:
                    f_hall_id = active_ids[start_idx % len(active_ids)]

                    if not mode_import1:
                        f_exit_id = active_ids[(start_idx + 3) % len(active_ids)] if len(active_ids) >= 6 else None
                    else:
                        f_exit_id = None

                    row["进港大厅"] = self.format_staff(f_hall_id)
                    row["进口一"] = self.format_staff(f_exit_id) if f_exit_id else "---"


                # =====================
                # 第一班
                # =====================
                if i == 0:
                    if mode_pair:
                        fill_targets = [ "出口", "值机室二", "进口二","值机室一"]
                    elif mode_import1:
                        fill_targets = ["出口", "值机室二", "进口一", "进口二","值机室一" ]
                    else:
                        fill_targets = [ "出口", "值机室二", "进口二","值机室一"]

                    base_idx = start_idx % len(active_ids)
                    current_offset = 1

                    exclude_ids = set()

                    if mode_pair:
                        exclude_ids.update(self.hall_pair_ids)
                    else:
                        exclude_ids.add(f_hall_id)
                        if f_exit_id:
                            exclude_ids.add(f_exit_id)

                    for post in fill_targets:
                        while True:
                            idx = (base_idx + current_offset) % len(active_ids)
                            sid = active_ids[idx]
                            # print(sid)
                            current_offset += 1

                            if sid not in exclude_ids:
                                row[post] = self.format_staff(sid)
                                self.last_shift_map[post] = sid
                                break

                # =====================
                # 后续轮转
                # =====================
                else:
                    if mode_pair:
                        flow_map = {
                            "进口二": "值机室二",
                            "值机室一": "进口二",
                            "出口": "值机室一",
                            "值机室二": "出口"
                        }
                    elif mode_import1:
                        flow_map = {
                            "进口二": "进口一",
                            "值机室一": "进口二",
                            "出口": "值机室一",
                            "值机室二": "出口",
                            "进口一": "值机室二",
                        }
                    else:
                        flow_map = {
                            "进口二": "值机室二",
                            "值机室一": "进口二",
                            "出口": "值机室一",
                            "值机室二": "出口"
                        }

                    new_map = {}

                    for post, prev_post in flow_map.items():
                        sid = self.last_shift_map[prev_post]
                        new_map[post] = sid
                        row[post] = self.format_staff(sid)

                    self.last_shift_map = new_map

                schedule.append(row)

            if mode_pair and len(schedule) >= 2:
                base_posts = ["进口一", "进港大厅"]
                for post in base_posts:
                    schedule[-1][post] = schedule[0].get(post, schedule[-1].get(post, ""))
            self.temp_schedule = schedule
            self.draw_table(schedule)

        except Exception as e:
            QMessageBox.critical(self, "排班错误", f"计算失败: {str(e)}")


    def lock_and_save(self):
        if not self.temp_schedule: return
        date_str = self.date_edit.date().toString("yyyy-MM-dd")
        has_leave = any(s.get('on_leave', False) for s in self.staff_list)

        # 1. 记录历史
        self.history[date_str] = {"mode": "请假班" if has_leave else "全员班", "data": self.temp_schedule}

        # 2. 核心：更新该模式下“值机室二”的最后一个人，作为下一次排班的起点
        last_id = self.today_next_anchor_id

        if has_leave:
            self.leave_last_id = last_id
        else:
            self.full_last_id = last_id

        self.save_data();
        self.temp_schedule = None
        QMessageBox.information(self, "成功",
                                f"保存成功！下一次{'请假班' if has_leave else '全员班'}将由 ID:{last_id} 开始排进港大厅。")

    # --- 以下为通用UI维护函数 ---
    def refresh_ui(self):
        self.staff_list.sort(key=lambda x: int(x['id']))
        self.staff_table.setRowCount(0)
        self.anchor_box.clear()
        self.anchor_box.addItem("--- 自动接班模式 ---", None)

        for i, s in enumerate(self.staff_list):
            self.staff_table.insertRow(i)

            self.staff_table.setItem(i, 0, QTableWidgetItem(s['id']))
            name_item = QTableWidgetItem(s['name'])

            # 获取颜色
            color = s.get("color", "#3498db")

            qcolor = QColor(color)
            name_item.setForeground(qcolor)

            # 加粗 + 居中（更像标签）
            font = name_item.font()
            font.setBold(True)
            name_item.setFont(font)
            name_item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)

            self.staff_table.setItem(i, 1, name_item)

            # ✅ 在岗checkbox（修复lambda坑）
            cb = QCheckBox("在岗")
            cb.setChecked(not s.get('on_leave', False))
            cb.stateChanged.connect(partial(self.update_status, i))
            self.staff_table.setCellWidget(i, 2, cb)

            # ✅ 编辑按钮
            btn_edit = QPushButton("编辑")
            btn_edit.setStyleSheet("background:#f39c12;color:white;")
            btn_edit.clicked.connect(lambda _, idx=i: self.edit_staff(idx))
            self.staff_table.setCellWidget(i, 3, btn_edit)

            # 删除按钮（列往后移）
            btn_del = QPushButton("删除")
            btn_del.setStyleSheet("background:#e74c3c;color:white;")
            btn_del.clicked.connect(lambda _, idx=i: self.delete_staff(idx))
            self.staff_table.setCellWidget(i, 4, btn_del)

            # anchor 下拉
            if not s.get('on_leave', False):
                self.anchor_box.addItem(f"{s['name']}({s['id']})", s)

    def delete_staff(self, idx):
        reply = QMessageBox.question(
            self,
            "确认删除",
            f"确定删除 {self.staff_list[idx]['name']} 吗？",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No
        )

        if reply == QMessageBox.StandardButton.Yes:
            self.staff_list.pop(idx)
            self.refresh_ui()
            self.save_data()

    def get_staff_by_id(self, sid):
        return next((s for s in self.staff_list if s['id'] == sid), None)

    def format_staff(self, sid):
        s = self.get_staff_by_id(sid)
        if not s:
            return "---"
        return f"{s['name']}({sid})"
    def edit_staff(self, idx):
        staff = self.staff_list[idx]

        new_id = self.staff_table.item(idx, 0).text().strip()
        new_name = self.staff_table.item(idx, 1).text().strip()
        color = QColorDialog.getColor()
        if color.isValid():
            staff['color'] = color.name()

        if not new_id or not new_name:
            QMessageBox.warning(self, "错误", "编号和姓名不能为空")
            return

        # ❗如果编号改了，要防重复
        for i, s in enumerate(self.staff_list):
            if i != idx and s['id'] == new_id:
                QMessageBox.warning(self, "错误", "编号已存在")
                return

        # 更新数据
        staff['id'] = new_id
        staff['name'] = new_name

        self.save_data()
        self.refresh_ui()

        QMessageBox.information(self, "成功", "修改完成")
    def change_day(self, delta):
        self.date_edit.setDate(self.date_edit.date().addDays(delta))

    def check_history(self):
        ds = self.date_edit.date().toString("yyyy-MM-dd")
        if ds in self.history:
            self.draw_table(self.history[ds]["data"])
        else:
            self.res_table.clearContents()

    def update_status(self, idx, state):
        self.staff_list[idx]['on_leave'] = (state == 0)
        self.refresh_ui()
        self.save_data()

    from PyQt6.QtGui import QColor, QFont

    def is_post_slot_closed(self, post, row_idx):
        return row_idx in self.closed_post_slots.get(post, [])
    def draw_table(self, data):
        self.res_table.clearContents()

        # ✅ 找到列索引
        col_map = {name: i for i, name in enumerate(["时间"] + DISPLAY_ORDER)}

        highlight_cols = ["进口二", "出口"]

        for i, row in enumerate(data):
            # 时间列
            self.res_table.setItem(i, 0, QTableWidgetItem(row["时间"]))
            for j, post in enumerate(DISPLAY_ORDER):
                if self.is_post_slot_closed(post, i):
                    text = "关闭"
                else:
                    text = row.get(post, "")
                item = QTableWidgetItem(text)

                if text == "关闭":
                    item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                    item.setForeground(QColor("#ffffff"))
                    item.setBackground(QColor("#7f8c8d"))
                    font = item.font()
                    font.setBold(True)
                    item.setFont(font)
                    self.res_table.setItem(i, j + 1, item)
                    continue

                # ✅ 人员颜色标签化（方案一）
                if "(" in text and ")" in text:
                    sid = text.split("(")[-1].strip(")")

                    # 找人
                    staff = next((s for s in self.staff_list if s['id'] == sid), None)
                    if staff and 'color' in staff:
                        bg_color = QColor(staff['color'])

                        item.setBackground(bg_color)
                        item.setForeground(self.get_text_color(bg_color))

                        font = item.font()
                        font.setBold(True)
                        item.setFont(font)

                        item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)

                # ✅ 高亮逻辑
                if post in ["进口二", "出口"]:
                    font = item.font()
                    font.setBold(True)
                    font.setPointSize(font.pointSize() + 1)
                    item.setFont(font)

                self.res_table.setItem(i, j + 1, item)

    def open_closed_slots_dialog(self):
        dialog = QDialog(self)
        dialog.setWindowTitle("设置关闭岗位与时段")
        layout = QVBoxLayout(dialog)
        grid = QGridLayout()
        grid.addWidget(QLabel("岗位\\时段"), 0, 0)
        for col, slot in enumerate(SHIFT_TIMES, start=1):
            grid.addWidget(QLabel(slot), 0, col)

        cbs = {}
        for row, post in enumerate(DISPLAY_ORDER, start=1):
            grid.addWidget(QLabel(post), row, 0)
            for col, _slot in enumerate(SHIFT_TIMES, start=1):
                cb = QCheckBox()
                cb.setChecked((col - 1) in self.closed_post_slots.get(post, []))
                grid.addWidget(cb, row, col, alignment=Qt.AlignmentFlag.AlignCenter)
                cbs[(post, col - 1)] = cb

        layout.addLayout(grid)

        buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        layout.addWidget(buttons)
        buttons.accepted.connect(dialog.accept)
        buttons.rejected.connect(dialog.reject)

        if dialog.exec() == QDialog.DialogCode.Accepted:
            new_config = {}
            for post in DISPLAY_ORDER:
                slots = [idx for (p, idx), cb in cbs.items() if p == post and cb.isChecked()]
                if slots:
                    new_config[post] = slots
            self.closed_post_slots = new_config
            self.save_data()
            if self.temp_schedule:
                self.draw_table(self.temp_schedule)
            else:
                self.check_history()

    def load_note_editor(self):
        self.note_editor.blockSignals(True)
        self.note_editor.setHtml(self.note_content_html or "")
        print(self.note_content_html)
        self.note_editor.blockSignals(False)
        self.adjust_note_height()

    def on_note_changed(self):
        self.note_content_html = self.note_editor.toHtml()
        self.adjust_note_height()
        self.save_data()



    def set_note_text_color(self):
        color = QColorDialog.getColor()
        if not color.isValid():
            return
        self.note_editor.setTextColor(color)
        self.on_note_changed()

    def set_note_bg_color(self):
        color = QColorDialog.getColor()
        if not color.isValid():
            return
        self.note_editor.setTextBackgroundColor(color)
        self.on_note_changed()

    def toggle_note_bold(self):
        fw = self.note_editor.fontWeight()
        self.note_editor.setFontWeight(QFont.Weight.Normal if fw >= int(QFont.Weight.Bold) else QFont.Weight.Bold)
        self.on_note_changed()

    def adjust_note_height(self):
        doc_h = int(self.note_editor.document().size().height())
        # 初始高度尽量小，优先保证排班表完整显示；内容增多后再适度变高
        self.note_editor.setMinimumHeight(max(20, min(10, doc_h + 8)))


# if __name__ == "__main__":
#     app = QApplication(sys.argv)
#
#     login = LoginDialog()
#     if login.exec() != QDialog.DialogCode.Accepted:
#         sys.exit()
#
#     win = PortShiftSystem()
#     win.user_role = login.user_role  # 先设置权限
#     win.apply_permission()  # 再应用权限
#     win.show()
#
#     sys.exit(app.exec())

if __name__ == "__main__":
    app = QApplication(sys.argv)

    win = PortShiftSystem()
    win.user_role = "admin"  # 默认管理员权限（或直接删权限逻辑）
    win.apply_permission()

    win.show()
    sys.exit(app.exec())
