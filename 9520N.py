from __future__ import annotations

import csv
import shutil
import time
import tkinter as tk
from datetime import datetime
from pathlib import Path
from tkinter import messagebox

from pymodbus.client import ModbusTcpClient

try:
    from openpyxl import load_workbook
except ImportError:
    load_workbook = None


IP = "192.168.50.152"
PORT = 502
SLAVE_ID = 1

SCREEN_REFRESH_MS = 1000
LOG_MINUTES = (0, 15, 30, 45)

BASE_DIR = Path(__file__).resolve().parent
CSV_LOG_FILE = BASE_DIR / "fg9520n_log.csv"
TEMPLATE_XLSX = BASE_DIR / "自發電測試紀錄表V5.xlsx"
OUTPUT_XLSX = BASE_DIR / "自發電測試紀錄表V5_自動紀錄.xlsx"


GEN_STATUS = {
    0: "待機",
    1: "預熱",
    2: "燃油輸出",
    3: "起動",
    4: "起動間隔",
    5: "安全延時",
    6: "開機怠速",
    7: "高速暖機",
    8: "等待帶載",
    9: "正常運行",
    10: "高速散熱",
    11: "停機怠速",
    12: "得電停機",
    13: "等待停穩",
    14: "過停穩",
    15: "停機失敗",
}

SWITCH_STATUS = {
    0: "正在同步",
    1: "合閘延時",
    2: "等待合閘輸入",
    3: "已合閘",
    4: "正在卸載",
    5: "分閘延時",
    6: "等待分閘輸入",
    7: "已分閘",
}

UNIT_MAP = {
    "市電UAB": "V",
    "市電UBC": "V",
    "市電UCA": "V",
    "市電UA": "V",
    "市電UB": "V",
    "市電UC": "V",
    "市電頻率": "Hz",
    "市電總功率": "kW",
    "發電UAB": "V",
    "發電UBC": "V",
    "發電UCA": "V",
    "發電UA": "V",
    "發電UB": "V",
    "發電UC": "V",
    "發電頻率": "Hz",
    "電壓差": "V",
    "頻率差": "Hz",
    "相位差": "°",
    "目前有功%": "%",
    "目標有功%": "%",
    "目前無功%": "%",
    "目標無功%": "%",
    "GOV輸出%": "%",
    "AVR輸出%": "%",
    "A相電流": "A",
    "B相電流": "A",
    "C相電流": "A",
    "總有功kW": "kW",
    "總無功kVar": "kVar",
    "總視在kVA": "kVA",
    "平均PF": "",
    "轉速RPM": "RPM",
    "電池電壓": "V",
    "充電機電壓": "V",
    "溫度": "°C",
    "油壓": "kPa",
    "液位": "%",
}

CSV_FIELDS = [
    "時間", "市電UAB", "市電UBC", "市電UCA", "市電UA", "市電UB", "市電UC",
    "市電頻率", "市電總功率", "發電UAB", "發電UBC", "發電UCA",
    "發電UA", "發電UB", "發電UC", "發電頻率", "A相電流", "B相電流",
    "C相電流", "總有功kW", "總無功kVar", "總視在kVA", "平均PF",
    "轉速RPM", "電池電壓", "溫度", "油壓", "液位", "發電機狀態", "發電開關狀態",
]


def to_signed_16(value: int) -> int:
    return value - 65536 if value >= 32768 else value


def to_signed_32(low: int, high: int) -> int:
    value = (high << 16) | low
    return value - 4294967296 if value >= 2147483648 else value


def clean_invalid(value):
    if isinstance(value, (int, float)) and value in (32766, 32767, 65535):
        return "N/A"
    return value


class FG9520NController:
    def __init__(self):
        self.client = ModbusTcpClient(host=IP, port=PORT, timeout=3)

    def connect(self) -> bool:
        return self.client.connect()

    def close(self) -> None:
        try:
            self.client.close()
        except Exception:
            pass

    def reconnect(self) -> bool:
        self.close()
        time.sleep(0.3)
        self.client = ModbusTcpClient(host=IP, port=PORT, timeout=3)
        return self.connect()

    def read_regs(self, address: int, count: int) -> list[int]:
        result = self.client.read_holding_registers(address=address, count=count, slave=SLAVE_ID)

        if result.isError():
            if not self.reconnect():
                raise RuntimeError("Modbus 重新連線失敗")

            result = self.client.read_holding_registers(address=address, count=count, slave=SLAVE_ID)

            if result.isError():
                raise RuntimeError(str(result))

        time.sleep(0.05)
        return result.registers

    def pulse_coil(self, address: int, seconds: float = 0.5) -> None:
        result = self.client.write_coil(address=address, value=True, slave=SLAVE_ID)
        if result.isError():
            raise RuntimeError(str(result))

        time.sleep(seconds)

        result = self.client.write_coil(address=address, value=False, slave=SLAVE_ID)
        if result.isError():
            raise RuntimeError(str(result))

    def write_reg(self, address: int, value: int) -> None:
        result = self.client.write_register(address=address, value=value, slave=SLAVE_ID)
        if result.isError():
            raise RuntimeError(str(result))

    def remote_start(self) -> None:
        self.pulse_coil(0)

    def remote_stop(self) -> None:
        self.pulse_coil(1)

    def remote_auto(self) -> None:
        self.pulse_coil(3)

    def remote_manual(self) -> None:
        self.pulse_coil(4)

    def gen_close_breaker(self) -> None:
        self.pulse_coil(5)

    def gen_open_breaker(self) -> None:
        self.pulse_coil(6)

    def set_active_power_percent(self, percent: float) -> None:
        value = int(round(percent * 10))
        if not 0 <= value <= 1000:
            raise ValueError("有功百分比必須在 0.0 ~ 100.0 之間")
        self.write_reg(4368, value)

    def set_reactive_power_percent(self, percent: float) -> None:
        value = int(round(percent * 10))
        if not 0 <= value <= 1000:
            raise ValueError("無功百分比必須在 0.0 ~ 100.0 之間")
        self.write_reg(4370, value)

    def read_status(self) -> dict[str, object]:
        mains = self.read_regs(120, 20)
        mains_total_kw = self.read_regs(253, 1)
        gen = self.read_regs(140, 30)
        power = self.read_regs(174, 28)
        engine = self.read_regs(212, 17)
        states = self.read_regs(260, 6)

        total_kw = to_signed_32(power[6], power[7]) / 10.0
        total_kvar = to_signed_32(power[14], power[15]) / 10.0
        total_kva = to_signed_32(power[22], power[23]) / 10.0

        data = {
            "市電UAB": mains[0] / 10.0,
            "市電UBC": mains[2] / 10.0,
            "市電UCA": mains[4] / 10.0,
            "市電UA": mains[6] / 10.0,
            "市電UB": mains[8] / 10.0,
            "市電UC": mains[10] / 10.0,
            "市電頻率": mains[15] / 100.0,
            "市電總功率": mains_total_kw[0] / 10.0,

            "發電UAB": gen[0] / 10.0,
            "發電UBC": gen[2] / 10.0,
            "發電UCA": gen[4] / 10.0,
            "發電UA": gen[6] / 10.0,
            "發電UB": gen[8] / 10.0,
            "發電UC": gen[10] / 10.0,
            "發電頻率": gen[15] / 100.0,

            "電壓差": to_signed_16(gen[16]),
            "頻率差": to_signed_16(gen[17]) / 100.0,
            "相位差": to_signed_16(gen[18]) / 10.0,
            "目前有功%": to_signed_16(gen[19]) / 10.0,
            "目標有功%": to_signed_16(gen[20]) / 10.0,
            "目前無功%": to_signed_16(gen[21]) / 10.0,
            "目標無功%": to_signed_16(gen[22]) / 10.0,
            "GOV輸出%": to_signed_16(gen[23]) / 10.0,
            "AVR輸出%": to_signed_16(gen[24]) / 10.0,

            "A相電流": gen[26] / 10.0,
            "B相電流": gen[27] / 10.0,
            "C相電流": gen[28] / 10.0,

            "總有功kW": total_kw,
            "總無功kVar": total_kvar,
            "總視在kVA": total_kva,
            "平均PF": to_signed_16(power[27]) / 1000.0,

            "轉速RPM": engine[0],
            "電池電壓": engine[1] / 10.0,
            "充電機電壓": engine[2] / 10.0,
            "溫度": engine[8],
            "油壓": engine[10],
            "液位": engine[12],

            "發電機狀態": GEN_STATUS.get(states[0], f"未知({states[0]})"),
            "遠端開機狀態": states[2],
            "發電開關狀態": SWITCH_STATUS.get(states[4], f"未知({states[4]})"),
        }

        for key in ("轉速RPM", "溫度", "油壓"):
            data[key] = clean_invalid(data[key])

        return data


class DataLogger:
    def write_csv(self, data: dict[str, object]) -> None:
        row = {"時間": datetime.now().strftime("%Y-%m-%d %H:%M:%S")}

        for field in CSV_FIELDS:
            if field != "時間":
                row[field] = data.get(field, "")

        file_exists = CSV_LOG_FILE.exists()

        with CSV_LOG_FILE.open("a", encoding="utf-8-sig", newline="") as f:
            writer = csv.DictWriter(f, fieldnames=CSV_FIELDS)
            if not file_exists:
                writer.writeheader()
            writer.writerow(row)

    def ensure_excel_file(self) -> None:
        if load_workbook is None:
            raise RuntimeError("尚未安裝 openpyxl，請執行：pip install openpyxl")

        if not OUTPUT_XLSX.exists():
            if TEMPLATE_XLSX.exists():
                shutil.copyfile(TEMPLATE_XLSX, OUTPUT_XLSX)
            else:
                raise FileNotFoundError(
                    f"找不到 Excel 範本：{TEMPLATE_XLSX}\n"
                    "請把 自發電測試紀錄表V5.xlsx 放在程式同一個資料夾。"
                )

    def find_next_row(self, ws, start_row: int = 14) -> int:
        row = start_row
        while ws.cell(row=row, column=2).value not in (None, ""):
            row += 1
        return row

    def write_excel(self, data: dict[str, object]) -> int:
        self.ensure_excel_file()

        wb = load_workbook(OUTPUT_XLSX)
        ws = wb.active

        row = self.find_next_row(ws)
        now = datetime.now()

        ws.cell(row=row, column=2).value = now.strftime("%Y-%m-%d %H:%M:%S")
        ws.cell(row=row, column=3).value = data.get("市電UAB", "")
        ws.cell(row=row, column=4).value = data.get("市電UBC", "")
        ws.cell(row=row, column=5).value = data.get("市電UCA", "")
        ws.cell(row=row, column=6).value = data.get("市電UA", "")
        ws.cell(row=row, column=7).value = data.get("市電頻率", "")
        ws.cell(row=row, column=8).value = data.get("市電總功率", "")

        ws.cell(row=row, column=9).value = data.get("發電UAB", "")
        ws.cell(row=row, column=10).value = data.get("發電UBC", "")
        ws.cell(row=row, column=11).value = data.get("發電UCA", "")
        ws.cell(row=row, column=12).value = data.get("發電頻率", "")
        ws.cell(row=row, column=13).value = data.get("總有功kW", "")
        ws.cell(row=row, column=14).value = data.get("總無功kVar", "")
        ws.cell(row=row, column=15).value = data.get("總視在kVA", "")
        ws.cell(row=row, column=16).value = data.get("平均PF", "")
        ws.cell(row=row, column=17).value = data.get("發電機狀態", "")
        ws.cell(row=row, column=18).value = data.get("發電開關狀態", "")

        wb.save(OUTPUT_XLSX)
        return row

    def write_both(self, data: dict[str, object]) -> int:
        self.write_csv(data)
        return self.write_excel(data)


class App:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("FG9520N 控制器 - 最終版")

        self.ctrl = FG9520NController()
        self.logger = DataLogger()

        self.connected = False
        self.auto_refresh = True
        self.refreshing = False
        self.refresh_job = None

        self.excel_logging_enabled = True
        self.last_log_slot = None

        self.status_text = tk.StringVar(value="尚未連線")
        self.log_status_text = tk.StringVar(value="紀錄：啟用，固定 00 / 15 / 30 / 45 分")
        self.active_power = tk.StringVar(value="50.0")
        self.reactive_power = tk.StringVar(value="0.0")

        self.build_ui()

    def build_ui(self) -> None:
        top = tk.Frame(self.root, padx=10, pady=10)
        top.pack(fill="x")

        tk.Label(top, text=f"IP：{IP}  Port：{PORT}  Slave：{SLAVE_ID}").pack(anchor="w")
        tk.Label(top, textvariable=self.status_text).pack(anchor="w")
        tk.Label(top, textvariable=self.log_status_text).pack(anchor="w")

        btns = tk.Frame(self.root, padx=10, pady=5)
        btns.pack(fill="x")

        tk.Button(btns, text="連線", width=14, command=self.connect).grid(row=0, column=0, padx=4, pady=4)
        tk.Button(btns, text="讀取狀態", width=14, command=self.refresh).grid(row=0, column=1, padx=4, pady=4)
        tk.Button(btns, text="開始刷新", width=14, command=self.start_auto_refresh).grid(row=0, column=2, padx=4, pady=4)
        tk.Button(btns, text="停止刷新", width=14, command=self.stop_auto_refresh).grid(row=0, column=3, padx=4, pady=4)

        tk.Button(btns, text="自動模式", width=14, command=lambda: self.safe_cmd(self.ctrl.remote_auto)).grid(row=1, column=0, padx=4, pady=4)
        tk.Button(btns, text="手動模式", width=14, command=lambda: self.safe_cmd(self.ctrl.remote_manual)).grid(row=1, column=1, padx=4, pady=4)
        tk.Button(btns, text="開機", width=14, command=lambda: self.confirm_cmd("確認要遠端開機？", self.ctrl.remote_start)).grid(row=2, column=0, padx=4, pady=4)
        tk.Button(btns, text="停機", width=14, command=lambda: self.confirm_cmd("確認要遠端停機？", self.ctrl.remote_stop)).grid(row=2, column=1, padx=4, pady=4)
        tk.Button(btns, text="發電合閘", width=14, command=lambda: self.confirm_cmd("確認要發電合閘？請確認同步條件與現場安全。", self.ctrl.gen_close_breaker)).grid(row=3, column=0, padx=4, pady=4)
        tk.Button(btns, text="發電分閘", width=14, command=lambda: self.confirm_cmd("確認要發電分閘？", self.ctrl.gen_open_breaker)).grid(row=3, column=1, padx=4, pady=4)

        tk.Button(btns, text="啟用紀錄", width=14, command=self.enable_logging).grid(row=4, column=0, padx=4, pady=4)
        tk.Button(btns, text="停止紀錄", width=14, command=self.disable_logging).grid(row=4, column=1, padx=4, pady=4)
        tk.Button(btns, text="立即紀錄一次", width=14, command=self.manual_log_once).grid(row=4, column=2, padx=4, pady=4)

        power_box = tk.LabelFrame(self.root, text="功率設定", padx=10, pady=10)
        power_box.pack(fill="x", padx=10, pady=5)

        tk.Label(power_box, text="有功%：").grid(row=0, column=0, sticky="e")
        tk.Entry(power_box, textvariable=self.active_power, width=10).grid(row=0, column=1)
        tk.Button(power_box, text="設定有功", command=self.set_active).grid(row=0, column=2, padx=4)

        tk.Label(power_box, text="無功%：").grid(row=1, column=0, sticky="e")
        tk.Entry(power_box, textvariable=self.reactive_power, width=10).grid(row=1, column=1)
        tk.Button(power_box, text="設定無功", command=self.set_reactive).grid(row=1, column=2, padx=4)

        data_box = tk.Frame(self.root, padx=10, pady=10)
        data_box.pack(fill="both", expand=True)

        self.text = tk.Text(data_box, width=85, height=32)
        self.text.pack(fill="both", expand=True)

    def connect(self) -> None:
        try:
            self.connected = self.ctrl.connect()
            if self.connected:
                self.status_text.set("連線成功")
                self.refresh()
            else:
                self.status_text.set("連線失敗")
        except Exception as exc:
            self.connected = False
            messagebox.showerror("連線錯誤", str(exc))

    def ensure_connected(self) -> bool:
        if not self.connected:
            self.connect()
        return self.connected

    def format_value(self, key: str, value: object) -> str:
        unit = UNIT_MAP.get(key, "")

        if isinstance(value, float):
            text = f"{value:.2f}".rstrip("0").rstrip(".")
        else:
            text = str(value)

        if unit and value != "N/A":
            return f"{key}: {text} {unit}"

        return f"{key}: {text}"

    def refresh(self) -> None:
        if not self.ensure_connected():
            return

        try:
            data = self.ctrl.read_status()

            self.text.delete("1.0", tk.END)

            for key, value in data.items():
                self.text.insert(tk.END, self.format_value(key, value) + "\n")

            self.check_fixed_time_log(data)

        except Exception as exc:
            self.status_text.set(f"讀取異常：{exc}")

    def check_fixed_time_log(self, data: dict[str, object]) -> None:
        if not self.excel_logging_enabled:
            return

        current = datetime.now()

        if current.minute not in LOG_MINUTES:
            return

        slot = current.strftime("%Y%m%d%H%M")

        if self.last_log_slot == slot:
            return

        try:
            row = self.logger.write_both(data)
            self.last_log_slot = slot
            self.log_status_text.set(
                f"已紀錄 {current.strftime('%Y-%m-%d %H:%M:%S')}，Excel 第 {row} 列"
            )
        except Exception as exc:
            self.last_log_slot = slot
            self.log_status_text.set(f"紀錄失敗：{exc}")

    def manual_log_once(self) -> None:
        if not self.ensure_connected():
            return

        try:
            data = self.ctrl.read_status()
            row = self.logger.write_both(data)
            self.log_status_text.set(f"已手動紀錄一次，Excel 第 {row} 列")
            self.refresh()
        except Exception as exc:
            messagebox.showerror("紀錄失敗", str(exc))

    def enable_logging(self) -> None:
        self.excel_logging_enabled = True
        self.log_status_text.set("紀錄：啟用，固定 00 / 15 / 30 / 45 分")

    def disable_logging(self) -> None:
        self.excel_logging_enabled = False
        self.log_status_text.set("紀錄：停止")

    def safe_cmd(self, func) -> None:
        if not self.ensure_connected():
            return

        try:
            func()
            self.refresh()
        except Exception as exc:
            messagebox.showerror("命令失敗", str(exc))

    def confirm_cmd(self, msg: str, func) -> None:
        if messagebox.askyesno("安全確認", msg):
            self.safe_cmd(func)

    def set_active(self) -> None:
        try:
            percent = float(self.active_power.get())
            self.confirm_cmd(
                f"確認設定有功輸出為 {percent:.1f}%？",
                lambda: self.ctrl.set_active_power_percent(percent),
            )
        except ValueError as exc:
            messagebox.showerror("輸入錯誤", str(exc))

    def set_reactive(self) -> None:
        try:
            percent = float(self.reactive_power.get())
            self.confirm_cmd(
                f"確認設定無功輸出為 {percent:.1f}%？",
                lambda: self.ctrl.set_reactive_power_percent(percent),
            )
        except ValueError as exc:
            messagebox.showerror("輸入錯誤", str(exc))

    def start_auto_refresh(self) -> None:
        self.auto_refresh = True

        if self.refresh_job is None:
            self.refresh_loop()

    def stop_auto_refresh(self) -> None:
        self.auto_refresh = False

        if self.refresh_job is not None:
            self.root.after_cancel(self.refresh_job)
            self.refresh_job = None

    def refresh_loop(self) -> None:
        if not self.auto_refresh:
            self.refresh_job = None
            return

        if not self.refreshing:
            self.refreshing = True

            try:
                self.refresh()
            finally:
                self.refreshing = False

        self.refresh_job = self.root.after(SCREEN_REFRESH_MS, self.refresh_loop)


if __name__ == "__main__":
    root = tk.Tk()
    app = App(root)
    app.refresh_loop()
    root.mainloop()