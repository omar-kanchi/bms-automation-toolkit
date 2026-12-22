"""Create a synthetic point schedule; no real equipment is represented."""
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

rows = [
    ("UPS_01", "OutputVoltage", "float", 480.0, "V", "Simulated UPS output voltage"),
    ("UPS_01", "LoadPercent", "float", 42.5, "%", "Simulated load percentage"),
    ("UPS_01", "BatteryRuntime", "int", 35, "min", "Simulated runtime remaining"),
    ("UPS_01", "OnBattery", "bool", False, "", "Simulated battery operation state"),
    ("PDU_01", "ActivePower", "float", 95.2, "kW", "Simulated output active power"),
    ("PDU_01", "BreakerClosed", "bool", True, "", "Simulated breaker position"),
    ("CRAC_01", "SupplyTemperature", "float", 22.5, "degC", "Simulated supply air temperature"),
    ("CRAC_01", "FanRunning", "bool", True, "", "Simulated fan status"),
    ("CRAC_01", "OperatingMode", "str", "Cooling", "", "Simulated equipment mode"),
]
wb = Workbook()
ws = wb.active
ws.title = "Points"
ws.append(["equipment", "point", "data_type", "initial_value", "unit", "description"])
for row in rows:
    ws.append(row)
for cell in ws[1]:
    cell.font = Font(bold=True, color="FFFFFF")
    cell.fill = PatternFill("solid", fgColor="176B87")
    cell.alignment = Alignment(vertical="center")
for column, width in zip("ABCDEF", [20, 24, 14, 18, 12, 44]):
    ws.column_dimensions[column].width = width
ws.freeze_panes = "A2"
ws.auto_filter.ref = ws.dimensions
wb.save(Path(__file__).with_name("point_schedule.xlsx"))
