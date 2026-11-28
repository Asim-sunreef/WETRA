#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
SUNREEF ECAD 3.0 — Electrical CAD for Sunreef Yachts (single-file edition)

Run:     python SunreefECAD.py  [project.secad]
Needs:   Python 3.10+  (PySide6 and openpyxl are installed automatically on first start)
Build a stand-alone Windows program (one .exe file):
         pip install pyinstaller
         pyinstaller --onefile --windowed --name SunreefECAD SunreefECAD.py

Everything (schematic editor, parts management, device dialog, cable schedule, 18 reports,
PDF/Excel export, macros) is contained in this one file. The modules are embedded below and
loaded in memory by a small importer.
"""
import importlib.abc
import importlib.util
import subprocess
import sys


def _ensure_deps():
    missing = []
    for mod, pkg in (("PySide6", "PySide6"), ("openpyxl", "openpyxl")):
        try:
            __import__(mod)
        except ImportError:
            missing.append(pkg)
    if missing and not getattr(sys, "frozen", False):
        print("Installing", ", ".join(missing), "…")
        subprocess.check_call([sys.executable, "-m", "pip", "install", "--quiet", *missing])


_SOURCES = {}

# ====================================================================================================
# MODULE secad
# ====================================================================================================
_SOURCES['secad'] = (True, r'''''')

# ====================================================================================================
# MODULE secad.catalog
# ====================================================================================================
_SOURCES['secad.catalog'] = (False, r'''"""Starter parts catalogue (marine + industrial).

IMPORTANT: order data is a starting point only — verify every part number against the
manufacturer / supplier catalogue before ordering. Import your company EPLAN parts database
(Parts management > Import) to replace / extend this list.
"""

VERIFY = "Starter catalogue — verify order data"
CATALOG = []


def P(part_no, manufacturer, description, group, template="", type_no="", rating="", sub="", accessories="",
      voltage="", current="", power="", poles="", coil="", cores="", csa="", od="", unit="pcs", cert="",
      mounting="", w="", h="", d="", top="Electrical engineering"):
    from .partsdb import GROUP_PREFIX
    CATALOG.append({
        "part_no": part_no, "erp_no": "", "type_no": type_no or part_no, "order_no": part_no,
        "manufacturer": manufacturer, "supplier": "", "description": description, "description2": "",
        "top_group": top, "product_group": group, "sub_group": sub, "prefix": GROUP_PREFIX.get(group, ""),
        "certificate": cert, "notes": VERIFY, "price": "", "currency": "EUR", "unit": unit, "pack_qty": "1",
        "lead_time": "", "discontinued": "", "rating": rating, "voltage": voltage, "current": current,
        "power": power, "poles": poles, "coil_voltage": coil, "cores": cores, "csa": csa, "outer_dia": od,
        "width": w, "height": h, "depth": d, "weight": "", "mounting": mounting,
        "function_template": template, "accessories": accessories,
    })


# ------------------------------------------------------------------ ABB miniature circuit breakers
for amps in (1, 2, 4, 6, 10, 13, 16, 20, 25, 32, 40, 50, 63):
    for poles, code, tpl in ((1, "251", "breaker_1p | 1,2"), (2, "252", "breaker_2p | 1,2,3,4"),
                             (3, "253", "breaker_3p | 1,2,3,4,5,6")):
        P(f"2CDS{code}001R{amps:03d}4", "ABB", f"MCB S20{poles} {poles}P C{amps}", "Circuit breaker",
          tpl, f"S20{poles}-C{amps}", f"C{amps}, {poles}P, 6 kA", "C-curve", "S2C-H11L",
          "230/400 V AC", str(amps), "", str(poles), mounting="DIN rail 35 mm", w=str(17.5 * poles), h="88", d="69")
for amps in (6, 10, 16, 20, 25, 32):
    P(f"2CDS251001R{amps:03d}5", "ABB", f"MCB S201 1P B{amps}", "Circuit breaker", "breaker_1p | 1,2",
      f"S201-B{amps}", f"B{amps}, 1P, 6 kA", "B-curve", voltage="230 V AC", current=str(amps), poles="1",
      mounting="DIN rail 35 mm", w="17.5", h="88", d="69")
P("S2C-H11L", "ABB", "Auxiliary contact 1NO+1NC for S200", "Accessories",
  "contact_no | 13,14\ncontact_nc | 21,22", "S2C-H11L", "1NO+1NC", "Auxiliary contact")

# ------------------------------------------------------------------ Schneider TeSys D contactors
for size, kw in (("09", "4"), ("12", "5.5"), ("18", "7.5"), ("25", "11"), ("32", "15"), ("38", "18.5")):
    for coil, cv in (("BD", "24 V DC"), ("P7", "230 V AC")):
        P(f"LC1D{size}{coil}", "Schneider Electric", f"Contactor TeSys D {int(size)} A, coil {cv}", "Contactor",
          "coil | A1,A2\ncontactor_main3 | 1,2,3,4,5,6\ncontact_no | 13,14\ncontact_nc | 21,22",
          f"LC1D{size}{coil}", f"AC-3 {int(size)} A / {kw} kW @400 V, 1NO+1NC", "3-pole", "LADN11, LAD4BBVE",
          "690 V", str(int(size)), f"{kw} kW", "3", cv, mounting="DIN rail / screw", w="45", h="77", d="86")
P("LADN11", "Schneider Electric", "Auxiliary contact block 1NO+1NC, front", "Accessories",
  "contact_no | 53,54\ncontact_nc | 61,62", "LADN11", "1NO+1NC")
P("LADN22", "Schneider Electric", "Auxiliary contact block 2NO+2NC, front", "Accessories",
  "contact_no | 53,54\ncontact_nc | 61,62\ncontact_nc | 71,72\ncontact_no | 83,84", "LADN22", "2NO+2NC")
P("LAD4BBVE", "Schneider Electric", "Suppressor module bidirectional diode 24-250 V", "Accessories", "",
  "LAD4BBVE", "coil suppressor")
for ref, rng in (("LRD08", "2.5-4"), ("LRD10", "4-6"), ("LRD12", "5.5-8"), ("LRD14", "7-10"),
                 ("LRD16", "9-13"), ("LRD21", "12-18"), ("LRD22", "16-24"), ("LRD32", "23-32")):
    P(ref, "Schneider Electric", f"Thermal overload relay {rng} A", "Overload relay",
      "overload_3p | 1,2,3,4,5,6\ncontact_nc | 95,96\ncontact_no | 97,98", ref, f"{rng} A, class 10A",
      current=rng.split("-")[1], poles="3")
for ref, rng in (("GV2ME07", "1.6-2.5"), ("GV2ME08", "2.5-4"), ("GV2ME10", "4-6.3"), ("GV2ME14", "6-10"),
                 ("GV2ME16", "9-14"), ("GV2ME20", "13-18"), ("GV2ME21", "17-23"), ("GV2ME22", "20-25"),
                 ("GV2ME32", "24-32")):
    P(ref, "Schneider Electric", f"Motor circuit breaker TeSys GV2ME {rng} A", "Motor protection",
      "motor_cb_3p | 1,2,3,4,5,6", ref, f"{rng} A thermal-magnetic", accessories="GVAE11",
      current=rng.split("-")[1], poles="3", mounting="DIN rail 35 mm", w="45", h="89", d="97")
P("GVAE11", "Schneider Electric", "Auxiliary contact block 1NO+1NC for GV2", "Accessories",
  "contact_no | 13,14\ncontact_nc | 21,22", "GVAE11", "1NO+1NC")

# ------------------------------------------------------------------ Siemens SIRIUS
for ref, a, kw in (("3RT2015-1BB41", 7, 3), ("3RT2016-1BB41", 9, 4), ("3RT2017-1BB41", 12, 5.5),
                   ("3RT2018-1BB41", 16, 7.5)):
    P(ref, "Siemens", f"Contactor SIRIUS S00 {a} A / {kw} kW, 24 V DC, 1NO", "Contactor",
      "coil | A1,A2\ncontactor_main3 | 1,2,3,4,5,6\ncontact_no | 13,14", ref, f"AC-3 {a} A / {kw} kW @400 V",
      "3-pole", voltage="690 V", current=str(a), power=f"{kw} kW", poles="3", coil="24 V DC",
      mounting="DIN rail 35 mm", w="45", h="57.5", d="73")
for ref, rng in (("3RV2011-1EA10", "2.8-4"), ("3RV2011-1FA10", "3.5-5"), ("3RV2011-1GA10", "4.5-6.3"),
                 ("3RV2011-1HA10", "5.5-8"), ("3RV2011-1JA10", "7-10"), ("3RV2011-4AA10", "10-16")):
    P(ref, "Siemens", f"Motor starter protector S00 {rng} A", "Motor protection", "motor_cb_3p | 1,2,3,4,5,6",
      ref, f"{rng} A class 10", current=rng.split("-")[1], poles="3", mounting="DIN rail 35 mm")
P("6ES7214-1AG40-0XB0", "Siemens", "PLC S7-1200 CPU 1214C DC/DC/DC, 14 DI / 10 DQ / 2 AI", "PLC",
  "plc_module | L+,M\n" + "\n".join(f"plc_di | %I{i // 8}.{i % 8}" for i in range(14)) + "\n"
  + "\n".join(f"plc_do | %Q{i // 8}.{i % 8}" for i in range(10)) + "\nplc_ai | %IW64\nplc_ai | %IW66",
  "CPU 1214C", "14 DI 24 V DC, 10 DQ 24 V DC, 2 AI 0-10 V", "CPU", voltage="24 V DC",
  mounting="DIN rail 35 mm", w="110", h="100", d="75")
P("6ES7215-1AG40-0XB0", "Siemens", "PLC S7-1200 CPU 1215C DC/DC/DC, 14 DI / 10 DQ / 2 AI / 2 AQ", "PLC",
  "plc_module | L+,M\n" + "\n".join(f"plc_di | %I{i // 8}.{i % 8}" for i in range(14)) + "\n"
  + "\n".join(f"plc_do | %Q{i // 8}.{i % 8}" for i in range(10)) + "\nplc_ai | %IW64\nplc_ai | %IW66"
  + "\nplc_ao | %QW64\nplc_ao | %QW66", "CPU 1215C", "14 DI, 10 DQ, 2 AI, 2 AQ", "CPU", voltage="24 V DC",
  mounting="DIN rail 35 mm", w="130", h="100", d="75")
P("6ES7221-1BH32-0XB0", "Siemens", "S7-1200 SM 1221 digital input 16 DI 24 V DC", "PLC",
  "plc_module | L+,M\n" + "\n".join("plc_di" for _ in range(16)), "SM 1221", "16 DI", "I/O module")
P("6ES7222-1BH32-0XB0", "Siemens", "S7-1200 SM 1222 digital output 16 DQ 24 V DC", "PLC",
  "plc_module | L+,M\n" + "\n".join("plc_do" for _ in range(16)), "SM 1222", "16 DQ", "I/O module")
P("6ES7231-4HF32-0XB0", "Siemens", "S7-1200 SM 1231 analog input 8 AI", "PLC",
  "plc_module | L+,M\n" + "\n".join("plc_ai" for _ in range(8)), "SM 1231", "8 AI", "I/O module")
P("6ES7232-4HD32-0XB0", "Siemens", "S7-1200 SM 1232 analog output 4 AQ", "PLC",
  "plc_module | L+,M\n" + "\n".join("plc_ao" for _ in range(4)), "SM 1232", "4 AQ", "I/O module")

# ------------------------------------------------------------------ relays
P("40.52.9.024.0000", "Finder", "Relay 2CO 8 A, coil 24 V DC", "Relay",
  "coil | A1,A2\ncontact_co | 12,14,11\ncontact_co | 22,24,21", "40.52", "2CO 8 A 250 V AC", accessories="95.05",
  coil="24 V DC", mounting="Socket")
P("40.61.9.024.0000", "Finder", "Relay 1CO 16 A, coil 24 V DC", "Relay", "coil | A1,A2\ncontact_co | 12,14,11",
  "40.61", "1CO 16 A 250 V AC", accessories="95.05", coil="24 V DC", mounting="Socket")
P("38.51.7.024.0050", "Finder", "Slim relay interface 1CO 6 A, 24 V AC/DC", "Relay",
  "coil | A1,A2\ncontact_co | 12,14,11", "38.51", "1CO 6 A", coil="24 V AC/DC", mounting="DIN rail 35 mm", w="6.2")
P("95.05", "Finder", "Socket for 40.52 / 40.61, DIN rail", "Accessories", "", "95.05", "screw terminal socket")
P("1308332", "Phoenix Contact", "Relay module PLC-RSC-24DC/21, 1CO", "Relay", "coil | A1,A2\ncontact_co | 12,14,11",
  "PLC-RSC- 24DC/21", "1CO 6 A", coil="24 V DC", mounting="DIN rail 35 mm", w="6.2")

# ------------------------------------------------------------------ terminals (Phoenix Contact)
for ref, t, csa, w in (("3044076", "UT 2,5", "2.5", "5.2"), ("3044102", "UT 4", "4", "6.2"),
                       ("3044131", "UT 6", "6", "8.2"), ("3044160", "UT 10", "10", "10.2"),
                       ("3044199", "UT 16", "16", "12.2")):
    P(ref, "Phoenix Contact", f"Feed-through terminal block {t}, grey", "Terminal", "terminal", t,
      f"{csa} mm², 800 V", "Feed-through", csa=csa, mounting="DIN rail 35 mm", w=w)
for ref, t in (("3044089", "UT 2,5-PE"), ("3044128", "UT 4-PE"), ("3044225", "UT 6-PE")):
    P(ref, "Phoenix Contact", f"Ground terminal block {t}, green-yellow", "Terminal", "terminal", t, "PE",
      "Protective conductor")
P("3046032", "Phoenix Contact", "Fuse terminal block UT 4-HESI (5x20)", "Terminal", "terminal", "UT 4-HESI",
  "5x20 fuse, 6.3 A", "Fuse terminal")
P("1201442", "Phoenix Contact", "End clamp E/UK", "Accessories", "", "E/UK", "end clamp")
P("3047028", "Phoenix Contact", "End cover D-UT 2,5/10", "Accessories", "", "D-UT 2,5/10", "end cover")

# ------------------------------------------------------------------ power supplies
for ref, a in (("2904600", 5), ("2904601", 10), ("2904602", 20)):
    P(ref, "Phoenix Contact", f"Power supply QUINT4-PS/1AC/24DC/{a}", "Power supply", "psu | L,N,+,-",
      f"QUINT4-PS/1AC/24DC/{a}", f"230 V AC / 24 V DC {a} A", voltage="24 V DC", current=str(a),
      mounting="DIN rail 35 mm")

# ------------------------------------------------------------------ control & signalling (Schneider Harmony XB4)
P("XB4BA31", "Schneider Electric", "Push-button Ø22 green, spring return, 1NO", "Push button / switch",
  "pb_no | 13,14", "XB4BA31", "1NO", "Push button")
P("XB4BA42", "Schneider Electric", "Push-button Ø22 red, spring return, 1NC", "Push button / switch",
  "pb_nc | 11,12", "XB4BA42", "1NC", "Push button")
P("XB4BS8442", "Schneider Electric", "Emergency stop Ø40 turn to release, 1NC", "Push button / switch",
  "estop | 11,12", "XB4BS8442", "1NC", "Emergency stop")
P("XB4BD21", "Schneider Electric", "Selector switch 2 positions stay put, 1NO", "Push button / switch",
  "selector | 13,14", "XB4BD21", "1NO", "Selector")
P("XB4BD33", "Schneider Electric", "Selector switch 3 positions (HAND-0-AUTO), 2NO", "Push button / switch",
  "selector | 13,14\ncontact_no | 23,24", "XB4BD33", "2NO", "Selector")
for ref, col in (("XB4BVB1", "white"), ("XB4BVB3", "green"), ("XB4BVB4", "red"), ("XB4BVB5", "yellow"),
                 ("XB4BVB6", "blue")):
    P(ref, "Schneider Electric", f"Pilot light Ø22 {col}, LED 24 V AC/DC", "Indicator light", "lamp | X1,X2",
      ref, f"{col}, 24 V LED", voltage="24 V")

# ------------------------------------------------------------------ marine DC (Victron Energy)
P("BAM030712000", "Victron Energy", "Battery monitor BMV-712 Smart (incl. 500 A shunt)", "Measuring / monitoring",
  "shunt | 1,2", "BMV-712 Smart", "500 A / 50 mV, Bluetooth")
P("SHU050150050", "Victron Energy", "SmartShunt 500 A / 50 mV", "Measuring / monitoring", "shunt | 1,2",
  "SmartShunt 500A", "500 A, Bluetooth, VE.Direct")
P("PMP242305010", "Victron Energy", "MultiPlus-II 24/3000/70-32 inverter/charger", "Converter / inverter",
  "inverter | +,-,L,N", "MultiPlus-II 24/3000/70-32", "3000 VA, 70 A charger", voltage="24 V DC / 230 V AC",
  power="3000 VA")
P("QUA245020010", "Victron Energy", "Quattro 24/5000/120-100/100 inverter/charger", "Converter / inverter",
  "inverter | +,-,L,N", "Quattro 24/5000/120-100/100", "5000 VA, 120 A charger, 2 AC inputs",
  voltage="24 V DC / 230 V AC", power="5000 VA")
P("BPP900450100", "Victron Energy", "Cerbo GX system monitoring", "Network / bus", "nmea2000 | N2K", "Cerbo GX",
  "VE.Can / NMEA 2000, Ethernet")
P("LYN060102000", "Victron Energy", "Lynx Distributor DC busbar with 4 fuses", "Busbar / distribution",
  "blackbox | 1,2,3,4", "Lynx Distributor", "1000 A busbar, 4× MEGA fuse")
P("ORI241240021", "Victron Energy", "Orion-Tr 24/12-30 A DC-DC converter, isolated", "Converter / inverter",
  "dcdc | +IN,-IN,+OUT,-OUT", "Orion-Tr 24/12-30", "24 V → 12 V 30 A")
for ah in (100, 200, 300):
    P(f"GEN-LFP-24-{ah}", "Generic", f"Lithium battery LiFePO4 25.6 V {ah} Ah with BMS", "Battery",
      "battery | +,-", f"LiFePO4 25.6V/{ah}Ah", f"25.6 V {ah} Ah LiFePO4", voltage="25.6 V")
P("GEN-AGM-12-220", "Generic", "AGM battery 12 V 220 Ah (start/house)", "Battery", "battery | +,-", "AGM 12V 220Ah",
  "12 V 220 Ah AGM", voltage="12 V")

# ------------------------------------------------------------------ battery switches / DC protection (generic)
for a in (100, 300, 500):
    P(f"GEN-BSW-{a}", "Generic", f"Battery isolator switch ON/OFF {a} A", "Battery switch / isolator",
      "battery_switch | 1,2", f"Battery switch {a}A", f"{a} A continuous, 48 V DC", current=str(a))
for a in (50, 100, 150, 200, 250, 300, 400):
    P(f"GEN-FUSE-T-{a}", "Generic", f"Class T fuse {a} A with holder", "Fuse", "fuse | 1,2", f"Class T {a}A",
      f"{a} A, 160 V DC, 20 kA", current=str(a))
    P(f"GEN-FUSE-MEGA-{a}", "Generic", f"MEGA fuse {a} A 58 V", "Fuse", "fuse | 1,2", f"MEGA {a}A",
      f"{a} A, 58 V DC", current=str(a))
for a in (2, 4, 6, 10, 16):
    P(f"GEN-FUSE-5x20-{a}", "Generic", f"Glass fuse 5×20 mm {a} A slow", "Fuse", "fuse | 1,2", f"5x20 T{a}A",
      f"T{a} A 250 V", current=str(a))
P("GEN-GALV-ISO-63", "Generic", "Galvanic isolator 63 A", "Surge protection", "galv_iso | 1,2", "Galvanic isolator",
  "63 A, fail-safe")
P("GEN-SHORE-63", "Generic", "Shore power inlet 63 A 230 V IP67 stainless", "Socket / connector",
  "shore_inlet | L,N,PE", "Shore inlet 63A", "63 A 230 V, IP67")
for kva in (3.5, 7, 16):
    P(f"GEN-ISOTR-{kva}", "Generic", f"Isolation transformer {kva} kVA 230/230 V", "Transformer", "transformer",
      f"Isolation transformer {kva}kVA", f"{kva} kVA", power=f"{kva} kVA")

# ------------------------------------------------------------------ motors / pumps / lights (generic)
for kw in (0.37, 0.55, 0.75, 1.1, 1.5, 2.2, 3, 4, 5.5, 7.5):
    P(f"GEN-MOT-{kw}", "Generic", f"Three-phase motor IE3 {kw} kW 400 V 50 Hz", "Motor", "motor_3ph | U,V,W",
      f"Motor {kw} kW", f"{kw} kW, 400 V Δ/Y", power=f"{kw} kW")
for gph, a in ((2000, 5), (3700, 9)):
    P(f"GEN-BILGE-{gph}", "Generic", f"Submersible bilge pump {gph} GPH 24 V", "Pump", "pump_dc | +,-",
      f"Bilge pump {gph} GPH", f"{gph} GPH, 24 V, {a} A", voltage="24 V DC", current=str(a))
P("GEN-FW-PUMP-24", "Generic", "Fresh water pressure pump 24 V", "Pump", "pump_dc | +,-", "FW pump", "24 V, 10 A",
  voltage="24 V DC", current="10")
for s in ("masthead", "port", "starboard", "stern", "anchor"):
    P(f"GEN-NAV-{s.upper()}", "Generic", f"LED navigation light {s} 2 nm, COLREG", "Lighting", "nav_light | +,-",
      f"Nav light {s}", "12-24 V DC LED, 2 nm")
P("GEN-LIGHT-DL24", "Generic", "LED downlight 24 V 3 W", "Lighting", "light | +,-", "Downlight", "24 V 3 W")
P("GEN-FLOAT-24", "Generic", "Float switch for bilge, 24 V", "Sensor", "float_switch | 1,2", "Float switch",
  "NO, 24 V DC")
P("GEN-PT100", "Generic", "Temperature sensor PT100 class A, M8 thread", "Sensor", "temp_sensor | 1,2", "PT100",
  "-50…+200 °C")
P("GEN-PS-OIL", "Generic", "Oil pressure switch", "Sensor", "pressure_switch | 1,2", "Pressure switch", "0.5 bar NC")

# ------------------------------------------------------------------ cables (generic marine, IEC 60092 / ISO 13297)
for n, a in ((2, 0.75), (2, 1.5), (2, 2.5), (2, 4), (2, 6), (2, 10), (3, 1.5), (3, 2.5), (3, 4), (4, 1.5),
             (7, 1.0), (12, 1.0), (19, 1.0)):
    P(f"CBL-TIN-{n}X{a}", "Generic", f"Marine tinned Cu cable {n}×{a} mm², halogen-free", "Cable", "",
      f"Tinned Cu marine {n}×{a}", f"{n}×{a} mm², 0.6/1 kV, LSZH, IEC 60092-350", cores=str(n), csa=str(a), unit="m",
      cert="DNV / ABS / LR (check)")
for a in (16, 25, 35, 50, 70, 95, 120):
    P(f"CBL-BAT-1X{a}", "Generic", f"Tinned Cu battery cable 1×{a} mm², 105 °C", "Cable", "",
      f"Tinned Cu battery 1×{a}", f"1×{a} mm², tinned, fine stranded", cores="1", csa=str(a), unit="m")
for spec in ("3G2.5", "3G6", "3G16", "5G4", "5G10"):
    n, a = spec.split("G")
    P(f"CBL-H07RNF-{spec}", "Generic", f"Rubber cable H07RN-F {spec}", "Cable", "", f"H07RN-F {spec}",
      f"{n}×{a} mm² 450/750 V", cores=n, csa=a, unit="m")
P("CBL-N2K-MICRO", "Generic", "NMEA 2000 micro cable (drop)", "Cable", "", "NMEA 2000 micro", "DeviceNet thin",
  cores="5", csa="0.35", unit="m")
P("CBL-N2K-MID", "Generic", "NMEA 2000 mid cable (backbone)", "Cable", "", "NMEA 2000 mid", "DeviceNet mid",
  cores="5", csa="0.75", unit="m")
P("CBL-CAT6-SFTP", "Generic", "Cat6 S/FTP marine LSZH", "Cable", "", "Cat6 S/FTP marine", "4×2×AWG23", cores="8",
  csa="0.25", unit="m")
P("CBL-INST-2X2X0.75", "Generic", "Marine instrument cable 2×2×0.75 screened", "Cable", "",
  "Marine instrument 2×2×0.75 screened", "twisted pairs, overall screen", cores="4", csa="0.75", unit="m")

# ------------------------------------------------------------------ cable glands (Lapp SKINTOP)
for size, ref in (("M16", "53112010"), ("M20", "53112020"), ("M25", "53112030"), ("M32", "53112040")):
    P(ref, "Lapp", f"Cable gland SKINTOP MS-M {size}×1.5, brass nickel-plated", "Cable gland", "",
      f"SKINTOP MS-M {size}", f"{size}×1.5, IP68", mounting="Enclosure wall")
''')

# ====================================================================================================
# MODULE secad.engine
# ====================================================================================================
_SOURCES['secad.engine'] = (False, r'''"""Engineering logic: auto tagging, contact numbering, cross references, netlist, checks."""
import copy
import re
from collections import defaultdict

from . import symbols
from .model import Device, Wire, Text, new_id, Project, rot_pt


# ======================================================================= TAGGING
def norm_tag(t):
    t = (t or "").strip()
    if t and not t.startswith("-"):
        t = "-" + t
    return t


def _tag_numbers(project, pattern, exclude=None):
    rx = re.compile(pattern)
    nums = []
    for d in project.devices:
        if exclude is not None and d.id == exclude:
            continue
        m = rx.match(d.tag or "")
        if m:
            nums.append(int(m.group(1)))
    return nums


TAG_FORMATS = [
    ("-{L}{N}", "Sequential  (-K1, -K2, -W1)"),
    ("-{P}{L}{N}", "Page + letter  (-4K1, -4W2)"),
    ("-{L}{P}.{N}", "Letter + page.number  (-K4.1, -W4.3)"),
    ("-{F}{L}{P}.{N}", "Function + letter + page.number — Sunreef EPLAN style  (-73W4.3, -73K4.1)"),
    ("-{F}{L}{N}", "Function + letter  (-73K1, -73W12)"),
]


def tag_format(project):
    f = project.settings.get("tag_format")
    if f:
        return f
    return "-{P}{L}{N}" if project.settings.get("tagging") == "page" else "-{L}{N}"


def func_digits(func):
    d = re.sub(r"\D", "", func or "")
    return d or (func or "")


def format_tag(project, fmt, letter, page_id, n="{N}", func=None):
    pg = project.page(page_id) if page_id else None
    f = func if func is not None else (pg.func if pg else "")
    vals = {"{L}": letter, "{P}": project.page_label(page_id) if pg else "1",
            "{F}": func_digits(f), "{FUNC}": f, "{LOC}": pg.loc if pg else "", "{N}": str(n)}
    out = fmt
    for k, v in vals.items():
        out = out.replace(k, v)
    return out


def next_tag(project, prefix, page_id, exclude=None, fmt=None):
    """Next free tag using the project tag format. Tokens: {L} identifying letter, {N} counter,
    {P} page number, {F} digits of the function (=E73 -> 73), {FUNC} function, {LOC} location."""
    if not prefix:
        return ""
    fmt = fmt or tag_format(project)
    if "{N}" not in fmt:
        fmt += "{N}"
    page_id = page_id or (project.pages[0].id if project.pages else "")
    templ = format_tag(project, fmt, prefix, page_id)
    pre, post = templ.split("{N}", 1)
    nums = _tag_numbers(project, rf"^{re.escape(pre)}(\d+){re.escape(post)}$", exclude)
    return f"{pre}{(max(nums) + 1) if nums else 1}{post}"


def next_cable_tag(project, page_id=None):
    fmt = tag_format(project)
    if "{N}" not in fmt:
        fmt += "{N}"
    if not page_id and any(t in fmt for t in ("{P}", "{F}", "{FUNC}", "{LOC}")):
        fmt = "-{L}{N}"
    templ = format_tag(project, fmt, "W", page_id) if page_id else fmt.replace("{L}", "W")
    pre, post = templ.split("{N}", 1)
    rx = re.compile(rf"^{re.escape(pre)}(\d+){re.escape(post)}$")
    nums = [int(m.group(1)) for c in project.cables if (m := rx.match(c["tag"]))]
    return f"{pre}{(max(nums) + 1) if nums else 1}{post}"


def rename_device(project, dev, new_tag):
    """Rename a device and all its functions (contacts, PLC channels) that share the old tag."""
    new_tag = norm_tag(new_tag)
    old_tag, old_full = dev.tag, project.full_tag(dev)
    if new_tag == old_tag:
        return
    dev.tag = new_tag
    if dev.sym.role == "main":
        for o in project.devices:
            if o.id != dev.id and o.tag == old_tag and project.full_tag(o) == old_full and \
                    o.sym.role in ("aux", "channel"):
                o.tag = new_tag
        if project.settings.get("last_coil") == old_tag:
            project.settings["last_coil"] = new_tag
    else:
        on_tag_changed(project, dev)


def main_tags_with_contacts(project):
    return sorted({d.tag for d in project.devices if d.sym.has_contacts and d.tag},
                  key=_natural)


def _natural(s):
    return [int(t) if t.isdigit() else t for t in re.split(r"(\d+)", s or "")]


def _contact_ordinal(label):
    m = re.match(r"^(\d+)\d$", label or "")
    return int(m.group(1)) if m else 0


def assign_contact_numbers(project, dev):
    """IEC contact numbering: 1st contact 13-14 / 11-12, 2nd 23-24 / 21-22 ..."""
    sym = dev.sym
    if dev.props.get("_fixed_conn"):
        return
    if sym.role != "aux" or sym.aux_kind == "MAIN":
        dev.conn = [p[3] for p in sym.pins]
        return
    used = set()
    for d in project.devices:
        if d.id != dev.id and d.sym.role == "aux" and d.tag == dev.tag and project.full_tag(d) == project.full_tag(dev):
            for lbl in d.conn:
                used.add(_contact_ordinal(lbl))
    n = 1
    while n in used:
        n += 1
    if sym.aux_kind == "NO":
        dev.conn = [f"{n}3", f"{n}4"]
    elif sym.aux_kind == "NC":
        dev.conn = [f"{n}1", f"{n}2"]
    elif sym.aux_kind == "CO":
        dev.conn = [f"{n}2", f"{n}4", f"{n}1"]


def _next_terminal(project, strip, exclude=None):
    nums = []
    for d in project.devices:
        if d.sym.role == "terminal" and d.tag == strip and d.id != exclude:
            try:
                nums.append(int(d.props.get("Terminal", "0")))
            except ValueError:
                pass
    return str(max(nums) + 1 if nums else 1)


def _next_address(project, tag, kind, exclude=None):
    n = sum(1 for d in project.devices
            if d.sym.role == "channel" and d.tag == tag and d.sym.aux_kind == kind and d.id != exclude)
    if kind == "DI":
        return f"%I{n // 8}.{n % 8}"
    if kind == "DO":
        return f"%Q{n // 8}.{n % 8}"
    if kind == "AI":
        return f"%IW{n * 2}"
    return f"%QW{n * 2}"


def create_device(project, symkey, page_id, x, y, rot=0, add=True, tag=None, conn=None, part=None, props=None):
    """Create a symbol instance. tag/conn/part/props are presets (e.g. from a part's function template)."""
    sym = symbols.get(symkey)
    dev = Device(symbol=symkey, page=page_id, x=x, y=y, rot=rot,
                 props=copy.deepcopy(sym.props), conn=[p[3] for p in sym.pins])
    if props:
        dev.props.update(copy.deepcopy(props))
    sym = dev.sym
    s = project.settings
    if symkey == "custom_box":
        dev.conn = []
    if tag:
        dev.tag = norm_tag(tag)
    if sym.role == "main":
        if not tag:
            dev.tag = next_tag(project, sym.prefix, page_id or (project.pages[0].id if project.pages else ""))
    elif sym.role == "aux":
        if not tag:
            dev.tag = s.get("last_coil") or next_tag(project, "K", page_id)
        if conn:
            dev.conn = _order_conn(sym, conn)
            dev.props["_fixed_conn"] = "1"
        else:
            assign_contact_numbers(project, dev)
    elif sym.role == "terminal":
        if not tag:
            dev.tag = s.get("last_strip") or "-X1"
        dev.props["Terminal"] = _next_terminal(project, dev.tag)
    elif sym.role == "channel":
        if not tag:
            dev.tag = s.get("last_plc") or "-A1"
        if conn and conn[0].startswith("%"):
            dev.props["Address"] = conn[0]
        else:
            dev.props["Address"] = _next_address(project, dev.tag, sym.aux_kind)
    if conn and sym.role in ("main",) and len(conn) == len(sym.pins):
        dev.conn = list(conn)
    if part:
        dev.part_no = part.get("part_no", "")
        dev.manufacturer = part.get("manufacturer", "")
        if sym.role == "main" and not dev.description:
            dev.description = part.get("description", "")
        if part.get("rating") and sym.show_prop and sym.role == "main":
            dev.props[sym.show_prop] = part["rating"].split(",")[0]
    if add:
        project.devices.append(dev)
        remember_last(project, dev)
    return dev


def _order_conn(sym, conn):
    """Map designations onto the symbol's pins. Changeover contacts accept 11,12,14 in any order."""
    if sym.aux_kind == "CO" and len(conn) == 3:
        by_end = {c[-1]: c for c in conn}
        if all(k in by_end for k in "124"):
            return [by_end["2"], by_end["4"], by_end["1"]]
    if len(conn) >= len(sym.pins):
        return list(conn[:len(sym.pins)])
    return list(conn) + [p[3] for p in sym.pins[len(conn):]]


def functions_from_part(rec):
    """[(symbol_key, conn)] from a parts-DB record; unknown symbols are skipped."""
    from .partsdb import parse_template
    out = []
    for k, conn in parse_template((rec or {}).get("function_template", "")):
        if k in symbols.LIB:
            out.append((k, conn))
    return out


def remember_last(project, dev):
    sym = dev.sym
    if dev.symbol in ("coil", "coil_timer") and dev.tag:
        project.settings["last_coil"] = dev.tag
    elif sym.role == "terminal" and dev.tag:
        project.settings["last_strip"] = dev.tag
    elif (sym.role == "channel" or dev.symbol == "plc_module") and dev.tag:
        project.settings["last_plc"] = dev.tag


def on_tag_changed(project, dev):
    """Re-number dependent attributes after a manual tag change."""
    dev.tag = norm_tag(dev.tag)
    sym = dev.sym
    if sym.role == "aux":
        assign_contact_numbers(project, dev)
    elif sym.role == "terminal":
        dev.props["Terminal"] = _next_terminal(project, dev.tag, exclude=dev.id)
    elif sym.role == "channel":
        dev.props["Address"] = _next_address(project, dev.tag, sym.aux_kind, exclude=dev.id)
    remember_last(project, dev)


def renumber_all(project):
    """Re-tag every main device in reading order (page, column, top-down)."""
    order = sorted(project.devices, key=lambda d: (project.page_no(d.page) or 9999, project.column_of(d.x), d.y, d.x))
    mains = [d for d in order if d.sym.role == "main" and d.sym.prefix]
    old = {d.id: d.tag for d in mains}
    for d in mains:
        d.tag = "__tmp__" + d.id
    tag_map = {}
    for d in mains:
        d.tag = next_tag(project, d.sym.prefix, d.page)
        if d.sym.has_contacts and old[d.id]:
            tag_map.setdefault(old[d.id], d.tag)
    for d in project.devices:
        if d.sym.role == "aux" and d.tag in tag_map:
            d.tag = tag_map[d.tag]
    if project.settings.get("last_coil") in tag_map:
        project.settings["last_coil"] = tag_map[project.settings["last_coil"]]
    return {d.id: (old[d.id], d.tag) for d in mains}


# ======================================================================= CROSS REFERENCES
def xref(project):
    """full tag -> {"main": dev|None, "aux": [devs]}"""
    out = defaultdict(lambda: {"main": None, "aux": []})
    for d in project.devices:
        if not d.tag or not d.page:
            continue
        r = d.sym.role
        if r == "main" and d.sym.has_contacts:
            out[project.full_tag(d)]["main"] = d
        elif r == "aux":
            out[project.full_tag(d)]["aux"].append(d)
    return out


def xref_text_for(project, dev, xr):
    """Lines of cross-reference text shown next to a symbol."""
    sym = dev.sym
    ft = project.full_tag(dev)
    if sym.role == "main" and sym.has_contacts:
        lines = []
        for a in sorted(xr[ft]["aux"], key=lambda d: (project.page_no(d.page), d.x)):
            kind = a.sym.aux_kind
            mark = {"NO": "⊢", "NC": "⊣", "CO": "⇄", "MAIN": "≡"}.get(kind, "")
            pins = "-".join(a.conn[:2]) if kind != "CO" else "/".join(a.conn)
            lines.append(f"{mark} {pins}  /{project.location(a)}")
        return lines
    if sym.role == "aux":
        m = xr[ft]["main"]
        return [f"/{project.location(m)}"] if m else ["(no coil)"]
    return []


# ======================================================================= NETLIST
class Netlist:
    def __init__(self, project):
        self.p = project
        self.parent = {}
        self._build()

    def _find(self, a):
        self.parent.setdefault(a, a)
        while self.parent[a] != a:
            self.parent[a] = self.parent[self.parent[a]]
            a = self.parent[a]
        return a

    def _union(self, a, b):
        ra, rb = self._find(a), self._find(b)
        if ra != rb:
            self.parent[ra] = rb

    @staticmethod
    def _xy(page, x, y):
        return ("xy", page, round(x * 2), round(y * 2))

    def _build(self):
        p = self.p
        for d in p.devices:
            if not d.page:
                continue
            for pid, x, y in p.pins_abs(d):
                node = ("p", d.id, pid)
                self._find(node)
                self._union(node, self._xy(d.page, x, y))
                if d.sym.role == "link":
                    self._union(node, ("pot", d.props.get("Potential", "").strip().upper()))
        paths = {w.id: p.wire_path(w) for w in p.wires}
        by_page = defaultdict(list)
        for w in p.wires:
            by_page[w.page].append(w)
        for w in p.wires:
            wn = ("w", w.id)
            path = paths[w.id]
            for end, pt in ((w.a, path[0]), (w.b, path[-1])):
                if "dev" in end:
                    self._union(wn, ("p", end["dev"], end["pin"]))
                self._union(wn, self._xy(w.page, *pt))
                if "dev" not in end:
                    for o in by_page[w.page]:
                        if o.id != w.id and _on_path(pt, paths[o.id]):
                            self._union(wn, ("w", o.id))
        self._name_nets()

    def _name_nets(self):
        p = self.p
        groups = defaultdict(lambda: {"pins": [], "wires": [], "pots": set()})
        for node in list(self.parent):
            r = self._find(node)
            if node[0] == "p":
                groups[r]["pins"].append((node[1], node[2]))
            elif node[0] == "w":
                groups[r]["wires"].append(node[1])
            elif node[0] == "pot" and node[1]:
                groups[r]["pots"].add(node[1])
        nets = {}
        for r, g in groups.items():
            if not g["pins"] and not g["wires"]:
                continue
            if len(g["pins"]) < 2 and not g["wires"]:
                continue
            nets[r] = g

        def sort_key(item):
            g = item[1]
            best = (9999, 9999, 9999)
            for did, pid in g["pins"]:
                d = p.device(did)
                if d:
                    x, y = p.pin_pos(d, pid)
                    best = min(best, (p.page_no(d.page), p.column_of(x), y))
            for wid in g["wires"]:
                w = p.wire(wid)
                if w:
                    x, y = p.end_pos(w.a)
                    best = min(best, (p.page_no(w.page), p.column_of(x), y))
            return best

        counters = defaultdict(int)
        self.nets = {}
        for r, g in sorted(nets.items(), key=sort_key):
            manual = next((p.wire(w).number for w in g["wires"] if p.wire(w) and p.wire(w).number), "")
            if manual:
                name = manual
            elif g["pots"]:
                name = sorted(g["pots"])[0]
            else:
                pg = sort_key((r, g))[0]
                counters[pg] += 1
                name = f"{pg}{counters[pg]:02d}"
            g["name"] = name
            self.nets[r] = g

    def net_of_pin(self, did, pid):
        r = self._find(("p", did, pid))
        return self.nets.get(r)

    def net_of_wire(self, wid):
        r = self._find(("w", wid))
        return self.nets.get(r)

    def connected_pins(self, did, pid):
        n = self.net_of_pin(did, pid)
        if not n:
            return []
        return [x for x in n["pins"] if x != (did, pid)]


def _on_path(pt, path, tol=0.3):
    x, y = pt
    for (x1, y1), (x2, y2) in zip(path, path[1:]):
        if abs(x1 - x2) < 1e-6 and abs(x - x1) < tol and min(y1, y2) - tol <= y <= max(y1, y2) + tol:
            return True
        if abs(y1 - y2) < 1e-6 and abs(y - y1) < tol and min(x1, x2) - tol <= x <= max(x1, x2) + tol:
            return True
    return False


def on_path(pt, path, tol=0.3):
    return _on_path(pt, path, tol)


# ======================================================================= CHECKS
def run_checks(project):
    """Return list of (severity, message, device_id|None, page_id|None). severity: error|warning|info"""
    out = []
    p = project
    nl = Netlist(p)
    seen = defaultdict(list)
    for d in p.devices:
        if d.sym.role == "main" and d.tag:
            seen[p.full_tag(d)].append(d)
    for ft, ds in seen.items():
        if len(ds) > 1:
            for d in ds:
                out.append(("error", f"Duplicate device tag {ft} ({d.sym.name}) at /{p.location(d)}", d.id, d.page))
    xr = xref(p)
    for ft, v in xr.items():
        if v["aux"] and v["main"] is None:
            for a in v["aux"]:
                out.append(("warning", f"Contact {ft} has no coil/main device", a.id, a.page))
    for d in p.devices:
        if d.sym.role == "main" and not d.tag:
            out.append(("warning", f"{d.sym.name} at /{p.location(d)} has no tag", d.id, d.page))
    # terminals and PLC addresses
    term = defaultdict(list)
    addr = defaultdict(list)
    for d in p.devices:
        if d.sym.role == "terminal":
            term[(p.full_tag(d), d.props.get("Terminal", ""))].append(d)
        if d.sym.role == "channel" and d.props.get("Address"):
            addr[(d.tag, d.props["Address"])].append(d)
    for (strip, n), ds in term.items():
        if len(ds) > 1:
            for d in ds:
                out.append(("error", f"Duplicate terminal {strip}:{n}", d.id, d.page))
    for (tag, a), ds in addr.items():
        if len(ds) > 1:
            for d in ds:
                out.append(("error", f"Duplicate PLC address {tag} {a}", d.id, d.page))
    # unconnected pins
    unpl = defaultdict(int)
    for d in p.devices:
        if not d.page:
            unpl[p.full_tag(d)] += 1
    for ft, n in unpl.items():
        out.append(("info", f"{ft}: {n} unplaced function(s) — drag from the Device navigator", None, None))
    for d in p.devices:
        if d.sym.role == "link" or not d.page:
            continue
        for pid, _, _, _ in d.sym.pins:
            if not nl.connected_pins(d.id, pid) and not (nl.net_of_pin(d.id, pid) or {}).get("wires"):
                out.append(("info", f"{p.full_tag(d) or d.sym.name}:{p.pin_label(d, pid)} not connected "
                                     f"(/{p.location(d)})", d.id, d.page))
    for d in p.devices:
        if d.sym.bom and d.sym.role in ("main", "terminal") and not d.part_no:
            out.append(("info", f"{p.full_tag(d)} has no part number", d.id, d.page))
    tags = {c["tag"] for c in p.cables}
    for w in p.wires:
        if w.cable and w.cable not in tags:
            out.append(("warning", f"Wire uses undefined cable {w.cable}", None, w.page))
    from .model import cable_check
    from .reports import cable_auto_breaker
    for c in p.cables:
        cc = dict(c)
        if not cc.get("breaker"):
            cc["breaker"] = cable_auto_breaker(p, c) or ""
        for m in cable_check(cc):
            out.append(("warning", f"Cable {c['tag']}: {m}", None, None))
    # breaker rating vs. protected cable is covered above; PLC module / channel consistency
    mods = {d.tag for d in p.devices if d.symbol == "plc_module"}
    for d in p.devices:
        if d.sym.role == "channel" and d.tag and d.tag not in mods:
            out.append(("warning", f"PLC channel {p.full_tag(d)} {d.props.get('Address', '')} has no PLC module "
                                   f"with tag {d.tag}", d.id, d.page))
    order = {"error": 0, "warning": 1, "info": 2}
    out.sort(key=lambda r: order[r[0]])
    return out


# ======================================================================= CLIPBOARD
def copy_selection(project, dev_ids, wire_ids, text_ids):
    devs = [copy.deepcopy(project.device(i)) for i in dev_ids if project.device(i)]
    ids = {d.id for d in devs}
    wires = []
    for i in wire_ids:
        w = project.wire(i)
        if w is None:
            continue
        w = copy.deepcopy(w)
        for end in (w.a, w.b):
            if "dev" in end and end["dev"] not in ids:
                d = project.device(end["dev"])
                x, y = project.pin_pos(d, end["pin"]) if d else (0, 0)
                end.clear()
                end.update(x=x, y=y)
        wires.append(w)
    texts = [copy.deepcopy(project.text(i)) for i in text_ids if project.text(i)]
    from dataclasses import asdict
    return {"devices": [asdict(d) for d in devs], "wires": [asdict(w) for w in wires],
            "texts": [asdict(t) for t in texts]}


def paste(project, data, page_id, dx, dy):
    """Insert copied/macro content; main devices get new tags and their contacts follow them."""
    idmap = {}
    new_ids = []
    tag_map = {}
    devs = [Device(**{k: v for k, v in copy.deepcopy(dd).items() if k in Device.__dataclass_fields__})
            for dd in data.get("devices", [])]
    # pass 1: main devices -> new tags
    for d in devs:
        old = d.id
        d.id = new_id()
        idmap[old] = d.id
        d.page = page_id
        d.x += dx
        d.y += dy
        if d.sym.role == "main":
            old_tag = d.tag
            project.devices.append(d)
            d.tag = next_tag(project, d.sym.prefix, page_id, exclude=d.id) if d.sym.prefix else d.tag
            if old_tag:
                tag_map.setdefault(old_tag, d.tag)
            remember_last(project, d)
            new_ids.append(d.id)
    # pass 2: contacts / terminals / channels / potentials
    for d in devs:
        if d.sym.role == "main":
            continue
        if d.sym.role in ("aux", "channel") and d.tag in tag_map:
            d.tag = tag_map[d.tag]
        project.devices.append(d)
        if d.sym.role in ("aux", "terminal", "channel"):
            on_tag_changed(project, d)
        new_ids.append(d.id)
    for wd in data.get("wires", []):
        w = Wire(**copy.deepcopy(wd))
        w.id = new_id()
        w.page = page_id
        w.number = ""
        for end in (w.a, w.b):
            if "dev" in end:
                end["dev"] = idmap.get(end["dev"], end["dev"])
            else:
                end["x"] += dx
                end["y"] += dy
        w.pts = [[x + dx, y + dy] for x, y in w.pts]
        project.wires.append(w)
        new_ids.append(w.id)
    for td in data.get("texts", []):
        t = Text(**copy.deepcopy(td))
        t.id = new_id()
        t.page = page_id
        t.x += dx
        t.y += dy
        project.texts.append(t)
        new_ids.append(t.id)
    return new_ids


def checks_by_device(project, results=None):
    """{device_id: (worst_severity, [messages])} for live markers on the drawing."""
    res = results if results is not None else run_checks(project)
    order = {"error": 0, "warning": 1, "info": 2}
    out = {}
    for sev, msg, did, pid in res:
        if not did:
            continue
        cur = out.get(did)
        if cur is None:
            out[did] = (sev, [msg])
        else:
            cur[1].append(msg)
            if order[sev] < order[cur[0]]:
                out[did] = (sev, cur[1])
    return out


def unconnected_pins(project, page_id, nl=None):
    nl = nl or Netlist(project)
    out = []
    for d in project.devices:
        if d.page != page_id or d.sym.role == "link":
            continue
        for pid, x, y in project.pins_abs(d):
            n = nl.net_of_pin(d.id, pid)
            if not n or (len(n["pins"]) < 2 and not n["wires"]):
                out.append((x, y))
    return out


# ======================================================================= SMART WIRING
def _body_rect(project, d, margin=0.0):
    x0, y0, x1, y1 = symbols.body_bounds(d.sym)
    pts = [rot_pt(x0, y0, d.rot), rot_pt(x1, y1, d.rot)]
    xs = [d.x + p[0] for p in pts]
    ys = [d.y + p[1] for p in pts]
    return min(xs) - margin, min(ys) - margin, max(xs) + margin, max(ys) + margin


def _seg_hits_rect(a, b, r):
    (x1, y1), (x2, y2) = a, b
    rx0, ry0, rx1, ry1 = r
    if abs(x1 - x2) < 1e-6:
        return rx0 < x1 < rx1 and max(min(y1, y2), ry0) < min(max(y1, y2), ry1)
    if abs(y1 - y2) < 1e-6:
        return ry0 < y1 < ry1 and max(min(x1, x2), rx0) < min(max(x1, x2), rx1)
    return False


def _pin_dir(d, pid):
    dx, dy = symbols.pin_direction(d.sym, pid)
    return rot_pt(dx, dy, d.rot)


def _pin_connected(project, d, pid, pos):
    for w in project.wires:
        if w.page == d.page and any(e.get("dev") == d.id and e.get("pin") == pid for e in (w.a, w.b)):
            return True
        if w.page == d.page:
            for e in (w.a, w.b):
                if "dev" not in e and abs(e["x"] - pos[0]) < 0.3 and abs(e["y"] - pos[1]) < 0.3:
                    return True
    for o in project.devices:
        if o.id != d.id and o.page == d.page:
            for opid, x, y in project.pins_abs(o):
                if abs(x - pos[0]) < 0.3 and abs(y - pos[1]) < 0.3:
                    return True
    return False


def autoconnect(project, dev_ids, max_dist=150.0):
    """EPLAN-style autoconnect: free pins that face each other in a straight line (or face a wire
    segment) get connected automatically. Returns list of new wires."""
    new = []
    ids = set(dev_ids)
    for did in dev_ids:
        d = project.device(did)
        if d is None or not d.page:
            continue
        others = [o for o in project.devices if o.page == d.page and o.id != d.id]
        bodies = [(o.id, _body_rect(project, o, -0.2)) for o in project.devices if o.page == d.page]
        for pid, px, py in project.pins_abs(d):
            if _pin_connected(project, d, pid, (px, py)):
                continue
            dx, dy = _pin_dir(d, pid)
            best = None
            # facing pins
            for o in others:
                for opid, ox, oy in project.pins_abs(o):
                    if dx == 0 and abs(ox - px) < 0.01 and (oy - py) * dy > 0:
                        dist = abs(oy - py)
                    elif dy == 0 and abs(oy - py) < 0.01 and (ox - px) * dx > 0:
                        dist = abs(ox - px)
                    else:
                        continue
                    if dist > max_dist:
                        continue
                    odx, ody = _pin_dir(o, opid)
                    if (odx, ody) != (-dx, -dy):
                        continue
                    if _pin_connected(project, o, opid, (ox, oy)) and o.id not in ids:
                        continue
                    if best is None or dist < best[0]:
                        best = (dist, {"dev": o.id, "pin": opid}, (ox, oy), o.id)
            # facing wire segments (e.g. a supply rail)
            for w in project.wires:
                if w.page != d.page:
                    continue
                path = project.wire_path(w)
                for (x1, y1), (x2, y2) in zip(path, path[1:]):
                    if dx == 0 and abs(y1 - y2) < 1e-6 and min(x1, x2) - 1e-6 <= px <= max(x1, x2) + 1e-6 \
                            and (y1 - py) * dy > 0:
                        dist, pt = abs(y1 - py), (px, y1)
                    elif dy == 0 and abs(x1 - x2) < 1e-6 and min(y1, y2) - 1e-6 <= py <= max(y1, y2) + 1e-6 \
                            and (x1 - px) * dx > 0:
                        dist, pt = abs(x1 - px), (x1, py)
                    else:
                        continue
                    if dist <= max_dist and (best is None or dist < best[0]):
                        best = (dist, {"x": pt[0], "y": pt[1]}, pt, None)
            if best is None:
                continue
            _, end, pos, oid = best
            blocked = any(_seg_hits_rect((px, py), pos, r) for bid, r in bodies if bid not in (d.id, oid))
            if blocked:
                continue
            w = Wire(page=d.page, a={"dev": d.id, "pin": pid}, b=end)
            project.wires.append(w)
            new.append(w)
    return new


def route_points(project, page_id, start, pts, end, ignore=()):
    """Choose, for every non-aligned step, the elbow (vertical- or horizontal-first) that crosses fewer
    device bodies. Returns explicit waypoints."""
    bodies = [_body_rect(project, o, -0.2) for o in project.devices if o.page == page_id and o.id not in ignore]

    def cost(a, b):
        return sum(1 for r in bodies if _seg_hits_rect(a, b, r))

    raw = [tuple(start)] + [tuple(p) for p in pts] + [tuple(end)]
    out = []
    for a, b in zip(raw, raw[1:]):
        if abs(a[0] - b[0]) > 1e-6 and abs(a[1] - b[1]) > 1e-6:
            v = (a[0], b[1])
            h = (b[0], a[1])
            cv = cost(a, v) + cost(v, b)
            ch = cost(a, h) + cost(h, b)
            out.append(list(v if cv <= ch else h))
        if b != raw[-1]:
            out.append(list(b))
    return out


def update_box(project, dev, spec):
    """Change the pins of a custom device; wires on removed pins become free ends."""
    import json
    old = {pid: project.pin_pos(dev, pid) for pid, *_ in dev.sym.pins}
    dev.props["_box"] = json.dumps(spec)
    new = {p[0] for p in dev.sym.pins}
    for w in project.wires:
        for end in (w.a, w.b):
            if end.get("dev") == dev.id and end.get("pin") not in new:
                x, y = old.get(end["pin"], (dev.x, dev.y))
                end.clear()
                end.update(x=x, y=y)
''')

# ====================================================================================================
# MODULE secad.example_fancoil
# ====================================================================================================
_SOURCES['secad.example_fancoil'] = (False, r'''"""Embedded example project: =E73/4 Fancoil Port (Sunreef EPLAN page style)."""
DATA = '{\n "format": "SunreefECAD",\n "version": 1,\n "info": {\n  "name": "88U07 USA",\n  "hull": "88U07",\n  "customer": "",\n  "yacht_model": "USA",\n  "description": "",\n  "drawn_by": "Muhammad Asim",\n  "checked_by": "",\n  "approved_by": "Muhammad Asim",\n  "revision": "A",\n  "date": "2026-07-15",\n  "company": "Sunreef Yachts",\n  "discipline": "Electrical",\n  "checked_date": "",\n  "last_mod": "2026-11-26"\n },\n "settings": {\n  "tagging": "sequential",\n  "grid": 5.0,\n  "default_csa": "1.0",\n  "default_colour": "BK",\n  "last_coil": "",\n  "last_strip": "-X1",\n  "last_plc": "-A1",\n  "autoconnect": true,\n  "colour_rules": [\n   [\n    "^(PE|BOND|GND)$",\n    "GNYE",\n    ""\n   ],\n   [\n    "^N$|^AC.*N$",\n    "BU",\n    ""\n   ],\n   [\n    "^L1$|^AC.*L$|^L$",\n    "BN",\n    ""\n   ],\n   [\n    "^L2$",\n    "BK",\n    ""\n   ],\n   [\n    "^L3$",\n    "GY",\n    ""\n   ],\n   [\n    "^\\\\+(12|24|48)V",\n    "RD",\n    ""\n   ],\n   [\n    "^0V$|^-(12|24|48)V",\n    "BK",\n    ""\n   ]\n  ],\n  "structure": {\n   "=E73": "AirCondition",\n   "=E71": "Jacuzzi"\n  },\n  "tag_format": "-{F}{L}{P}.{N}",\n  "page_numbering": "function",\n  "columns_from_zero": true,\n  "wire_colour_mode": "red"\n },\n "pages": [\n  {\n   "title": "AirCon Supply",\n   "func": "E73",\n   "loc": "",\n   "kind": "schematic",\n   "number": "",\n   "id": "fab61b7206"\n  },\n  {\n   "title": "Chiller (Terminal Block)",\n   "func": "E73",\n   "loc": "",\n   "kind": "schematic",\n   "number": "",\n   "id": "68ca0a5cf9"\n  },\n  {\n   "title": "Fancoil Port",\n   "func": "E73",\n   "loc": "",\n   "kind": "schematic",\n   "number": "",\n   "id": "f3194bcc6f"\n  },\n  {\n   "title": "Fancoil Port",\n   "func": "E73",\n   "loc": "",\n   "kind": "schematic",\n   "number": "",\n   "id": "a460cb4594"\n  },\n  {\n   "title": "Jacuzzi power supply",\n   "func": "E71",\n   "loc": "",\n   "kind": "schematic",\n   "number": "",\n   "id": "90bd453295"\n  }\n ],\n "devices": [\n  {\n   "symbol": "custom_box",\n   "page": "a460cb4594",\n   "x": 90,\n   "y": 140,\n   "rot": 0,\n   "tag": "-73FCU3",\n   "func": "",\n   "loc": "",\n   "description": "MOTHERBOARD\\nFAN COIL UNIT\\nGUEST_CABIN_AFT_PORT",\n   "part_no": "ACFCOCOM001",\n   "manufacturer": "",\n   "conn": [],\n   "props": {\n    "_box": "{\\"title\\": \\"MOTHERBOARD\\\\nFAN COIL UNIT\\", \\"prefix\\": \\"A\\", \\"top\\": \\"POWER SUPPLY: PE, N, L | FAN1_CONTROL: VCC1, GND1, VSP1, FG1 | FAN2_CONTROL: VCC2, GND2, VSP2, FG2\\", \\"bottom\\": \\"FAN1_POWER: PE1, L1, N1 | FAN2_POWER: PE2, L2, N2 | VALVE1: V1, V2\\", \\"right\\": \\"\\", \\"left\\": \\"\\", \\"pitch\\": 5, \\"height\\": 0}",\n    "_show_part": "1"\n   },\n   "extra_parts": [],\n   "id": "ee84764737"\n  },\n  {\n   "symbol": "custom_box",\n   "page": "a460cb4594",\n   "x": 90,\n   "y": 195,\n   "rot": 0,\n   "tag": "-73FCU3_TB",\n   "func": "",\n   "loc": "",\n   "description": "FAN COIL JB\\nGUEST CABIN AFT PORT",\n   "part_no": "",\n   "manufacturer": "",\n   "conn": [],\n   "props": {\n    "_box": "{\\"title\\": \\"FAN COIL JB\\", \\"prefix\\": \\"X\\", \\"top\\": \\"\\", \\"bottom\\": \\"FAN1: 1=L1, 2=N1, 3=PE1 | 3 WAY VALVE: 8=V1, 9=V1 | HEATER: 12=H1, 13=H1\\", \\"left\\": \\"\\", \\"right\\": \\"\\", \\"pitch\\": 5, \\"height\\": 0}"\n   },\n   "extra_parts": [],\n   "id": "4a3cf3e9b7"\n  },\n  {\n   "symbol": "custom_box",\n   "page": "a460cb4594",\n   "x": 190,\n   "y": 95,\n   "rot": 0,\n   "tag": "-73FCU3_TH",\n   "func": "",\n   "loc": "",\n   "description": "DIGITAL THERMOSTAT",\n   "part_no": "",\n   "manufacturer": "",\n   "conn": [],\n   "props": {\n    "_box": "{\\"title\\": \\"DIGITAL THERMOSTAT\\\\nTOUCH DISPLAY\\", \\"prefix\\": \\"A\\", \\"top\\": \\"RJ45\\", \\"bottom\\": \\"\\", \\"left\\": \\"\\", \\"right\\": \\"\\", \\"pitch\\": 5, \\"height\\": 0}"\n   },\n   "extra_parts": [],\n   "id": "b890b7a92f"\n  },\n  {\n   "symbol": "interruption",\n   "page": "a460cb4594",\n   "x": 70,\n   "y": 45,\n   "rot": 0,\n   "tag": "",\n   "func": "",\n   "loc": "",\n   "description": "",\n   "part_no": "",\n   "manufacturer": "",\n   "conn": [\n    ""\n   ],\n   "props": {\n    "Potential": "FCU2_JB_TO_FCU3_JB_L"\n   },\n   "extra_parts": [],\n   "id": "54ad569b77"\n  },\n  {\n   "symbol": "interruption",\n   "page": "f3194bcc6f",\n   "x": 370,\n   "y": 60,\n   "rot": 180,\n   "tag": "",\n   "func": "",\n   "loc": "",\n   "description": "",\n   "part_no": "",\n   "manufacturer": "",\n   "conn": [\n    ""\n   ],\n   "props": {\n    "Potential": "FCU2_JB_TO_FCU3_JB_L"\n   },\n   "extra_parts": [],\n   "id": "3a9e1ca317"\n  },\n  {\n   "symbol": "interruption",\n   "page": "a460cb4594",\n   "x": 70,\n   "y": 53,\n   "rot": 0,\n   "tag": "",\n   "func": "",\n   "loc": "",\n   "description": "",\n   "part_no": "",\n   "manufacturer": "",\n   "conn": [\n    ""\n   ],\n   "props": {\n    "Potential": "FCU2_JB_TO_FCU3_JB_N"\n   },\n   "extra_parts": [],\n   "id": "1629770632"\n  },\n  {\n   "symbol": "interruption",\n   "page": "f3194bcc6f",\n   "x": 370,\n   "y": 68,\n   "rot": 180,\n   "tag": "",\n   "func": "",\n   "loc": "",\n   "description": "",\n   "part_no": "",\n   "manufacturer": "",\n   "conn": [\n    ""\n   ],\n   "props": {\n    "Potential": "FCU2_JB_TO_FCU3_JB_N"\n   },\n   "extra_parts": [],\n   "id": "cbef9f458e"\n  },\n  {\n   "symbol": "interruption",\n   "page": "a460cb4594",\n   "x": 70,\n   "y": 61,\n   "rot": 0,\n   "tag": "",\n   "func": "",\n   "loc": "",\n   "description": "",\n   "part_no": "",\n   "manufacturer": "",\n   "conn": [\n    ""\n   ],\n   "props": {\n    "Potential": "FCU2_JB_TO_FCU3_JB_PE"\n   },\n   "extra_parts": [],\n   "id": "6407e815bf"\n  },\n  {\n   "symbol": "interruption",\n   "page": "f3194bcc6f",\n   "x": 370,\n   "y": 76,\n   "rot": 180,\n   "tag": "",\n   "func": "",\n   "loc": "",\n   "description": "",\n   "part_no": "",\n   "manufacturer": "",\n   "conn": [\n    ""\n   ],\n   "props": {\n    "Potential": "FCU2_JB_TO_FCU3_JB_PE"\n   },\n   "extra_parts": [],\n   "id": "27351270d0"\n  }\n ],\n "wires": [\n  {\n   "page": "a460cb4594",\n   "a": {\n    "dev": "54ad569b77",\n    "pin": "1"\n   },\n   "b": {\n    "dev": "ee84764737",\n    "pin": "t:L"\n   },\n   "pts": [\n    [\n     105.0,\n     45\n    ]\n   ],\n   "number": "",\n   "csa": "",\n   "colour": "",\n   "cable": "-73W4.3",\n   "core": "BN",\n   "id": "403ffd531f"\n  },\n  {\n   "page": "a460cb4594",\n   "a": {\n    "dev": "1629770632",\n    "pin": "1"\n   },\n   "b": {\n    "dev": "ee84764737",\n    "pin": "t:N"\n   },\n   "pts": [\n    [\n     100.0,\n     53\n    ]\n   ],\n   "number": "",\n   "csa": "",\n   "colour": "",\n   "cable": "-73W4.3",\n   "core": "BU",\n   "id": "ad893b4bab"\n  },\n  {\n   "page": "a460cb4594",\n   "a": {\n    "dev": "6407e815bf",\n    "pin": "1"\n   },\n   "b": {\n    "dev": "ee84764737",\n    "pin": "t:PE"\n   },\n   "pts": [\n    [\n     95.0,\n     61\n    ]\n   ],\n   "number": "",\n   "csa": "",\n   "colour": "",\n   "cable": "-73W4.3",\n   "core": "GNYE",\n   "id": "af7ba8765a"\n  },\n  {\n   "page": "a460cb4594",\n   "a": {\n    "dev": "ee84764737",\n    "pin": "b:L1"\n   },\n   "b": {\n    "dev": "4a3cf3e9b7",\n    "pin": "b:1"\n   },\n   "pts": [],\n   "number": "",\n   "csa": "",\n   "colour": "",\n   "cable": "-73W4.2",\n   "core": "BN",\n   "id": "fcf8e232f8"\n  },\n  {\n   "page": "a460cb4594",\n   "a": {\n    "dev": "ee84764737",\n    "pin": "b:N1"\n   },\n   "b": {\n    "dev": "4a3cf3e9b7",\n    "pin": "b:2"\n   },\n   "pts": [],\n   "number": "",\n   "csa": "",\n   "colour": "",\n   "cable": "-73W4.2",\n   "core": "BU",\n   "id": "fd4ea922f8"\n  },\n  {\n   "page": "a460cb4594",\n   "a": {\n    "dev": "ee84764737",\n    "pin": "b:PE1"\n   },\n   "b": {\n    "dev": "4a3cf3e9b7",\n    "pin": "b:3"\n   },\n   "pts": [],\n   "number": "",\n   "csa": "",\n   "colour": "",\n   "cable": "-73W4.2",\n   "core": "GNYE",\n   "id": "edf805f574"\n  },\n  {\n   "page": "a460cb4594",\n   "a": {\n    "dev": "b890b7a92f",\n    "pin": "t:RJ45"\n   },\n   "b": {\n    "x": 170.0,\n    "y": 150.0\n   },\n   "pts": [],\n   "number": "",\n   "csa": "",\n   "colour": "",\n   "cable": "-73W4.4",\n   "core": "1",\n   "id": "65fc7ee768"\n  }\n ],\n "texts": [\n  {\n   "page": "a460cb4594",\n   "x": 40,\n   "y": 30,\n   "text": "PORT",\n   "size": 4,\n   "bold": false,\n   "underline": true,\n   "colour": "#1565C0",\n   "id": "c869235ee7"\n  },\n  {\n   "page": "a460cb4594",\n   "x": 30,\n   "y": 248,\n   "text": "NOTE:\\nGround all fancoils to the nearest plate.",\n   "size": 2.5,\n   "bold": false,\n   "underline": false,\n   "colour": "#1565C0",\n   "id": "ae91e8d6e8"\n  }\n ],\n "images": [],\n "cables": [\n  {\n   "tag": "-73W4.3",\n   "type": "3G2,5",\n   "cores": "3",\n   "csa": "2.5",\n   "from_dev": "",\n   "from_loc": "",\n   "to_dev": "",\n   "to_loc": "",\n   "length": "7",\n   "voltage": "230",\n   "current": "2",\n   "breaker": "10",\n   "vdrop": "",\n   "limit": "3",\n   "ampacity": "",\n   "check": "",\n   "route": "",\n   "gland": "",\n   "part_no": "",\n   "status": "Planned",\n   "notes": "",\n   "id": "9c19eff322"\n  },\n  {\n   "tag": "-73W4.2",\n   "type": "",\n   "cores": "3",\n   "csa": "1.5",\n   "from_dev": "",\n   "from_loc": "",\n   "to_dev": "",\n   "to_loc": "",\n   "length": "2",\n   "voltage": "",\n   "current": "",\n   "breaker": "",\n   "vdrop": "",\n   "limit": "3",\n   "ampacity": "",\n   "check": "",\n   "route": "",\n   "gland": "",\n   "part_no": "",\n   "status": "Planned",\n   "notes": "",\n   "id": "a38bdf5e3d"\n  },\n  {\n   "tag": "-73W4.4",\n   "type": "FACTORY CABLE",\n   "cores": "2",\n   "csa": "",\n   "from_dev": "",\n   "from_loc": "",\n   "to_dev": "",\n   "to_loc": "",\n   "length": "7",\n   "voltage": "",\n   "current": "",\n   "breaker": "",\n   "vdrop": "",\n   "limit": "3",\n   "ampacity": "",\n   "check": "",\n   "route": "",\n   "gland": "",\n   "part_no": "",\n   "status": "Planned",\n   "notes": "",\n   "id": "fb0483067e"\n  }\n ],\n "revisions": [\n  {\n   "rev": "A",\n   "date": "2026-07-15",\n   "text": "First issue",\n   "by": "MA"\n  }\n ]\n}'


def build():
    from .model import Project
    return Project.from_json(DATA)
''')

# ====================================================================================================
# MODULE secad.macros
# ====================================================================================================
_SOURCES['secad.macros'] = (False, r'''"""Macros / page templates: reusable circuits stored as JSON in ~/.sunreef_ecad/macros."""
import json
import os
import re

from . import engine
from .model import Project, Page, Wire

GRID = 5.0


def macro_dir():
    d = os.environ.get("SECAD_MACRO_DIR") or os.path.join(os.path.expanduser("~"), ".sunreef_ecad", "macros")
    os.makedirs(d, exist_ok=True)
    return d


def _bbox(data):
    xs, ys = [], []
    for d in data.get("devices", []):
        xs.append(d["x"]); ys.append(d["y"])
    for w in data.get("wires", []):
        for e in (w["a"], w["b"]):
            if "x" in e:
                xs.append(e["x"]); ys.append(e["y"])
        for x, y in w.get("pts", []):
            xs.append(x); ys.append(y)
    for t in data.get("texts", []):
        xs.append(t["x"]); ys.append(t["y"])
    if not xs:
        return 0, 0, 0, 0
    return min(xs), min(ys), max(xs), max(ys)


def normalise(data):
    """Shift content so its top-left reference point is (0, 0) on the grid."""
    x0, y0, _, _ = _bbox(data)
    ox, oy = round(x0 / GRID) * GRID, round(y0 / GRID) * GRID
    for d in data.get("devices", []):
        d["x"] -= ox; d["y"] -= oy
    for w in data.get("wires", []):
        for e in (w["a"], w["b"]):
            if "x" in e:
                e["x"] -= ox; e["y"] -= oy
        w["pts"] = [[x - ox, y - oy] for x, y in w.get("pts", [])]
    for t in data.get("texts", []):
        t["x"] -= ox; t["y"] -= oy
    return data


def save_macro(name, category, description, data, folder=None):
    folder = folder or macro_dir()
    data = normalise(json.loads(json.dumps(data)))
    fn = re.sub(r"[^\w\-]+", "_", name).strip("_") or "macro"
    path = os.path.join(folder, fn + ".secmacro")
    with open(path, "w", encoding="utf-8") as f:
        json.dump({"name": name, "category": category or "General", "description": description,
                   "data": data}, f, indent=1, ensure_ascii=False)
    return path


def list_macros(folder=None):
    folder = folder or macro_dir()
    ensure_builtin(folder)
    out = []
    for fn in sorted(os.listdir(folder)):
        if fn.endswith(".secmacro"):
            try:
                with open(os.path.join(folder, fn), encoding="utf-8") as f:
                    m = json.load(f)
                m["path"] = os.path.join(folder, fn)
                out.append(m)
            except (OSError, ValueError):
                continue
    return out


def delete_macro(path):
    if os.path.exists(path):
        os.remove(path)


def size(data):
    x0, y0, x1, y1 = _bbox(data)
    return x1 - x0, y1 - y0


# ---------------------------------------------------------------------------- built-in macros
def _builder():
    p = Project()
    pg = Page(title="macro")
    p.pages.append(pg)

    def dev(sym, x, y, rot=0, tag=None, desc="", conn=None, **props):
        d = engine.create_device(p, sym, pg.id, x, y, rot, tag=tag, conn=conn)
        d.description = desc
        for k, v in props.items():
            d.props[k.replace("_", " ")] = v
        return d

    def wire(a, b, pts=()):
        def e(x):
            return {"dev": x[0].id, "pin": x[1]} if not isinstance(x[0], (int, float)) else {"x": x[0], "y": x[1]}
        w = Wire(page=pg.id, a=e(a), b=e(b), pts=[list(q) for q in pts])
        p.wires.append(w)

    def done():
        return engine.copy_selection(p, [d.id for d in p.devices], [w.id for w in p.wires], [])
    return p, dev, wire, done


def _dol():
    p, dev, wire, done = _builder()
    for i, ph in enumerate(("L1", "L2", "L3")):
        dev("potential", 20 + 10 * i, 0, rot=180, Potential=ph)
    q = dev("motor_cb_3p", 20, 10, tag="-Q1", desc="Motor protection")
    for i, pin in enumerate(("1", "3", "5")):
        wire((20 + 10 * i, 0), (q, pin))
    dev("contactor_main3", 20, 30, tag="-K1")
    dev("overload_3p", 20, 50, tag="-F1", desc="Overload")
    dev("motor_3ph", 20, 70, tag="-M1", desc="Motor")
    s = dev("potential", 120, 0, rot=180, Potential="+24V")
    f = dev("contact_nc", 120, 10, tag="-F1", conn=["95", "96"])
    wire((s, "1"), (f, "a"))
    stop = dev("pb_nc", 120, 35, tag="-S1", desc="Stop")
    wire((f, "b"), (stop, "a"))
    start = dev("pb_no", 120, 60, tag="-S2", desc="Start")
    wire((stop, "b"), (start, "a"))
    hold = dev("contact_no", 150, 60, tag="-K1")
    wire((hold, "a"), (120, 57.5 if False else 55), pts=[(150, 55)])
    k = dev("coil", 120, 90, tag="-K1", desc="Contactor")
    wire((start, "b"), (k, "A1"))
    wire((hold, "b"), (120, 85), pts=[(150, 85)])
    z = dev("potential", 120, 120, Potential="0V")
    wire((k, "A2"), (z, "1"))
    return done()


def _relay_lamp():
    p, dev, wire, done = _builder()
    s = dev("potential", 0, 0, rot=180, Potential="+24V")
    k = dev("coil", 0, 20, tag="-K1", desc="Relay")
    wire((s, "1"), (k, "A1"))
    z = dev("potential", 0, 50, Potential="0V")
    wire((k, "A2"), (z, "1"))
    s2 = dev("potential", 40, 0, rot=180, Potential="+24V")
    c = dev("contact_no", 40, 10, tag="-K1")
    wire((s2, "1"), (c, "a"))
    h = dev("lamp", 40, 35, tag="-P1", desc="Running")
    wire((c, "b"), (h, "X1"))
    z2 = dev("potential", 40, 65, Potential="0V")
    wire((h, "X2"), (z2, "1"))
    return done()


def _dc_load():
    p, dev, wire, done = _builder()
    s = dev("potential", 0, 0, rot=180, Potential="+24V")
    q = dev("breaker_1p", 0, 10, tag="-Q1", desc="DC load", Rating="10 A")
    wire((s, "1"), (q, "1"))
    x1 = dev("terminal", 0, 35, tag="-X1")
    wire((q, "2"), (x1, "1"))
    e = dev("light", 0, 55, tag="-E1", desc="Load")
    wire((x1, "2"), (e, "1"))
    x2 = dev("terminal", 0, 85, tag="-X1")
    wire((e, "2"), (x2, "1"))
    z = dev("potential", 0, 105, Potential="0V")
    wire((x2, "2"), (z, "1"))
    return done()


def _bilge():
    p, dev, wire, done = _builder()
    s = dev("potential", 0, 0, rot=180, Potential="+24V")
    b = dev("float_switch", 0, 10, tag="-B1", desc="Bilge float switch")
    wire((s, "1"), (b, "a"))
    k = dev("coil", 0, 45, tag="-K1", desc="Bilge pump relay")
    wire((b, "b"), (k, "A1"))
    z = dev("potential", 0, 75, Potential="0V")
    wire((k, "A2"), (z, "1"))
    sw = dev("pb_no", 40, 10, tag="-S1", desc="Manual run")
    wire((sw, "a"), (0, 5), pts=[(40, 5)])
    wire((sw, "b"), (0, 37.5 if False else 40), pts=[(40, 40)])
    s2 = dev("potential", 80, 0, rot=180, Potential="+24V")
    q = dev("breaker_1p", 80, 10, tag="-Q1", desc="Bilge pump", Rating="16 A")
    wire((s2, "1"), (q, "1"))
    c = dev("contact_no", 80, 35, tag="-K1")
    wire((q, "2"), (c, "a"))
    m = dev("pump_dc", 80, 65, tag="-M1", desc="Bilge pump")
    wire((c, "b"), (m, "+"))
    z2 = dev("potential", 80, 100, Potential="0V")
    wire((m, "-"), (z2, "1"))
    return done()


BUILTIN = [
    ("DOL motor starter 400 V", "Motor control", "MPCB + contactor + overload + motor, start/stop with self-hold", _dol),
    ("Relay with indicator lamp", "Control", "24 V relay coil, NO contact switching a pilot lamp", _relay_lamp),
    ("DC load circuit", "Power distribution", "Breaker, terminals and a 24 V DC load", _dc_load),
    ("Bilge pump (float + manual)", "Marine", "Float switch and manual button drive a relay switching the pump",
     _bilge),
]


def ensure_builtin(folder):
    marker = os.path.join(folder, ".builtin_v1")
    if os.path.exists(marker):
        return
    for name, cat, desc, fn in BUILTIN:
        save_macro(name, cat, desc, fn(), folder)
    open(marker, "w").close()
''')

# ====================================================================================================
# MODULE secad.model
# ====================================================================================================
_SOURCES['secad.model'] = (False, r'''"""Project data model (pure Python, no Qt) + JSON persistence."""
import copy
import datetime
import json
import math
import uuid
from dataclasses import dataclass, field, asdict

from . import symbols

PAGE_W, PAGE_H = 420.0, 297.0          # A3 landscape, mm
FRAME = 10.0                           # frame margin
COL_BAND = 5.0                         # column number band
TB_H = 30.0                            # title block height
COLS = 10
DRAW_TOP = FRAME + COL_BAND
DRAW_BOTTOM = PAGE_H - FRAME - TB_H
COL_W = (PAGE_W - 2 * FRAME) / COLS

FILE_EXT = ".secad"
FILE_VERSION = 1


def new_id():
    return uuid.uuid4().hex[:10]


def today():
    return datetime.date.today().isoformat()


def rot_pt(x, y, rot):
    r = math.radians(rot)
    c, s = round(math.cos(r)), round(math.sin(r))
    return x * c - y * s, x * s + y * c


# --------------------------------------------------------------------- dataclasses
@dataclass
class Device:
    symbol: str
    page: str
    x: float
    y: float
    rot: int = 0
    tag: str = ""
    func: str = ""          # "=" functional assignment (empty -> inherit page)
    loc: str = ""           # "+" location (empty -> inherit page)
    description: str = ""
    part_no: str = ""
    manufacturer: str = ""
    conn: list = field(default_factory=list)   # connection point labels, same order as symbol pins
    props: dict = field(default_factory=dict)
    extra_parts: list = field(default_factory=list)   # [{"part_no": .., "qty": ..}] accessories / extra parts
    id: str = field(default_factory=new_id)

    @property
    def placed(self):
        return bool(self.page)

    def all_parts(self):
        out = []
        if self.part_no:
            out.append({"part_no": self.part_no, "qty": "1", "manufacturer": self.manufacturer})
        for p in self.extra_parts:
            if p.get("part_no"):
                out.append(p)
        return out

    @property
    def sym(self):
        if self.symbol == "custom_box":
            import json
            raw = self.props.get("_box")
            try:
                spec = json.loads(raw) if raw else dict(symbols.DEFAULT_BOX)
            except ValueError:
                spec = dict(symbols.DEFAULT_BOX)
            return symbols.box_symbol(spec)
        return symbols.get(self.symbol)


@dataclass
class Wire:
    page: str
    a: dict                 # {"dev": id, "pin": pid} or {"x": .., "y": ..}
    b: dict
    pts: list = field(default_factory=list)   # waypoints [[x, y], ...]
    number: str = ""        # manual override
    csa: str = ""           # cross section mm²
    colour: str = ""
    cable: str = ""         # cable tag
    core: str = ""
    id: str = field(default_factory=new_id)


@dataclass
class Text:
    page: str
    x: float
    y: float
    text: str
    size: float = 3.5
    bold: bool = False
    underline: bool = False
    colour: str = ""          # e.g. "#1565C0"
    id: str = field(default_factory=new_id)


@dataclass
class Image:
    page: str
    x: float
    y: float
    w: float                  # width in mm (height follows the aspect ratio)
    data: str                 # base64 PNG/JPEG
    id: str = field(default_factory=new_id)


@dataclass
class Page:
    title: str
    func: str = ""
    loc: str = ""
    kind: str = "schematic"
    number: str = ""          # custom page number (empty = automatic)
    id: str = field(default_factory=new_id)


CABLE_FIELDS = [
    ("tag", "Cable tag", 70), ("type", "Cable type", 130), ("cores", "Cores", 50),
    ("csa", "CSA mm²", 60), ("from_dev", "From device", 90), ("from_loc", "From location", 100),
    ("to_dev", "To device", 90), ("to_loc", "To location", 100), ("length", "Length m", 65),
    ("voltage", "System V", 65), ("current", "Load A / kW", 75), ("breaker", "Breaker In A", 80),
    ("vdrop", "V-drop %", 65), ("limit", "Limit %", 55), ("ampacity", "Iz A", 55), ("check", "Check", 170),
    ("route", "Route / zone", 110), ("gland", "Gland", 60), ("part_no", "Cable part no.", 110),
    ("status", "Status", 90), ("notes", "Notes", 160),
]
COMPUTED = {"vdrop", "ampacity", "check"}
CABLE_STATUS = ["Planned", "Pulled", "Terminated", "Tested", "Approved"]
COPPER_RHO = 0.0175  # ohm·mm²/m @ 20 °C


def new_cable(tag):
    c = {k: "" for k, _, _ in CABLE_FIELDS}
    c.update(tag=tag, cores="2", status="Planned", limit="3", id=new_id())
    return c


def _num(v):
    try:
        return float(str(v).replace(",", ".").split()[0])
    except (ValueError, IndexError):
        return None


# Current-carrying capacity, single cable in free air, 45 °C ambient, 90 °C insulation (IEC 60092-352 style).
# DEFAULT VALUES — verify against the cable maker / class society rules; editable per project.
AMPACITY = {0.75: 13, 1.0: 16, 1.5: 20, 2.5: 27, 4: 36, 6: 46, 10: 64, 16: 85, 25: 113, 35: 138, 50: 173,
            70: 215, 95: 260, 120: 301, 150: 343, 185: 391, 240: 462}
CORE_DERATING = {1: 1.0, 2: 0.85, 3: 0.70, 4: 0.70}   # >4 cores: 0.60
STD_CSA = sorted(AMPACITY)
STD_BREAKERS = [1, 2, 3, 4, 6, 10, 13, 16, 20, 25, 32, 40, 50, 63, 80, 100, 125, 160, 200, 250, 300, 400, 500, 630]


def is_three_phase(cable):
    v = _num(cable.get("voltage"))
    return v is not None and v >= 380


def load_current(cable):
    """Load current in A. The field accepts '15', '15 A' or '2.2 kW' (kW converted with cos φ 0.85 for AC)."""
    raw = str(cable.get("current", "") or "").strip().lower()
    val = _num(raw)
    if val is None:
        return None
    if "kw" in raw or raw.endswith("w") and not raw.endswith("a"):
        p = val * (1000 if "kw" in raw else 1)
        v = _num(cable.get("voltage"))
        if not v:
            return None
        if is_three_phase(cable):
            return p / (math.sqrt(3) * v * 0.85)
        return p / v if v < 100 else p / (v * 0.85)
    return val


def voltage_drop_pct(cable, csa=None):
    """DC / single-phase two-wire drop, or 3-phase (√3) drop when the system voltage is ≥ 380 V."""
    L, A, V = _num(cable.get("length")), (csa or _num(cable.get("csa"))), _num(cable.get("voltage"))
    I = load_current(cable)
    if not all([L, I, A, V]):
        return None
    k = math.sqrt(3) if is_three_phase(cable) else 2.0
    return 100.0 * k * L * I * COPPER_RHO / A / V


def ampacity(cable, csa=None):
    a = csa or _num(cable.get("csa"))
    if not a:
        return None
    base = None
    for s in STD_CSA:
        if abs(s - a) < 1e-6:
            base = AMPACITY[s]
    if base is None:
        lower = [s for s in STD_CSA if s <= a]
        if not lower:
            return None
        base = AMPACITY[lower[-1]]
    n = int(_num(cable.get("cores")) or 1)
    return base * CORE_DERATING.get(n, 0.60)


def suggest_breaker(cable):
    ib = load_current(cable)
    if ib is None:
        return None
    return next((b for b in STD_BREAKERS if b >= ib), None)


def suggest_csa(cable):
    """Smallest standard CSA meeting voltage drop AND Iz >= max(Ib, In)."""
    lim = _num(cable.get("limit")) or 3.0
    ib = load_current(cable)
    if ib is None:
        return None
    need = max(ib, _num(cable.get("breaker")) or 0)
    for a in STD_CSA:
        vd = voltage_drop_pct(cable, a)
        iz = ampacity(cable, a)
        if (vd is None or vd <= lim) and iz is not None and iz >= need:
            return a
    return None


def cable_check(cable):
    """Return list of problems (empty list = OK). Rule: Ib ≤ In ≤ Iz, ΔU ≤ limit."""
    msgs = []
    ib, inn, iz = load_current(cable), _num(cable.get("breaker")), ampacity(cable)
    vd, lim = voltage_drop_pct(cable), (_num(cable.get("limit")) or 3.0)
    if vd is not None and vd > lim:
        msgs.append(f"ΔU {vd:.1f}% > {lim:g}%")
    if ib is not None and inn is not None and ib > inn:
        msgs.append(f"load {ib:.1f} A > breaker {inn:g} A")
    if inn is not None and iz is not None and inn > iz:
        msgs.append(f"breaker {inn:g} A does not protect cable (Iz {iz:.0f} A)")
    elif ib is not None and iz is not None and ib > iz:
        msgs.append(f"load {ib:.1f} A > Iz {iz:.0f} A")
    return msgs


# --------------------------------------------------------------------- project
class Project:
    def __init__(self):
        self.info = {
            "name": "New project", "hull": "", "customer": "", "yacht_model": "",
            "description": "", "drawn_by": "", "checked_by": "", "approved_by": "",
            "revision": "A", "date": today(), "company": "Sunreef Yachts",
            "discipline": "Electrical", "checked_date": "", "last_mod": today(),
        }
        self.settings = {
            "tagging": "sequential",       # sequential | page
            "grid": 5.0,
            "default_csa": "1.0",
            "default_colour": "BK",
            "last_coil": "", "last_strip": "-X1", "last_plc": "-A1",
            "autoconnect": True,
            "wire_colour_mode": "red",
            # potential name (regex, case-insensitive) -> wire colour, CSA  (first match wins)
            "colour_rules": [
                ["^(PE|BOND|GND)$", "GNYE", ""], ["^N$|^AC.*N$", "BU", ""],
                ["^L1$|^AC.*L$|^L$", "BN", ""], ["^L2$", "BK", ""], ["^L3$", "GY", ""],
                ["^\\+(12|24|48)V", "RD", ""], ["^0V$|^-(12|24|48)V", "BK", ""],
            ],
            "structure": {},     # "=PWR" / "+ER" -> description
        }
        self.pages = []
        self.devices = []
        self.wires = []
        self.texts = []
        self.images = []
        self.cables = []
        self.revisions = []

    # ---------------------------------------------------------- lookup
    def page(self, pid):
        for p in self.pages:
            if p.id == pid:
                return p
        return None

    def page_no(self, pid):
        for i, p in enumerate(self.pages):
            if p.id == pid:
                return i + 1
        return 0

    def page_label(self, pid):
        """Displayed page number: custom, per function (=E73/1, /2 ...) or global."""
        pg = self.page(pid)
        if pg is None:
            return ""
        if pg.number:
            return pg.number
        if self.settings.get("page_numbering") == "function":
            n = 0
            for p in self.pages:
                if p.func == pg.func:
                    n += 1
                if p.id == pid:
                    return str(n)
        return str(self.page_no(pid))

    def page_name(self, pid):
        pg = self.page(pid)
        if pg is None:
            return ""
        pre = (f"={pg.func}" if pg.func else "") + (f"+{pg.loc}" if pg.loc else "")
        return f"{pre}/{self.page_label(pid)}" if pre else self.page_label(pid)

    def page_count_label(self, pid):
        pg = self.page(pid)
        if pg and self.settings.get("page_numbering") == "function":
            return str(len([p for p in self.pages if p.func == pg.func]))
        return str(len(self.pages))

    def device(self, did):
        for d in self.devices:
            if d.id == did:
                return d
        return None

    def wire(self, wid):
        for w in self.wires:
            if w.id == wid:
                return w
        return None

    def image(self, iid):
        for i in self.images:
            if i.id == iid:
                return i
        return None

    def text(self, tid):
        for t in self.texts:
            if t.id == tid:
                return t
        return None

    def cable(self, tag):
        for c in self.cables:
            if c["tag"] == tag:
                return c
        return None

    def on_page(self, pid):
        return ([d for d in self.devices if d.page == pid],
                [w for w in self.wires if w.page == pid],
                [t for t in self.texts if t.page == pid])

    # ---------------------------------------------------------- geometry
    def pin_pos(self, dev, pin_id):
        for pid, px, py, _ in dev.sym.pins:
            if pid == pin_id:
                rx, ry = rot_pt(px, py, dev.rot)
                return dev.x + rx, dev.y + ry
        return dev.x, dev.y

    def pins_abs(self, dev):
        out = []
        for i, (pid, px, py, lbl) in enumerate(dev.sym.pins):
            rx, ry = rot_pt(px, py, dev.rot)
            out.append((pid, dev.x + rx, dev.y + ry))
        return out

    def end_pos(self, end):
        if "dev" in end:
            d = self.device(end["dev"])
            if d:
                return self.pin_pos(d, end["pin"])
            return 0.0, 0.0
        return end["x"], end["y"]

    def wire_path(self, w):
        """Full orthogonal polyline for a wire (vertical-first elbows)."""
        raw = [self.end_pos(w.a)] + [tuple(p) for p in w.pts] + [self.end_pos(w.b)]
        out = [raw[0]]
        for q in raw[1:]:
            p = out[-1]
            if abs(p[0] - q[0]) > 1e-6 and abs(p[1] - q[1]) > 1e-6:
                out.append((p[0], q[1]))
            if abs(q[0] - out[-1][0]) > 1e-6 or abs(q[1] - out[-1][1]) > 1e-6:
                out.append(q)
        return out

    @staticmethod
    def column_of(x):
        return int(min(COLS, max(1, math.floor((x - FRAME) / COL_W) + 1)))

    def column_of_page(self, x):
        c = self.column_of(x)
        return c - 1 if self.settings.get("columns_from_zero") else c

    def location(self, dev, ref_page=None):
        """'4.3' = page.column. With per-function page numbers a location in another function is
        written '=E73/4.3'."""
        if not dev.page:
            return "unplaced"
        loc = f"{self.page_label(dev.page)}.{self.column_of_page(dev.x)}"
        if self.settings.get("page_numbering") == "function":
            pg = self.page(dev.page)
            ref = self.page(ref_page) if ref_page else None
            if pg and pg.func and (ref is None or ref.func != pg.func):
                return f"={pg.func}/{loc}"
        return loc


    # ---------------------------------------------------------- designation
    def eff_func(self, dev):
        return dev.func or (self.page(dev.page).func if dev.page and self.page(dev.page) else "")

    def eff_loc(self, dev):
        return dev.loc or (self.page(dev.page).loc if dev.page and self.page(dev.page) else "")

    def placed(self):
        return [d for d in self.devices if d.page]

    def unplaced(self):
        return [d for d in self.devices if not d.page]

    def functions_of(self, dev):
        """All devices (functions) sharing the full tag of dev."""
        ft = self.full_tag(dev)
        return [d for d in self.devices if d.tag and self.full_tag(d) == ft]

    def wire_colour(self, net_name, wire=None):
        if wire is not None and wire.colour:
            return wire.colour
        import re as _re
        for rule in self.settings.get("colour_rules", []):
            try:
                if _re.search(rule[0], net_name or "", _re.I):
                    return rule[1]
            except _re.error:
                continue
        return self.settings.get("default_colour", "")

    def wire_csa(self, net_name, wire=None):
        if wire is not None and wire.csa:
            return wire.csa
        import re as _re
        for rule in self.settings.get("colour_rules", []):
            try:
                if len(rule) > 2 and rule[2] and _re.search(rule[0], net_name or "", _re.I):
                    return rule[2]
            except _re.error:
                continue
        return self.settings.get("default_csa", "")

    def full_tag(self, dev):
        f, l = self.eff_func(dev), self.eff_loc(dev)
        s = ""
        if f:
            s += "=" + f.lstrip("=")
        if l:
            s += "+" + l.lstrip("+")
        return s + (dev.tag or "")

    def pin_label(self, dev, pin_id):
        if dev.sym.role == "terminal":
            n = dev.props.get("Terminal", "")
            return n
        for i, (pid, _, _, lbl) in enumerate(dev.sym.pins):
            if pid == pin_id:
                if i < len(dev.conn) and dev.conn[i] != "":
                    return dev.conn[i]
                return lbl
        return pin_id

    def endpoint_name(self, dev, pin_id):
        if dev.sym.role == "link":
            return dev.props.get("Potential", "")
        if dev.sym.role == "terminal":
            return f"{self.full_tag(dev)}:{dev.props.get('Terminal', '')}"
        return f"{self.full_tag(dev)}:{self.pin_label(dev, pin_id)}"

    # ---------------------------------------------------------- mutation helpers
    def remove_device(self, did):
        dev = self.device(did)
        if dev is None:
            return
        for w in self.wires:
            for end in (w.a, w.b):
                if end.get("dev") == did:
                    # detach wire into a free end at the old pin position
                    x, y = self.pin_pos(dev, end["pin"])
                    end.clear()
                    end.update(x=x, y=y)
        self.devices = [d for d in self.devices if d.id != did]

    def remove_page(self, pid):
        self.pages = [p for p in self.pages if p.id != pid]
        self.devices = [d for d in self.devices if d.page != pid]
        self.wires = [w for w in self.wires if w.page != pid]
        self.texts = [t for t in self.texts if t.page != pid]
        self.images = [i for i in self.images if i.page != pid]

    # ---------------------------------------------------------- persistence
    def to_dict(self):
        return {
            "format": "SunreefECAD", "version": FILE_VERSION,
            "info": self.info, "settings": self.settings,
            "pages": [asdict(p) for p in self.pages],
            "devices": [asdict(d) for d in self.devices],
            "wires": [asdict(w) for w in self.wires],
            "texts": [asdict(t) for t in self.texts],
            "images": [asdict(i) for i in self.images],
            "cables": self.cables, "revisions": self.revisions,
        }

    @classmethod
    def from_dict(cls, data):
        p = cls()
        p.info.update(data.get("info", {}))
        p.settings.update(data.get("settings", {}))
        pk = set(Page.__dataclass_fields__)
        p.pages = [Page(**{k: v for k, v in x.items() if k in pk}) for x in data.get("pages", [])]
        dkeys = set(Device.__dataclass_fields__)
        p.devices = [Device(**{k: v for k, v in x.items() if k in dkeys})
                     for x in data.get("devices", []) if x.get("symbol") in symbols.LIB]
        p.wires = [Wire(**x) for x in data.get("wires", [])]
        tk = set(Text.__dataclass_fields__)
        p.texts = [Text(**{k: v for k, v in x.items() if k in tk}) for x in data.get("texts", [])]
        p.images = [Image(**x) for x in data.get("images", [])]
        p.cables = data.get("cables", [])
        for c in p.cables:
            for k, _, _ in CABLE_FIELDS:
                c.setdefault(k, "")
            for k in COMPUTED:
                c[k] = ""
            c.setdefault("id", new_id())
        p.revisions = data.get("revisions", [])
        return p

    def to_json(self):
        return json.dumps(self.to_dict(), indent=1, ensure_ascii=False)

    @classmethod
    def from_json(cls, s):
        return cls.from_dict(json.loads(s))

    def save(self, path):
        self.info["last_mod"] = today()
        with open(path, "w", encoding="utf-8") as f:
            f.write(self.to_json())

    @classmethod
    def load(cls, path):
        with open(path, "r", encoding="utf-8") as f:
            return cls.from_json(f.read())

    def clone(self):
        return Project.from_dict(copy.deepcopy(self.to_dict()))
''')

# ====================================================================================================
# MODULE secad.partsdb
# ====================================================================================================
_SOURCES['secad.partsdb'] = (False, r'''"""Parts management (EPLAN-style) stored in SQLite, shared between projects.

Each part has general / price / technical / mounting data, a product-group classification,
a function template (which symbols make up the device) and accessories.

Function template format — one function per line:
    symbol_key | connection,points
e.g. for a contactor:
    coil | A1,A2
    contactor_main3 | 1,2,3,4,5,6
    contact_no | 13,14
"""
import csv
import io
import os
import re
import sqlite3
import zipfile
import xml.etree.ElementTree as ET

# (key, label, tab)
FIELDS = [
    ("part_no", "Part number", "General"), ("erp_no", "ERP number", "General"),
    ("type_no", "Type number", "General"), ("order_no", "Order number", "General"),
    ("manufacturer", "Manufacturer", "General"), ("supplier", "Supplier", "General"),
    ("description", "Designation 1", "General"), ("description2", "Designation 2", "General"),
    ("top_group", "Product top group", "General"), ("product_group", "Product group", "General"),
    ("sub_group", "Product subgroup", "General"), ("prefix", "Identifying letter", "General"),
    ("certificate", "Approvals", "General"), ("notes", "Note", "General"),
    ("price", "Price / unit", "Prices / other"), ("currency", "Currency", "Prices / other"),
    ("unit", "Quantity unit", "Prices / other"), ("pack_qty", "Packaging quantity", "Prices / other"),
    ("lead_time", "Lead time (days)", "Prices / other"), ("discontinued", "Discontinued", "Prices / other"),
    ("rating", "Technical characteristics", "Technical data"), ("voltage", "Voltage", "Technical data"),
    ("current", "Current [A]", "Technical data"), ("power", "Power", "Technical data"),
    ("poles", "Poles", "Technical data"), ("coil_voltage", "Coil / control voltage", "Technical data"),
    ("cores", "Cable cores", "Technical data"), ("csa", "Cable CSA [mm²]", "Technical data"),
    ("outer_dia", "Outer diameter [mm]", "Technical data"),
    ("width", "Width [mm]", "Mounting data"), ("height", "Height [mm]", "Mounting data"),
    ("depth", "Depth [mm]", "Mounting data"), ("weight", "Weight [kg]", "Mounting data"),
    ("mounting", "Mounting", "Mounting data"),
    ("function_template", "Function template", "Function template"),
    ("accessories", "Accessories", "Accessories"),
]
KEYS = [k for k, _, _ in FIELDS]
LIST_COLS = ["part_no", "manufacturer", "type_no", "description", "product_group", "rating", "supplier", "price"]

TOP_GROUPS = ["Electrical engineering", "Fluid power", "Mechanics", "General"]
PRODUCT_GROUPS = [
    "Accessories", "Battery", "Battery switch / isolator", "Busbar / distribution", "Cable", "Cable gland",
    "Circuit breaker", "Contactor", "Converter / inverter", "Enclosure", "Fuse", "Generator",
    "Indicator light", "Lighting", "Measuring / monitoring", "Motor", "Motor protection", "Network / bus",
    "Overload relay", "PLC", "Power supply", "Pump", "Push button / switch", "Relay", "Sensor",
    "Socket / connector", "Surge protection", "Terminal", "Transformer",
]
GROUP_PREFIX = {
    "Battery": "G", "Battery switch / isolator": "Q", "Busbar / distribution": "W", "Cable": "W",
    "Circuit breaker": "Q", "Contactor": "K", "Converter / inverter": "U", "Fuse": "F", "Generator": "G",
    "Indicator light": "P", "Lighting": "E", "Measuring / monitoring": "P", "Motor": "M", "Motor protection": "Q",
    "Network / bus": "A", "Overload relay": "F", "PLC": "A", "Power supply": "T", "Pump": "M",
    "Push button / switch": "S", "Relay": "K", "Sensor": "B", "Socket / connector": "X",
    "Surge protection": "F", "Terminal": "X", "Transformer": "T",
}
CATALOG_VERSION = "3"


def default_path():
    p = os.environ.get("SECAD_PARTS_DB")
    if p:
        return p
    d = os.path.join(os.path.expanduser("~"), ".sunreef_ecad")
    os.makedirs(d, exist_ok=True)
    return os.path.join(d, "parts.db")


def parse_template(text):
    """'coil | A1,A2' lines -> [(symbol_key, [labels])]"""
    out = []
    for line in (text or "").replace("¶", "\n").splitlines():
        line = line.strip()
        if not line or line.startswith("#"):
            continue
        if "|" in line:
            k, c = line.split("|", 1)
        else:
            k, c = line, ""
        conn = [x.strip() for x in c.split(",") if x.strip()] if c.strip() else []
        out.append((k.strip(), conn))
    return out


class PartsDB:
    def __init__(self, path=None):
        self.path = path or default_path()
        self.con = sqlite3.connect(self.path)
        self.con.row_factory = sqlite3.Row
        self.con.execute("CREATE TABLE IF NOT EXISTS parts (part_no TEXT PRIMARY KEY)")
        self.con.execute("CREATE TABLE IF NOT EXISTS meta (key TEXT PRIMARY KEY, value TEXT)")
        have = {r[1] for r in self.con.execute("PRAGMA table_info(parts)")}
        for k in KEYS:
            if k not in have:
                self.con.execute(f"ALTER TABLE parts ADD COLUMN {k} TEXT")
        # v1 -> v2 rename of 'prefix'-less rows
        self.con.commit()
        ver = self.con.execute("SELECT value FROM meta WHERE key='catalog'").fetchone()
        if not ver or ver[0] != CATALOG_VERSION:
            from .catalog import CATALOG
            for rec in CATALOG:
                self._insert(rec, replace=False)
                # fill empty v2 fields of rows that already existed from v1
                cur = self.get(rec["part_no"])
                upd = {k: v for k, v in rec.items() if v and not (cur or {}).get(k)}
                if upd:
                    sets = ", ".join(f"{k}=?" for k in upd)
                    self.con.execute(f"UPDATE parts SET {sets} WHERE part_no=?", list(upd.values()) + [rec["part_no"]])
            self.con.execute("INSERT OR REPLACE INTO meta VALUES ('catalog', ?)", (CATALOG_VERSION,))
            self.con.commit()

    def _insert(self, rec, replace=True):
        vals = [str(rec.get(k, "") or "") for k in KEYS]
        verb = "INSERT OR REPLACE" if replace else "INSERT OR IGNORE"
        self.con.execute(f"{verb} INTO parts ({','.join(KEYS)}) VALUES ({','.join('?' * len(KEYS))})", vals)

    # ------------------------------------------------------------------ queries
    def search(self, text="", prefix="", group="", manufacturer="", top=""):
        q = "SELECT * FROM parts WHERE 1=1"
        args = []
        if text:
            for word in text.split():
                q += (" AND (part_no LIKE ? OR manufacturer LIKE ? OR description LIKE ? OR type_no LIKE ?"
                      " OR order_no LIKE ? OR rating LIKE ? OR product_group LIKE ? OR erp_no LIKE ?)")
                args += [f"%{word}%"] * 8
        if prefix:
            q += " AND (prefix = ? OR prefix = '' OR prefix IS NULL)"
            args.append(prefix)
        if group:
            q += " AND product_group = ?"
            args.append(group)
        if manufacturer:
            q += " AND manufacturer = ?"
            args.append(manufacturer)
        if top:
            q += " AND top_group = ?"
            args.append(top)
        q += " ORDER BY product_group, manufacturer, part_no"
        return [dict(r) for r in self.con.execute(q, args)]

    def tree(self):
        """{top_group: {product_group: {manufacturer: count}}}"""
        out = {}
        for r in self.con.execute("SELECT top_group, product_group, manufacturer, COUNT(*) FROM parts "
                                  "GROUP BY top_group, product_group, manufacturer"):
            t = r[0] or "Electrical engineering"
            g = r[1] or "(no product group)"
            out.setdefault(t, {}).setdefault(g, {})[r[2] or "(no manufacturer)"] = r[3]
        return out

    def all_part_numbers(self):
        return [r[0] for r in self.con.execute("SELECT part_no FROM parts ORDER BY part_no")]

    def cable_parts(self):
        return self.search(group="Cable")

    def count(self):
        return self.con.execute("SELECT COUNT(*) FROM parts").fetchone()[0]

    def get(self, part_no):
        if not part_no:
            return None
        r = self.con.execute("SELECT * FROM parts WHERE part_no = ?", (part_no,)).fetchone()
        return dict(r) if r else None

    def upsert(self, rec):
        rec = dict(rec)
        if not rec.get("prefix") and rec.get("product_group"):
            rec["prefix"] = GROUP_PREFIX.get(rec["product_group"], "")
        if not rec.get("top_group"):
            rec["top_group"] = "Electrical engineering"
        self._insert(rec, replace=True)
        self.con.commit()

    def delete(self, part_no):
        self.con.execute("DELETE FROM parts WHERE part_no = ?", (part_no,))
        self.con.commit()

    def template(self, part_no):
        r = self.get(part_no)
        return parse_template(r.get("function_template", "")) if r else []

    # ------------------------------------------------------------------ import / export
    def export_csv(self, path):
        rows = self.search()
        with open(path, "w", newline="", encoding="utf-8-sig") as f:
            w = csv.writer(f)
            w.writerow([lbl for _, lbl, _ in FIELDS])
            for r in rows:
                w.writerow([r.get(k, "") or "" for k in KEYS])
        return len(rows)

    def export_xlsx(self, path):
        from openpyxl import Workbook
        from openpyxl.styles import Font, PatternFill
        wb = Workbook()
        ws = wb.active
        ws.title = "Parts"
        ws.append([lbl for _, lbl, _ in FIELDS])
        for c in ws[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="0B2545")
        rows = self.search()
        for r in rows:
            ws.append([r.get(k, "") or "" for k in KEYS])
        ws.freeze_panes = "B2"
        wb.save(path)
        return len(rows)

    def import_file(self, path, overwrite=True):
        """Import CSV / Excel (our columns, EPLAN column names or EPLAN property ids) or EPLAN XML / EDZ.
        Returns (added, updated)."""
        low = path.lower()
        if low.endswith((".xml", ".edz", ".zip")):
            recs = list(read_eplan_xml(path))
        else:
            recs = list(read_table(path))
        added = updated = 0
        for rec in recs:
            rec = normalise(rec)
            if not rec.get("part_no"):
                continue
            cur = self.get(rec["part_no"])
            if cur:
                if not overwrite:
                    continue
                merged = dict(cur)
                merged.update({k: v for k, v in rec.items() if v})
                self.upsert(merged)
                updated += 1
            else:
                self.upsert(rec)
                added += 1
        self.con.commit()
        return added, updated

    # compatibility with v1
    def import_csv(self, path):
        a, u = self.import_file(path)
        return a + u


# ====================================================================== EPLAN mapping
EPLAN_PROPS = {
    "P_ARTICLE_PARTNR": "part_no", "P_ARTICLE_ERPNR": "erp_no", "P_ARTICLE_TYPENR": "type_no",
    "P_ARTICLE_ORDERNR": "order_no", "P_ARTICLE_MANUFACTURER": "manufacturer", "P_ARTICLE_SUPPLIER": "supplier",
    "P_ARTICLE_DESCR1": "description", "P_ARTICLE_DESCR2": "description2", "P_ARTICLE_DESCR3": "description2",
    "P_ARTICLE_NOTE": "notes", "P_ARTICLE_CHARACTERISTICS": "rating", "P_ARTICLE_SALESPRICE_1": "price",
    "P_ARTICLE_PURCHASEPRICE_1": "price", "P_ARTICLE_PACKAGINGQUANTITY": "pack_qty",
    "P_ARTICLE_QUANTITYUNIT": "unit", "P_ARTICLE_WIDTH": "width", "P_ARTICLE_HEIGHT": "height",
    "P_ARTICLE_DEPTH": "depth", "P_ARTICLE_WEIGHT": "weight", "P_ARTICLE_PRODUCTTOPGROUP": "top_group",
    "P_ARTICLE_PRODUCTGROUP": "product_group", "P_ARTICLE_PRODUCTSUBGROUP": "sub_group",
    "P_ARTICLE_CERTIFICATE": "certificate", "P_ARTICLE_VOLTAGE": "voltage", "P_ARTICLE_ELECTRICALCURRENT": "current",
    "P_ARTICLE_ELECTRICALPOWER": "power", "P_ARTICLE_MOUNTINGSITE": "mounting",
    "P_ARTICLE_CABLE_WIRECROSSSECTION": "csa", "P_ARTICLE_CABLE_NUMBEROFWIRES": "cores",
    "P_ARTICLE_OUTERDIAMETER": "outer_dia",
}
LABELS = {lbl.lower(): k for k, lbl, _ in FIELDS}
LABELS.update({k: k for k in KEYS})
LABELS.update({
    "part no": "part_no", "part no.": "part_no", "partnumber": "part_no", "article number": "part_no",
    "artikelnummer": "part_no", "typnummer": "type_no", "bestellnummer": "order_no", "hersteller": "manufacturer",
    "lieferant": "supplier", "bezeichnung 1": "description", "bezeichnung 2": "description2", "bemerkung": "notes",
    "technische kenngrößen": "rating", "description": "description", "designation": "description",
    "technical characteristics": "rating", "rating": "rating", "type": "type_no", "order no.": "order_no",
    "erp no.": "erp_no", "price": "price", "sales price/price unit": "price", "purchase price/price unit": "price",
    "unit price": "price", "device letter": "prefix", "product top group": "top_group",
    "produktgruppe": "product_group", "width": "width", "height": "height", "depth": "depth", "weight": "weight",
})
EPLAN_GROUP_NUMBERS = {  # best-effort translation of common EPLAN numeric product groups
    "1": "Electrical engineering", "2": "Fluid power", "3": "Mechanics",
}


def lang_value(v):
    """'en_US@Contactor;de_DE@Schütz;' -> 'Contactor'"""
    v = (v or "").strip()
    if "@" not in v:
        return v
    parts = [p for p in v.split(";") if "@" in p]
    d = {p.split("@", 1)[0].strip(): p.split("@", 1)[1] for p in parts}
    for lang in ("en_US", "en_GB", "en", "pl_PL", "de_DE"):
        if d.get(lang):
            return d[lang].strip()
    return next(iter(d.values()), "").strip()


def classify(rec):
    """Guess product group / identifying letter / function template from the text of a part."""
    txt = " ".join(str(rec.get(k, "")) for k in ("description", "description2", "type_no", "product_group",
                                                     "sub_group", "rating")).lower()
    rules = [
        (("overload", "thermal relay", "lrd", "3ru"), "Overload relay"),
        (("motor protect", "motor circuit", "gv2", "gv3", "3rv", "ms116", "ms132"), "Motor protection"),
        (("contactor", "schütz", "lc1d", "3rt", "af09", "af12"), "Contactor"),
        (("mcb", "circuit breaker", "miniature", "leitungsschutz", "s201", "s202", "s203", "ic60", "5sy"),
         "Circuit breaker"),
        (("relay", "relais"), "Relay"),
        (("terminal", "klemme"), "Terminal"),
        (("fuse", "sicherung"), "Fuse"),
        (("push", "button", "selector", "emergency", "taster", "switch"), "Push button / switch"),
        (("pilot", "indicator", "lamp", "leuchtmelder"), "Indicator light"),
        (("power supply", "netzteil", "psu", "quint", "uno-ps", "sitop"), "Power supply"),
        (("plc", "cpu", "sps", "digital input", "digital output", "analog"), "PLC"),
        (("cable", "kabel", "leitung", "wire"), "Cable"),
        (("gland", "verschraubung", "skintop"), "Cable gland"),
        (("inverter", "charger", "multiplus", "quattro", "converter", "orion"), "Converter / inverter"),
        (("battery", "batterie"), "Battery"),
        (("transformer", "trafo"), "Transformer"),
        (("motor",), "Motor"), (("pump", "pumpe"), "Pump"),
        (("sensor", "switch float", "pt100", "transmitter"), "Sensor"),
        (("light", "leuchte", "luminaire"), "Lighting"),
        (("enclosure", "gehäuse", "cabinet"), "Enclosure"),
    ]
    grp = rec.get("product_group") if rec.get("product_group") in PRODUCT_GROUPS else ""
    if not grp:
        for keys, g in rules:
            if any(k in txt for k in keys):
                grp = g
                break
    rec["product_group"] = grp or rec.get("product_group", "")
    if not rec.get("prefix"):
        rec["prefix"] = GROUP_PREFIX.get(grp, "")
    if not rec.get("function_template"):
        rec["function_template"] = default_template(grp, txt)
    return rec


def default_template(group, txt=""):
    poles = 3 if re.search(r"\b3p\b|3-pole|3 pole|3-polig|\b3\b", txt) else (2 if re.search(r"\b2p\b|2-pole|2-polig", txt) else 1)
    if group == "Contactor":
        return "coil | A1,A2\ncontactor_main3 | 1,2,3,4,5,6\ncontact_no | 13,14"
    if group == "Relay":
        return "coil | A1,A2\ncontact_co | 12,14,11"
    if group == "Circuit breaker":
        return {1: "breaker_1p | 1,2", 2: "breaker_2p | 1,2,3,4", 3: "breaker_3p | 1,2,3,4,5,6"}[poles]
    if group == "Motor protection":
        return "motor_cb_3p | 1,2,3,4,5,6"
    if group == "Overload relay":
        return "overload_3p | 1,2,3,4,5,6\ncontact_nc | 95,96\ncontact_no | 97,98"
    if group == "Terminal":
        return "terminal"
    if group == "Fuse":
        return "fuse | 1,2"
    if group == "Indicator light":
        return "lamp | X1,X2"
    if group == "Push button / switch":
        if "emergency" in txt:
            return "estop | 11,12"
        if "nc" in txt or "red" in txt:
            return "pb_nc | 11,12"
        return "pb_no | 13,14"
    if group == "Power supply":
        return "psu | L,N,+,-"
    if group == "PLC":
        return "plc_module | L+,M"
    if group == "Battery":
        return "battery | +,-"
    if group == "Converter / inverter":
        return "inverter | +,-,L,N"
    if group == "Motor":
        return "motor_3ph | U,V,W"
    if group == "Pump":
        return "pump_dc | +,-"
    if group == "Transformer":
        return "transformer"
    if group == "Lighting":
        return "light | +,-"
    if group == "Sensor":
        return "temp_sensor | 1,2" if "pt100" in txt or "temp" in txt else "float_switch | 1,2"
    return ""


def normalise(rec):
    out = {}
    for k, v in rec.items():
        if v is None:
            continue
        v = lang_value(str(v)).strip()
        if k in KEYS:
            out[k] = v
    if out.get("top_group") in EPLAN_GROUP_NUMBERS:
        out["top_group"] = EPLAN_GROUP_NUMBERS[out["top_group"]]
    if out.get("product_group", "").isdigit():
        out["product_group"] = ""
    if out.get("sub_group", "").isdigit():
        out["sub_group"] = ""
    if out.get("top_group", "").isdigit():
        out["top_group"] = ""
    return classify(out)


def read_table(path):
    if path.lower().endswith(".csv"):
        with open(path, newline="", encoding="utf-8-sig") as f:
            sample = f.read(4096)
            f.seek(0)
            try:
                dialect = csv.Sniffer().sniff(sample, delimiters=",;\t")
            except csv.Error:
                dialect = csv.excel
            rows = list(csv.reader(f, dialect))
    else:
        from openpyxl import load_workbook
        wb = load_workbook(path, data_only=True, read_only=True)
        ws = wb.active
        rows = [["" if c is None else str(c) for c in r] for r in ws.iter_rows(values_only=True)]
    if not rows:
        return
    # header may not be on the first line (EPLAN exports often have a title block)
    hi = 0
    for i, r in enumerate(rows[:15]):
        if sum(1 for c in r if _map_header(c)) >= 2:
            hi = i
            break
    hdr = [_map_header(c) for c in rows[hi]]
    for r in rows[hi + 1:]:
        rec = {}
        for k, v in zip(hdr, r):
            if k and v not in (None, ""):
                rec.setdefault(k, str(v))
        if rec:
            yield rec


def _map_header(h):
    h = str(h or "").strip()
    if h.upper() in EPLAN_PROPS:
        return EPLAN_PROPS[h.upper()]
    return LABELS.get(h.lower())


def read_eplan_xml(path):
    datas = []
    if path.lower().endswith((".edz", ".zip")):
        with zipfile.ZipFile(path) as z:
            for n in z.namelist():
                if n.lower().endswith(".xml"):
                    datas.append(z.read(n))
    else:
        with open(path, "rb") as f:
            datas.append(f.read())
    for data in datas:
        try:
            root = ET.fromstring(data)
        except ET.ParseError:
            continue
        for el in root.iter():
            attrs = {a.split("}")[-1].upper(): v for a, v in el.attrib.items()}
            if "P_ARTICLE_PARTNR" not in attrs:
                continue
            rec = {}
            for a, v in attrs.items():
                k = EPLAN_PROPS.get(a)
                if k and v and not rec.get(k):
                    rec[k] = v
            # function templates: derive symbols from connection designations
            lines = []
            for ft in el.iter():
                if ft is el:
                    continue
                fa = {a.split("}")[-1].lower(): v for a, v in ft.attrib.items()}
                cd = fa.get("connectiondesignation") or fa.get("connectiondesignations")
                if cd:
                    conn = [c for c in re.split(r"[¶\n;|]", cd) if c.strip()]
                    sym = _symbol_for_connections(conn)
                    if sym:
                        lines.append(f"{sym} | {','.join(conn)}")
            if lines:
                rec["function_template"] = "\n".join(lines)
            yield rec


def _symbol_for_connections(conn):
    c = [x.strip() for x in conn]
    if c[:2] == ["A1", "A2"]:
        return "coil"
    if c == ["1", "2", "3", "4", "5", "6"]:
        return "contactor_main3"
    if len(c) == 2 and all(re.fullmatch(r"\d+", x) for x in c):
        if c[0].endswith("3") and c[1].endswith("4"):
            return "contact_no"
        if c[0].endswith("1") and c[1].endswith("2"):
            return "contact_nc" if len(c[0]) > 1 else "fuse"
        if c[0].endswith("5") and c[1].endswith("6"):
            return "contact_nc"
        if c[0].endswith("7") and c[1].endswith("8"):
            return "contact_no"
    if len(c) == 3 and all(re.fullmatch(r"\d+", x) for x in c):
        return "contact_co"
    if c[:2] == ["X1", "X2"]:
        return "lamp"
    return None
''')

# ====================================================================================================
# MODULE secad.pdfexport
# ====================================================================================================
_SOURCES['secad.pdfexport'] = (False, r'''"""PDF export: cover sheet + schematic pages + report pages, A3 landscape with Sunreef title block."""
from PySide6.QtCore import QRectF, QPointF, QMarginsF, Qt
from PySide6.QtGui import QPdfWriter, QPageSize, QPageLayout, QPainter, QPen, QColor

from . import model, reports
from .ui import draw
from .ui.canvas import PageScene


def _elide(s, size, width):
    s = str(s)
    if draw.text_width(s, size) <= width:
        return s
    while s and draw.text_width(s + "…", size) > width:
        s = s[:-1]
    return s + "…"


def _table(painter, x, y, w, hdr, rows, row_h=5.2, size=2.3, max_y=None):
    """Draw a table, return index of first row that did not fit."""
    n = len(hdr)
    lens = []
    for j in range(n):
        vals = [len(str(hdr[j]))] + [len(str(r[j])) for r in rows[:200]]
        lens.append(min(max(vals), 60) + 3)
    tot = sum(lens)
    widths = [w * l / tot for l in lens]
    thin = QPen(QColor("#9AA3AF"), 0.15)
    painter.fillRect(QRectF(x, y, w, row_h + 0.6), draw.NAVY)
    cx = x
    for j, h in enumerate(hdr):
        draw.text(painter, cx + 1, y + row_h / 2 + 0.3, _elide(h, size, widths[j] - 2), size, "l", True, QColor("white"))
        cx += widths[j]
    y += row_h + 0.6
    max_y = max_y or model.DRAW_BOTTOM - 2
    i = 0
    for i, r in enumerate(rows):
        if y + row_h > max_y:
            return i
        if i % 2:
            painter.fillRect(QRectF(x, y, w, row_h), QColor("#F1F4F8"))
        painter.setPen(thin)
        painter.drawLine(QPointF(x, y + row_h), QPointF(x + w, y + row_h))
        cx = x
        for j, v in enumerate(r):
            draw.text(painter, cx + 1, y + row_h / 2, _elide(v, size, widths[j] - 2), size, "l", False, draw.LINE)
            cx += widths[j]
        y += row_h
    return len(rows)


def export_pdf(project, path, parts=None, cover=True, with_reports=True, page_ids=None):
    w = QPdfWriter(path)
    w.setPageLayout(QPageLayout(QPageSize(QPageSize.A3), QPageLayout.Landscape, QMarginsF(0, 0, 0, 0)))
    w.setResolution(300)
    w.setTitle(project.info.get("name", "Project"))
    w.setCreator("Sunreef ECAD")
    painter = QPainter(w)
    painter.setRenderHint(QPainter.Antialiasing)
    k = w.width() / model.PAGE_W
    painter.scale(k, k)
    pages = [pg for pg in project.pages if page_ids is None or pg.id in page_ids]
    first = True
    total = len(project.pages)

    def new_page():
        nonlocal first
        if not first:
            w.newPage()
        first = False

    F = model.FRAME
    if cover:
        new_page()
        painter.fillRect(QRectF(0, 0, model.PAGE_W, model.PAGE_H), QColor("white"))
        draw.draw_frame(painter, project, "Cover sheet", "0", total)
        info = project.info
        draw.text(painter, 30, 45, "SUNREEF YACHTS", 6, "l", True, draw.NAVY)
        draw.text(painter, 30, 62, info.get("name", ""), 10, "l", True)
        draw.text(painter, 30, 76, f"{info.get('yacht_model', '')}   Hull {info.get('hull', '')}", 5, "l", False, draw.NAVY)
        draw.text(painter, 30, 86, info.get("description", ""), 3.5, "l", False, QColor("#444"))
        rows = [("Customer", info.get("customer", "")), ("Drawn by", info.get("drawn_by", "")),
                ("Checked by", info.get("checked_by", "")), ("Approved by", info.get("approved_by", "")),
                ("Revision", info.get("revision", "")), ("Date", info.get("date", "")),
                ("Pages", str(total)), ("Devices", str(sum(1 for d in project.devices if d.sym.role == 'main'))),
                ("Cables", str(len(project.cables)))]
        for i, (a, b) in enumerate(rows):
            draw.text(painter, 30, 102 + i * 7, a, 3, "l", False, QColor("#666"))
            draw.text(painter, 70, 102 + i * 7, b, 3.2, "l", True)
        draw.text(painter, 220, 98, "Table of contents", 4, "l", True, draw.NAVY)
        toc = [[str(i), pg.title, ("=" + pg.func) if pg.func else "", ("+" + pg.loc) if pg.loc else ""]
               for i, pg in enumerate(project.pages, 1)]
        if with_reports:
            toc += [[f"R{i}", name, "", ""] for i, name in enumerate(reports.REPORTS, 1)]
        _table(painter, 220, 104, 175, ["Page", "Title", "Function", "Location"], toc, 4.0, 2.2, model.DRAW_BOTTOM - 2)
        if project.revisions:
            draw.text(painter, 30, 175, "Revisions", 4, "l", True, draw.NAVY)
            _table(painter, 30, 180, 170, ["Rev", "Date", "Description", "By"],
                   [[r.get("rev"), r.get("date"), r.get("text"), r.get("by")] for r in project.revisions], 4.6, 2.3)

    for pg in pages:
        new_page()
        sc = PageScene(project, pg.id)
        sc.printing = True
        sc.show_grid = False
        sc.build()
        sc.clearSelection()
        sc.render(painter, QRectF(0, 0, model.PAGE_W, model.PAGE_H), QRectF(0, 0, model.PAGE_W, model.PAGE_H))

    if with_reports:
        for ri, (name, fn) in enumerate(reports.REPORTS.items(), 1):
            hdr, rows = fn(project, parts)
            part = 0
            while True:
                new_page()
                painter.fillRect(QRectF(0, 0, model.PAGE_W, model.PAGE_H), QColor("white"))
                title = name + (f" ({part + 1})" if part else "")
                draw.draw_frame(painter, project, title, f"R{ri}", total)
                if not rows:
                    draw.text(painter, F + 10, model.DRAW_TOP + 15, "No entries.", 3.5, "l", False, QColor("#777"))
                    break
                n = _table(painter, F + 5, model.DRAW_TOP + 5, model.PAGE_W - 2 * F - 10, hdr, rows)
                rows = rows[n:]
                part += 1
                if not rows or n == 0:
                    break
    painter.end()
    return path
''')

# ====================================================================================================
# MODULE secad.reports
# ====================================================================================================
_SOURCES['secad.reports'] = (False, r'''"""Report generation: device list, BOM, wire list, terminal diagram, cable schedule, PLC I/O."""
from collections import defaultdict, OrderedDict

from .engine import Netlist, _natural
from .model import (CABLE_FIELDS, voltage_drop_pct, suggest_csa, _num, ampacity, cable_check, load_current,
                    suggest_breaker)


def device_list(p, parts=None):
    hdr = ["Tag", "Description", "Symbol", "Part number", "Manufacturer", "Technical data", "Page/column"]
    rows = []
    for d in sorted(p.devices, key=lambda d: _natural(p.full_tag(d))):
        if d.sym.role not in ("main",):
            continue
        tech = ", ".join(f"{k}: {v}" for k, v in d.props.items() if v)
        rows.append([p.full_tag(d), d.description, d.sym.name, d.part_no, d.manufacturer, tech,
                     "/" + p.location(d)])
    return hdr, rows


def _part_info(parts, pn):
    return (parts.get(pn) if (parts and pn) else None) or {}


def parts_list(p, parts=None):
    hdr = ["Tag", "Qty", "Unit", "Part number", "Manufacturer", "Type number", "Designation", "Page/column"]
    rows = []
    for d in sorted(p.devices, key=lambda d: _natural(p.full_tag(d))):
        tag = p.full_tag(d) + (":" + d.props.get("Terminal", "") if d.sym.role == "terminal" else "")
        for prt in d.all_parts():
            info = _part_info(parts, prt["part_no"])
            rows.append([tag, prt.get("qty", "1"), info.get("unit", "pcs") or "pcs", prt["part_no"],
                         prt.get("manufacturer") or info.get("manufacturer", ""), info.get("type_no", ""),
                         info.get("description") or d.description, "/" + p.location(d)])
    for c in sorted(p.cables, key=lambda c: _natural(c["tag"])):
        if c.get("part_no"):
            info = _part_info(parts, c["part_no"])
            rows.append([c["tag"], c.get("length") or "", "m", c["part_no"], info.get("manufacturer", ""),
                         info.get("type_no", ""), info.get("description") or c.get("type", ""), "cable"])
    return hdr, rows


def _summarize(p, parts):
    groups = OrderedDict()
    for d in sorted(p.devices, key=lambda d: _natural(p.full_tag(d))):
        lst = d.all_parts()
        if not lst and d.sym.bom and d.sym.role in ("main", "terminal"):
            lst = [{"part_no": "", "qty": "1"}]
        for prt in lst:
            pn = prt["part_no"]
            key = pn or f"(no part no.) {d.description or d.sym.name}"
            info = _part_info(parts, pn)
            g = groups.setdefault(key, {"qty": 0.0, "tags": [], "man": prt.get("manufacturer") or d.manufacturer
                                        or info.get("manufacturer", ""), "info": info,
                                        "desc": info.get("description") or d.description or d.sym.name,
                                        "unit": info.get("unit") or "pcs"})
            g["qty"] += _num(prt.get("qty")) or 1
            tag = p.full_tag(d) + (":" + d.props.get("Terminal", "") if d.sym.role == "terminal" else "")
            if tag not in g["tags"]:
                g["tags"].append(tag)
    for c in p.cables:
        if c.get("part_no"):
            info = _part_info(parts, c["part_no"])
            g = groups.setdefault(c["part_no"], {"qty": 0.0, "tags": [], "man": info.get("manufacturer", ""),
                                                 "info": info, "desc": info.get("description") or c.get("type", ""),
                                                 "unit": "m"})
            g["qty"] += _num(c.get("length")) or 0
            g["tags"].append(c["tag"])
    return groups


def _fmt_qty(q):
    return int(q) if abs(q - round(q)) < 1e-9 else round(q, 2)


def bom(p, parts=None):
    hdr = ["Pos", "Qty", "Unit", "Part number", "Manufacturer", "Designation", "Tags"]
    rows = []
    for i, (k, g) in enumerate(_summarize(p, parts).items(), 1):
        tags = ", ".join(g["tags"][:12]) + (" …" if len(g["tags"]) > 12 else "")
        rows.append([i, _fmt_qty(g["qty"]), g["unit"], "" if k.startswith("(no") else k, g["man"], g["desc"], tags])
    return hdr, rows


def order_list(p, parts=None):
    hdr = ["Supplier", "Order number", "Part number", "Manufacturer", "Designation", "Qty", "Unit",
           "Price / unit", "Total"]
    rows = []
    for k, g in _summarize(p, parts).items():
        if k.startswith("(no"):
            continue
        info = g["info"]
        price = _num(info.get("price"))
        total = f"{price * g['qty']:.2f}" if price is not None else ""
        rows.append([info.get("supplier") or g["man"] or "(unknown)", info.get("order_no") or k, k, g["man"],
                     g["desc"], _fmt_qty(g["qty"]), g["unit"], info.get("price", ""), total])
    rows.sort(key=lambda r: (r[0], r[2]))
    return hdr, rows


def function_list(p, parts=None):
    hdr = ["Tag", "Function", "Connection points", "Page/column", "Status"]
    rows = []
    for d in sorted(p.devices, key=lambda d: (_natural(p.full_tag(d)), p.page_no(d.page), d.x)):
        if d.sym.role == "link":
            continue
        cp = "-".join(p.pin_label(d, pid) for pid, *_ in d.sym.pins)
        if d.sym.role == "channel":
            cp = d.props.get("Address", "")
        rows.append([p.full_tag(d), d.sym.name, cp, "/" + p.location(d), "placed" if d.page else "UNPLACED"])
    return hdr, rows


def unplaced(p, parts=None):
    hdr = ["Tag", "Function", "Connection points / address", "Part number"]
    rows = []
    for d in sorted(p.unplaced(), key=lambda d: _natural(p.full_tag(d))):
        cp = d.props.get("Address", "") if d.sym.role == "channel" else "-".join(d.conn)
        rows.append([p.full_tag(d), d.sym.name, cp, d.part_no])
    return hdr, rows


def toc(p, parts=None):
    hdr = ["Page", "Title", "Function (=)", "Location (+)", "Devices", "Wires"]
    rows = []
    for i, pg in enumerate(p.pages, 1):
        devs, wires, _ = p.on_page(pg.id)
        rows.append([p.page_name(pg.id), pg.title, pg.func, pg.loc, sum(1 for d in devs if d.sym.role == "main"),
                     len(wires)])
    return hdr, rows


def structure_overview(p, parts=None):
    hdr = ["Identifier", "Type", "Description", "Pages", "Devices"]
    seen = OrderedDict()
    for i, pg in enumerate(p.pages, 1):
        for kind, val in (("Function", pg.func), ("Location", pg.loc)):
            if val:
                seen.setdefault((kind, val), {"pages": [], "devs": 0})["pages"].append(str(i))
    for d in p.devices:
        if d.sym.role != "main":
            continue
        for kind, val in (("Function", p.eff_func(d)), ("Location", p.eff_loc(d))):
            if val:
                seen.setdefault((kind, val), {"pages": [], "devs": 0})["devs"] += 1
    rows = []
    desc = p.settings.get("structure", {})
    for (kind, val), v in sorted(seen.items(), key=lambda x: (x[0][0], x[0][1])):
        ident = ("=" if kind == "Function" else "+") + val
        rows.append([ident, kind, desc.get(ident, ""), ", ".join(dict.fromkeys(v["pages"])), v["devs"]])
    return hdr, rows


def terminal_strips(p, parts=None):
    hdr = ["Strip", "Terminals", "Range", "Part numbers", "Pages"]
    strips = OrderedDict()
    for d in sorted([d for d in p.devices if d.sym.role == "terminal"], key=lambda d: _natural(p.full_tag(d))):
        s = strips.setdefault(p.full_tag(d), {"n": [], "parts": set(), "pages": []})
        s["n"].append(d.props.get("Terminal", ""))
        if d.part_no:
            s["parts"].add(d.part_no)
        pg = str(p.page_no(d.page)) if d.page else "unplaced"
        if pg not in s["pages"]:
            s["pages"].append(pg)
    rows = []
    for k, s in strips.items():
        nums = sorted(s["n"], key=_natural)
        rows.append([k, len(nums), f"{nums[0]} … {nums[-1]}" if nums else "", ", ".join(sorted(s["parts"])),
                     ", ".join(s["pages"])])
    return hdr, rows


def potential_overview(p, parts=None):
    hdr = ["Potential / wire no.", "Kind", "Colour", "CSA mm²", "Connection points", "Wires", "Pages"]
    nl = Netlist(p)
    rows = []
    for net in nl.nets.values():
        pages = sorted({p.page_no(p.device(did).page) for did, _ in net["pins"] if p.device(did)}
                       | {p.page_no(p.wire(w).page) for w in net["wires"] if p.wire(w)})
        kind = "potential" if net["pots"] else "auto"
        pins = [x for x in net["pins"] if p.device(x[0]) and p.device(x[0]).sym.role != "link"]
        rows.append([net["name"], kind, p.wire_colour(net["name"]), p.wire_csa(net["name"]), len(pins),
                     len(net["wires"]), ", ".join(map(str, pages))])
    rows.sort(key=lambda r: (r[1] != "potential", _natural(str(r[0]))))
    return hdr, rows


def plc_overview(p, parts=None):
    hdr = ["PLC", "Part number", "Description", "DI used", "DO used", "AI used", "AO used", "Page"]
    rows = []
    chans = defaultdict(lambda: defaultdict(int))
    for d in p.devices:
        if d.sym.role == "channel":
            chans[d.tag][d.sym.aux_kind] += 1 if d.page else 0
    mods = [d for d in p.devices if d.symbol == "plc_module"]
    for m in sorted(mods, key=lambda d: _natural(p.full_tag(d))):
        c = chans.get(m.tag, {})
        rows.append([p.full_tag(m), m.part_no, m.description, c.get("DI", 0), c.get("DO", 0), c.get("AI", 0),
                     c.get("AO", 0), "/" + p.location(m)])
    return hdr, rows


def revision_overview(p, parts=None):
    hdr = ["Revision", "Date", "Description", "By"]
    return hdr, [[r.get("rev", ""), r.get("date", ""), r.get("text", ""), r.get("by", "")] for r in p.revisions]


def _wire_props(p, nl, net, did, pid):
    """Pick wire attributes for a connection (prefer a wire touching this pin)."""
    best = None
    for wid in net["wires"]:
        w = p.wire(wid)
        if not w:
            continue
        if any(e.get("dev") == did and e.get("pin") == pid for e in (w.a, w.b)):
            return w
        best = best or w
    return best


def connections(p, nl=None):
    """Chained point-to-point connections per net (panel wiring order)."""
    nl = nl or Netlist(p)
    out = []
    for net in nl.nets.values():
        pins = []
        for did, pid in net["pins"]:
            d = p.device(did)
            if d is None or d.sym.role == "link":
                continue
            x, y = p.pin_pos(d, pid)
            pins.append((p.page_no(d.page), x, y, d, pid))
        pins.sort(key=lambda t: (t[0], p.column_of(t[1]), t[2], t[1]))
        for (pa, xa, ya, da, pa_id), (pb, xb, yb, db, pb_id) in zip(pins, pins[1:]):
            w = _wire_props(p, nl, net, db.id, pb_id)
            out.append({
                "no": net["name"], "from": p.endpoint_name(da, pa_id), "to": p.endpoint_name(db, pb_id),
                "from_loc": "/" + p.location(da), "to_loc": "/" + p.location(db),
                "csa": p.wire_csa(net["name"], w),
                "colour": p.wire_colour(net["name"], w),
                "cable": w.cable if w else "", "core": w.core if w else "",
                "from_dev": da, "to_dev": db, "from_pin": pa_id, "to_pin": pb_id,
            })
    out.sort(key=lambda c: (_natural(c["no"]), c["from"]))
    return out


def wire_list(p, parts=None):
    hdr = ["Wire no.", "From", "To", "From page", "To page", "CSA mm²", "Colour", "Cable", "Core"]
    rows = [[c["no"], c["from"], c["to"], c["from_loc"], c["to_loc"], c["csa"], c["colour"], c["cable"], c["core"]]
            for c in connections(p)]
    return hdr, rows


def terminal_diagram(p, parts=None):
    hdr = ["Strip", "Terminal", "Internal (panel side)", "Wire no. int.", "External (field side)",
           "Wire no. ext.", "Cable", "Page"]
    nl = Netlist(p)
    terms = [d for d in p.devices if d.sym.role == "terminal" and d.page]

    def _key(d):
        t = d.props.get("Terminal", "")
        return (_natural(p.full_tag(d)), int(t) if t.isdigit() else 10 ** 6, t)

    rows = []
    for d in sorted(terms, key=_key):
        cols = []
        for pid in ("1", "2"):
            net = nl.net_of_pin(d.id, pid)
            pos = p.pin_pos(d, pid)
            others, cable = [], ""
            # devices whose pins touch this terminal pin directly
            for od in p.devices:
                if od.id != d.id and od.page == d.page:
                    for opid, x, y in p.pins_abs(od):
                        if abs(x - pos[0]) < 0.3 and abs(y - pos[1]) < 0.3:
                            others.append(p.endpoint_name(od, opid))
            for w in p.wires:
                for end, other in ((w.a, w.b), (w.b, w.a)):
                    if end.get("dev") == d.id and end.get("pin") == pid:
                        if "dev" in other and p.device(other["dev"]):
                            od = p.device(other["dev"])
                            others.append(p.endpoint_name(od, other["pin"]))
                        else:
                            others.append(f"({net['name'] if net else 'junction'})")
                        if w.cable:
                            cable = w.cable + (f"/{w.core}" if w.core else "")
            cols.append((", ".join(dict.fromkeys(others)), net["name"] if net else "", cable))
        rows.append([p.full_tag(d), d.props.get("Terminal", ""), cols[0][0], cols[0][1], cols[1][0], cols[1][1],
                     cols[1][2] or cols[0][2], "/" + p.location(d)])
    return hdr, rows


PANEL_PREFIXES = set("QFKXA")


def cable_auto_ends(p, nl=None):
    """Derive From/To devices and used cores of each cable from the schematic wires."""
    raw = defaultdict(lambda: {"a": [], "b": [], "cores": []})
    for w in p.wires:
        if not w.cable:
            continue
        rec = raw[w.cable]
        for end, key in ((w.a, "a"), (w.b, "b")):
            if "dev" in end:
                d = p.device(end["dev"])
                if d and d.sym.role != "link":
                    t = p.full_tag(d)
                    if t and t not in rec[key]:
                        rec[key].append((t, d))
        if w.core:
            rec["cores"].append(w.core)
    out = {}
    for tag, rec in raw.items():
        a_tags = [t for t, _ in rec["a"]]
        b_tags = [t for t, _ in rec["b"]]
        frm = [t for t in a_tags if t not in b_tags]
        to = [t for t in b_tags if t not in frm]
        if not frm:
            alld = {t: d for t, d in rec["a"] + rec["b"]}
            frm = [t for t, d in alld.items() if d.sym.prefix in PANEL_PREFIXES]
            to = [t for t in alld if t not in frm]
        out[tag] = {"from": sorted(set(frm), key=_natural), "to": sorted(set(to), key=_natural),
                    "cores": rec["cores"]}
    return out


PROTECTIVE = ("breaker_1p", "breaker_2p", "breaker_3p", "motor_cb_3p", "fuse", "switch_disc")


def cable_auto_breaker(p, c, auto=None):
    """Rating of the protective device feeding the cable (taken from the schematic)."""
    auto = auto if auto is not None else cable_auto_ends(p)
    a = auto.get(c["tag"])
    if not a:
        return None
    tags = set(a["from"]) | set(a["to"])
    for d in p.devices:
        if d.symbol in PROTECTIVE and p.full_tag(d) in tags:
            v = _num(d.props.get("Rating") or d.props.get("Setting", "").split("-")[-1])
            if v:
                return f"{v:g}"
    return None


def cable_row_values(p, c, auto=None):
    auto = auto if auto is not None else cable_auto_ends(p)
    a = auto.get(c["tag"]) or {"from": [], "to": [], "cores": []}
    vals = {}
    for k, _, _ in CABLE_FIELDS:
        vals[k] = c.get(k, "")
    if not vals["from_dev"] and a["from"]:
        vals["from_dev"] = ", ".join(a["from"])
    if not vals["to_dev"] and a["to"]:
        vals["to_dev"] = ", ".join(a["to"])
    cc = dict(c)
    if not cc.get("breaker"):
        b = cable_auto_breaker(p, c, auto)
        if b:
            cc["breaker"] = b
            vals["breaker"] = b
    vd = voltage_drop_pct(cc)
    vals["vdrop"] = f"{vd:.2f}" if vd is not None else ""
    iz = ampacity(cc)
    vals["ampacity"] = f"{iz:.0f}" if iz is not None else ""
    msgs = cable_check(cc)
    vals["check"] = "; ".join(msgs) if msgs else ("OK" if vd is not None or iz is not None else "")
    vals["_cc"] = cc
    return vals


def cable_sizing(p, parts=None):
    hdr = ["Cable", "System V", "Load Ib A", "Breaker In A", "CSA mm²", "Cores", "Iz A", "ΔU %", "Limit %",
           "Suggested CSA", "Suggested breaker", "Result"]
    auto = cable_auto_ends(p)
    rows = []
    for c in sorted(p.cables, key=lambda c: _natural(c["tag"])):
        v = cable_row_values(p, c, auto)
        cc = v["_cc"]
        ib = load_current(cc)
        sug = suggest_csa(cc)
        sb = suggest_breaker(cc)
        rows.append([c["tag"], c.get("voltage", ""), f"{ib:.1f}" if ib is not None else "", v["breaker"],
                     c.get("csa", ""), c.get("cores", ""), v["ampacity"], v["vdrop"], c.get("limit", ""),
                     f"{sug:g}" if sug else "", f"{sb:g}" if sb else "", v["check"]])
    return hdr, rows


def cable_schedule(p, parts=None):
    keys = [k for k, _, _ in CABLE_FIELDS]
    hdr = [lbl for _, lbl, _ in CABLE_FIELDS]
    auto = cable_auto_ends(p)
    rows = []
    for c in sorted(p.cables, key=lambda c: _natural(c["tag"])):
        v = cable_row_values(p, c, auto)
        rows.append([v[k] for k in keys])
    return hdr, rows


def cable_cores(p, parts=None):
    hdr = ["Cable", "Core", "Wire no.", "From", "To", "CSA mm²", "Colour"]
    nl = Netlist(p)
    rows = []
    for w in sorted([w for w in p.wires if w.cable], key=lambda w: (_natural(w.cable), _natural(w.core))):
        net = nl.net_of_wire(w.id)
        names = []
        for end in (w.a, w.b):
            d = p.device(end["dev"]) if "dev" in end else None
            names.append(p.endpoint_name(d, end["pin"]) if d else "junction")
        cab = p.cable(w.cable) or {}
        rows.append([w.cable, w.core, net["name"] if net else "", names[0], names[1],
                     w.csa or cab.get("csa", ""), w.colour])
    return hdr, rows


def plc_io(p, parts=None):
    hdr = ["PLC", "Address", "Type", "Signal / description", "Connected to", "Page"]
    nl = Netlist(p)
    rows = []
    chans = [d for d in p.devices if d.sym.role == "channel"]
    for d in sorted(chans, key=lambda d: (_natural(d.tag), d.sym.aux_kind, _natural(d.props.get("Address", "")))):
        others = [p.endpoint_name(p.device(did), pid) for did, pid in nl.connected_pins(d.id, "1")
                  if p.device(did) and p.device(did).sym.role != "link"]
        rows.append([p.full_tag(d), d.props.get("Address", ""), d.sym.aux_kind,
                     d.props.get("Signal", "") or d.description, ", ".join(others), "/" + p.location(d)])
    return hdr, rows


REPORTS = OrderedDict([
    ("Table of contents", toc),
    ("Structure identifier overview", structure_overview),
    ("Device list", device_list),
    ("Device tag / function list", function_list),
    ("Parts list", parts_list),
    ("Summarized parts list", bom),
    ("Order list", order_list),
    ("Terminal-strip overview", terminal_strips),
    ("Terminal diagram", terminal_diagram),
    ("Cable schedule", cable_schedule),
    ("Cable diagram (cores)", cable_cores),
    ("Cable sizing", cable_sizing),
    ("Wire / connection list", wire_list),
    ("Potential overview", potential_overview),
    ("PLC overview", plc_overview),
    ("PLC I/O list", plc_io),
    ("Unplaced devices", unplaced),
    ("Revision overview", revision_overview),
])
# backwards-compatible aliases
ALIASES = {"Bill of materials": "Summarized parts list", "Wire list": "Wire / connection list",
           "Cable cores": "Cable diagram (cores)"}


def export_xlsx(p, path, parts=None, only=None):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    navy = "0B2545"
    wb = Workbook()
    ws = wb.active
    ws.title = "Project"
    ws["A1"] = "SUNREEF YACHTS — Electrical project"
    ws["A1"].font = Font(bold=True, size=14, color=navy)
    r = 3
    for k in ("name", "hull", "yacht_model", "customer", "description", "drawn_by", "checked_by",
              "approved_by", "revision", "date"):
        ws.cell(r, 1, k.replace("_", " ").title()).font = Font(bold=True)
        ws.cell(r, 2, p.info.get(k, ""))
        r += 1
    ws.column_dimensions["A"].width = 18
    ws.column_dimensions["B"].width = 50
    thin = Side(style="thin", color="B0B7C3")
    for name, fn in REPORTS.items():
        if only and name not in only and not any(ALIASES.get(o) == name for o in only):
            continue
        hdr, rows = fn(p, parts)
        sh = wb.create_sheet(name.replace("/", "-").replace("(", "").replace(")", "")[:31])
        sh.append(hdr)
        for row in rows:
            sh.append(list(row))
        for c in range(1, len(hdr) + 1):
            cell = sh.cell(1, c)
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor=navy)
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            width = max([len(str(hdr[c - 1]))] + [len(str(rw[c - 1])) for rw in rows] + [6])
            sh.column_dimensions[get_column_letter(c)].width = min(60, width + 2)
        for row in sh.iter_rows(min_row=1, max_row=len(rows) + 1, max_col=len(hdr)):
            for cell in row:
                cell.border = Border(top=thin, bottom=thin, left=thin, right=thin)
        sh.freeze_panes = "A2"
        sh.auto_filter.ref = sh.dimensions
        if name == "Cable schedule":
            from openpyxl.styles import PatternFill as PF
            keys = [k for k, _, _ in CABLE_FIELDS]
            ci = keys.index("check") + 1
            for rr in range(2, len(rows) + 2):
                v = sh.cell(rr, ci).value
                if v:
                    sh.cell(rr, ci).fill = PF("solid", fgColor="D4EDDA" if v == "OK" else "F8D7DA")
    wb.save(path)


def export_csv(hdr, rows, path):
    import csv
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(hdr)
        w.writerows(rows)
''')

# ====================================================================================================
# MODULE secad.samples
# ====================================================================================================
_SOURCES['secad.samples'] = (False, r'''"""Demo marine project used by File > New from example (and the tests)."""
from . import engine
from .model import Project, Page, Wire, Text, new_cable


def _end(e):
    if isinstance(e, tuple) and len(e) == 2 and not isinstance(e[0], (int, float)):
        return {"dev": e[0].id, "pin": e[1]}
    return {"x": float(e[0]), "y": float(e[1])}


def build_demo():
    p = Project()
    p.info.update(name="Sunreef 80 Power — Electrical", hull="DEMO-01", customer="Demo owner",
                  yacht_model="Sunreef 80 Power", description="Demo project: DC distribution, bilge, shore power, motor starter",
                  drawn_by="M. Asim", checked_by="", revision="A")

    def page(title, func, loc):
        pg = Page(title=title, func=func, loc=loc)
        p.pages.append(pg)
        return pg

    def dev(sym, pg, x, y, rot=0, tag=None, desc="", part="", man="", **props):
        d = engine.create_device(p, sym, pg.id, x, y, rot)
        if tag:
            d.tag = tag
            engine.on_tag_changed(p, d)
        d.description = desc
        d.part_no, d.manufacturer = part, man
        for k, v in props.items():
            d.props[k.replace("_", " ")] = v
        return d

    def wire(pg, a, b, pts=(), cable="", core="", csa="", colour=""):
        w = Wire(page=pg.id, a=_end(a), b=_end(b), pts=[list(x) for x in pts],
                 cable=cable, core=core, csa=csa, colour=colour)
        p.wires.append(w)
        return w

    # ------------------------------------------------------------ page 1: DC distribution
    p1 = page("24 V DC distribution", "PWR", "ER")
    g1 = dev("battery", p1, 40, 100, desc="House battery bank")
    q1 = dev("battery_switch", p1, 40, 70, desc="House main switch")
    wire(p1, (q1, "2"), (g1, "+"), csa="95", colour="RD")
    z1 = dev("potential", p1, 40, 130, Potential="0V")
    wire(p1, (g1, "-"), (z1, "1"), csa="95", colour="BK")
    bus = wire(p1, (q1, "1"), (330, 50), pts=[(40, 50)], csa="95", colour="RD")
    loads = [
        (100, "breaker_1p", "Bilge pump", "2CDS251001R0164", "ABB", "16 A"),
        (160, "breaker_1p", "Navigation lights", "2CDS251001R0104", "ABB", "10 A"),
        (220, "breaker_1p", "Control supply +24V", "2CDS251001R0104", "ABB", "10 A"),
        (290, "breaker_1p", "Inverter/charger", "", "", "250 A"),
    ]
    brk = []
    for x, sym, desc, part, man, rating in loads:
        q = dev(sym, p1, x, 60, desc=desc, part=part, man=man, Rating=rating)
        wire(p1, (x, 50), (q, "1"), colour="RD")
        brk.append(q)
    m1 = dev("pump_dc", p1, 100, 95, desc="Bilge pump ER")
    wire(p1, (brk[0], "2"), (m1, "+"), cable="-W1", core="1", csa="10", colour="RD")
    z2 = dev("potential", p1, 100, 130, Potential="0V")
    wire(p1, (m1, "-"), (z2, "1"), cable="-W1", core="2", csa="10", colour="BK")
    e1 = dev("nav_light", p1, 160, 95, desc="Masthead light")
    wire(p1, (brk[1], "2"), (e1, "1"), cable="-W2", core="1", csa="1.5")
    z3 = dev("potential", p1, 160, 130, Potential="0V")
    wire(p1, (e1, "2"), (z3, "1"), cable="-W2", core="2", csa="1.5")
    c24 = dev("potential", p1, 220, 95, Potential="+24V")
    wire(p1, (brk[2], "2"), (c24, "1"))
    u1 = dev("inverter", p1, 300, 95, desc="Inverter/charger 5 kVA")
    wire(p1, (brk[3], "2"), (u1, "+"), cable="-W3", core="1", csa="95", colour="RD")
    z4 = dev("potential", p1, 310, 85, rot=180, Potential="0V")
    wire(p1, (u1, "-"), (z4, "1"), cable="-W3", core="2", csa="95", colour="BK")
    p.texts.append(Text(page=p1.id, x=200, y=200, text="Main DC busbar 24 V — cables per ISO 13297", size=3.5))

    # ------------------------------------------------------------ page 2: bilge control
    p2 = page("Bilge pump control", "BLG", "ER")
    k1 = dev("coil", p2, 60, 95, tag="-K1", desc="Bilge pump relay", part="40.52.9.024.0000", man="Finder")
    s24 = dev("potential", p2, 40, 30, rot=180, Potential="+24V")
    wire(p2, (s24, "1"), (300, 30))
    x1 = dev("terminal", p2, 60, 35, tag="-X1", part="3044076", man="Phoenix Contact")
    wire(p2, (60, 30), (x1, "1"))
    b1 = dev("float_switch", p2, 60, 50, desc="Bilge float switch ER")
    wire(p2, (x1, "2"), (b1, "a"), cable="-W10", core="1")
    x2 = dev("terminal", p2, 60, 75, tag="-X1", part="3044076", man="Phoenix Contact")
    wire(p2, (b1, "b"), (x2, "1"), cable="-W10", core="2")
    wire(p2, (x2, "2"), (k1, "A1"))
    s1 = dev("pb_no", p2, 120, 45, desc="Manual pump run")
    wire(p2, (120, 30), (s1, "a"))
    wire(p2, (s1, "b"), (60, 90))
    z = dev("potential", p2, 60, 125, Potential="0V")
    wire(p2, (k1, "A2"), (z, "1"))
    c1 = dev("contact_no", p2, 180, 45, tag="-K1")
    wire(p2, (180, 30), (c1, "a"))
    h1 = dev("lamp", p2, 180, 80, desc="Bilge pump running", part="XB4BVB3", man="Schneider Electric")
    wire(p2, (c1, "b"), (h1, "X1"))
    z = dev("potential", p2, 180, 110, Potential="0V")
    wire(p2, (h1, "X2"), (z, "1"))
    c2 = dev("contact_no", p2, 240, 45, tag="-K1")
    wire(p2, (240, 30), (c2, "a"))
    di1 = dev("plc_di", p2, 240, 80, tag="-A1", Signal="Bilge pump running")
    wire(p2, (c2, "b"), (di1, "1"))
    b2 = dev("float_switch", p2, 300, 45, desc="Bilge high level alarm")
    wire(p2, (300, 30), (b2, "a"))
    di2 = dev("plc_di", p2, 300, 80, tag="-A1", Signal="Bilge high level")
    wire(p2, (b2, "b"), (di2, "1"))
    a1 = dev("plc_module", p2, 370, 150, tag="-A1", desc="Alarm & monitoring PLC",
             part="6ES7214-1AG40-0XB0", man="Siemens")
    s = dev("potential", p2, 360, 140, rot=180, Potential="+24V")
    wire(p2, (s, "1"), (a1, "L+"))
    s = dev("potential", p2, 380, 140, rot=180, Potential="0V")
    wire(p2, (s, "1"), (a1, "M"))

    # ------------------------------------------------------------ page 3: shore power
    p3 = page("Shore power inlet", "SHP", "ER")
    x3 = dev("shore_inlet", p3, 40, 40, desc="Shore inlet 63 A")
    q6 = dev("breaker_2p", p3, 40, 80, desc="Shore main breaker", Rating="63 A")
    wire(p3, (x3, "L"), (q6, "1"), cable="-W4", core="BN", csa="25")
    wire(p3, (x3, "N"), (q6, "3"), cable="-W4", core="BU", csa="25")
    f1 = dev("galv_iso", p3, 60, 70, desc="Galvanic isolator")
    wire(p3, (x3, "PE"), (f1, "1"), cable="-W4", core="GNYE", csa="25")
    pe = dev("pe", p3, 60, 100)
    wire(p3, (f1, "2"), (pe, "1"))
    t1 = dev("transformer", p3, 40, 120, desc="Isolation transformer", Power="16 kVA")
    wire(p3, (q6, "2"), (t1, "P"))
    s = dev("potential", p3, 40, 155, Potential="AC-IN L")
    wire(p3, (t1, "S"), (s, "1"))
    s = dev("potential", p3, 50, 110, Potential="AC-IN N")
    wire(p3, (q6, "4"), (s, "1"))

    # ------------------------------------------------------------ page 4: motor starter
    p4 = page("Watermaker HP pump starter", "WM", "ER")
    for i, ph in enumerate(("L1", "L2", "L3")):
        s = dev("potential", p4, 60 + 10 * i, 30, rot=180, Potential=ph)
    q7 = dev("breaker_3p", p4, 60, 40, desc="Watermaker motor protection", Rating="10 A",
             part="2CDS253001R0254", man="ABB")
    for i, pin in enumerate(("1", "3", "5")):
        wire(p4, (60 + 10 * i, 30), (q7, pin))
    k2 = dev("coil", p4, 200, 100, tag="-K2", desc="Watermaker contactor", part="LC1D09BD", man="Schneider Electric")
    dev("contactor_main3", p4, 60, 60, tag="-K2")
    dev("motor_3ph", p4, 60, 80, desc="Watermaker HP pump", Power="4 kW")
    s = dev("potential", p4, 200, 30, rot=180, Potential="+24V")
    s2 = dev("estop", p4, 200, 40, desc="Emergency stop")
    wire(p4, (s, "1"), (s2, "a"))
    s3 = dev("pb_no", p4, 200, 70, desc="Start")
    wire(p4, (s2, "b"), (s3, "a"))
    hold = dev("contact_no", p4, 240, 70, tag="-K2")
    wire(p4, (hold, "a"), (200, 65))
    wire(p4, (s3, "b"), (k2, "A1"))
    wire(p4, (hold, "b"), (200, 95))
    z = dev("potential", p4, 200, 130, Potential="0V")
    wire(p4, (k2, "A2"), (z, "1"))
    run = dev("contact_no", p4, 300, 70, tag="-K2")
    s = dev("potential", p4, 300, 60, rot=180, Potential="+24V")
    wire(p4, (s, "1"), (run, "a"))
    lamp = dev("lamp", p4, 300, 100, desc="Watermaker running", Colour="green")
    wire(p4, (run, "b"), (lamp, "X1"))
    z = dev("potential", p4, 300, 130, Potential="0V")
    wire(p4, (lamp, "X2"), (z, "1"))

    # ------------------------------------------------------------ cable schedule
    def cable(tag, **kw):
        c = new_cable(tag)
        c.update({k: str(v) for k, v in kw.items()})
        p.cables.append(c)

    cable("-W1", type="Tinned Cu marine 2×10", cores="2", csa="10", length="12", voltage="24", current="15",
          from_loc="Main DC panel", to_loc="Engine room bilge", route="Port hull, tray T2", gland="M25", status="Pulled")
    cable("-W2", type="Tinned Cu marine 2×1.5", cores="2", csa="1.5", length="18", voltage="24", current="1",
          from_loc="Main DC panel", to_loc="Mast", route="Flybridge conduit", gland="M16", status="Planned")
    cable("-W3", type="Tinned Cu battery 1×95", cores="1", csa="95", length="3", voltage="24", current="200",
          from_loc="Main DC panel", to_loc="Inverter locker", route="ER stbd", gland="M40", status="Terminated")
    cable("-W4", type="H07RN-F 3G25", cores="3", csa="25", length="10", voltage="230", current="63",
          from_loc="Shore inlet aft", to_loc="AC main panel", route="Aft lazarette", gland="M32", status="Tested",
          limit="3")
    cable("-W10", type="Marine control 2×1.0", cores="2", csa="1", length="8", voltage="24", current="0.1",
          from_loc="Bilge panel", to_loc="Bilge ER", route="Port hull", gland="M16", status="Planned")
    cable("-W11", type="Tinned Cu marine 2×70", cores="2", csa="70", length="25", voltage="24", current="250",
          from_loc="Main DC panel", to_loc="Bow thruster", to_dev="-M10", route="Stbd hull, tray T1", gland="M40",
          status="Planned", limit="10", notes="Bow thruster supply")
    p.settings["structure"] = {"=PWR": "24 V DC power distribution", "=BLG": "Bilge system",
                               "=SHP": "Shore power", "=WM": "Watermaker", "+ER": "Engine room"}
    p.revisions = [{"rev": "A", "date": p.info["date"], "text": "First issue", "by": "M. Asim"}]
    return p
''')

# ====================================================================================================
# MODULE secad.symbols
# ====================================================================================================
_SOURCES['secad.symbols'] = (False, r'''"""Symbol library (IEC 60617 style + marine).

Coordinates are millimetres, y grows downward. Primitives:
  ("L", x1, y1, x2, y2)            line
  ("D", x1, y1, x2, y2)            dashed line (mechanical link)
  ("R", x, y, w, h)                rectangle
  ("C", cx, cy, r)                 circle
  ("A", x, y, w, h, start, span)   arc (degrees, Qt convention)
  ("P", [(x, y), ...], filled)     polygon
  ("T", x, y, text, size)          centred text
Pins: (id, x, y, default_label)
Roles:
  main      - a real device (coil, breaker, motor...) -> BOM
  aux       - contact belonging to a main device with the same tag (cross-referenced)
  terminal  - terminal of a strip (-X1:1, -X1:2 ...)
  channel   - PLC I/O channel belonging to a PLC module
  link      - potential / interruption point (same name => same net)
"""
from dataclasses import dataclass, field


@dataclass
class SymbolDef:
    key: str
    name: str
    category: str
    prefix: str
    prims: list
    pins: list
    role: str = "main"
    bom: bool = True
    has_contacts: bool = False
    aux_kind: str = ""
    props: dict = field(default_factory=dict)
    keywords: str = ""
    tag_anchor: tuple = (-6, 10)
    show_prop: str = ""
    description: str = ""


LIB = {}
CATEGORIES = []


def add(sym):
    LIB[sym.key] = sym
    if sym.category not in CATEGORIES:
        CATEGORIES.append(sym.category)


# ---------------------------------------------------------------- helpers
def _no(x=0):
    return [("L", x, 0, x, 6), ("L", x, 14, x, 20), ("L", x, 14, x - 4.5, 6)]


def _nc(x=0):
    return [("L", x, 0, x, 6), ("L", x, 6, x + 3.5, 6), ("L", x, 14, x, 20), ("L", x, 14, x + 4, 5)]


def _breaker_pole(x=0):
    return _no(x) + [("L", x - 1.2, 4.8, x + 1.2, 7.2), ("L", x - 1.2, 7.2, x + 1.2, 4.8)]


def _box(w=30, h=20, top=5):
    return [("R", -w / 2, top, w, h)]


# ================================================================ POWER
add(SymbolDef("breaker_1p", "Circuit breaker 1-pole", "Power distribution", "Q",
              _breaker_pole() + [("D", -2.25, 10, -8, 10), ("R", -10, 8.5, 2, 3)],
              [("1", 0, 0, "1"), ("2", 0, 20, "2")],
              props={"Rating": "10 A", "Curve": "C"}, show_prop="Rating",
              keywords="mcb cb protection", tag_anchor=(-11, 10)))
add(SymbolDef("breaker_2p", "Circuit breaker 2-pole (DC)", "Power distribution", "Q",
              _breaker_pole(0) + _breaker_pole(10) + [("D", -2.25, 10, 7.75, 10), ("T", 15, 10, "DC", 2.2)],
              [("1", 0, 0, "1"), ("2", 0, 20, "2"), ("3", 10, 0, "3"), ("4", 10, 20, "4")],
              props={"Rating": "16 A", "Curve": "C"}, show_prop="Rating", keywords="mcb dc double pole"))
add(SymbolDef("breaker_3p", "Circuit breaker 3-pole", "Power distribution", "Q",
              _breaker_pole(0) + _breaker_pole(10) + _breaker_pole(20) + [("D", -2.25, 10, 17.75, 10)],
              [("1", 0, 0, "1"), ("2", 0, 20, "2"), ("3", 10, 0, "3"), ("4", 10, 20, "4"),
               ("5", 20, 0, "5"), ("6", 20, 20, "6")],
              props={"Rating": "25 A", "Curve": "C"}, show_prop="Rating", keywords="mcb mccb three phase"))
add(SymbolDef("fuse", "Fuse", "Power distribution", "F",
              [("L", 0, 0, 0, 20), ("R", -2, 5, 4, 10)],
              [("1", 0, 0, "1"), ("2", 0, 20, "2")],
              props={"Rating": "6 A"}, show_prop="Rating", keywords="fuse protection"))
add(SymbolDef("switch_disc", "Disconnector / isolator", "Power distribution", "Q",
              _no() + [("L", -1.5, 6, 1.5, 6), ("D", -2.25, 10, -8, 10), ("L", -8, 7.5, -8, 12.5)],
              [("1", 0, 0, "1"), ("2", 0, 20, "2")],
              props={"Rating": "63 A"}, show_prop="Rating", keywords="isolator switch main",
              tag_anchor=(-10, 10)))
add(SymbolDef("transformer", "Transformer 1-phase", "Power distribution", "T",
              [("L", 0, 0, 0, 5), ("C", 0, 10, 5), ("C", 0, 16, 5), ("L", 0, 21, 0, 25)],
              [("P", 0, 0, "P"), ("S", 0, 25, "S")],
              props={"Power": "3.5 kVA", "Ratio": "230/230 V"}, show_prop="Power",
              keywords="isolation transformer", tag_anchor=(-7, 12)))
add(SymbolDef("motor_3ph", "Motor 3~", "Power distribution", "M",
              [("L", 0, 0, 0, 4), ("L", 0, 4, 5.05, 10.05), ("L", 10, 0, 10, 8),
               ("L", 20, 0, 20, 4), ("L", 20, 4, 14.95, 10.05), ("C", 10, 15, 7),
               ("T", 10, 13.5, "M", 4), ("T", 10, 18.5, "3~", 2.5)],
              [("U", 0, 0, "U"), ("V", 10, 0, "V"), ("W", 20, 0, "W")],
              props={"Power": "2.2 kW"}, show_prop="Power", keywords="motor pump fan three phase",
              tag_anchor=(-2, 15)))
add(SymbolDef("generator_3ph", "Generator 3~", "Marine power", "G",
              [("L", 0, 0, 0, 4), ("L", 0, 4, 5.05, 10.05), ("L", 10, 0, 10, 8),
               ("L", 20, 0, 20, 4), ("L", 20, 4, 14.95, 10.05), ("C", 10, 15, 7),
               ("T", 10, 13.5, "G", 4), ("T", 10, 18.5, "3~", 2.5)],
              [("U", 0, 0, "L1"), ("V", 10, 0, "L2"), ("W", 20, 0, "L3")],
              props={"Power": "22 kW"}, show_prop="Power", keywords="genset generator diesel",
              tag_anchor=(-2, 15)))

# ================================================================ CONTROL
add(SymbolDef("coil", "Relay / contactor coil", "Control", "K",
              [("L", 0, 0, 0, 6), ("R", -5, 6, 10, 8), ("L", 0, 14, 0, 20)],
              [("A1", 0, 0, "A1"), ("A2", 0, 20, "A2")],
              has_contacts=True, props={"Coil voltage": "24 V DC"}, show_prop="Coil voltage",
              keywords="relay contactor coil", tag_anchor=(-7, 10)))
add(SymbolDef("coil_timer", "Timer relay coil (on-delay)", "Control", "K",
              [("L", 0, 0, 0, 6), ("R", -5, 6, 10, 8), ("L", -2, 6, -2, 14),
               ("L", -5, 6, -2, 14), ("L", -5, 14, -2, 6), ("L", 0, 14, 0, 20)],
              [("A1", 0, 0, "A1"), ("A2", 0, 20, "A2")],
              has_contacts=True, props={"Coil voltage": "24 V DC", "Time": "5 s"}, show_prop="Time",
              keywords="timer delay relay", tag_anchor=(-7, 10)))
add(SymbolDef("contact_no", "Contact NO (normally open)", "Control", "K", _no(),
              [("a", 0, 0, "13"), ("b", 0, 20, "14")], role="aux", bom=False, aux_kind="NO",
              keywords="contact normally open aux relay"))
add(SymbolDef("contact_nc", "Contact NC (normally closed)", "Control", "K", _nc(),
              [("a", 0, 0, "11"), ("b", 0, 20, "12")], role="aux", bom=False, aux_kind="NC",
              keywords="contact normally closed aux relay"))
add(SymbolDef("contact_co", "Changeover contact", "Control", "K",
              [("L", 0, 20, 0, 14), ("L", 0, 14, -4.5, 6.5), ("L", -5, 0, -5, 7), ("L", 5, 0, 5, 6)],
              [("nc", -5, 0, "12"), ("no", 5, 0, "14"), ("c", 0, 20, "11")],
              role="aux", bom=False, aux_kind="CO", keywords="changeover contact relay",
              tag_anchor=(-8, 12)))
add(SymbolDef("contactor_main3", "Contactor main contacts 3-pole", "Control", "K",
              sum([_no(x) + [("A", x - 1.5, 4.5, 3, 3, 0, 180)] for x in (0, 10, 20)], [])
              + [("D", -2.25, 10, 17.75, 10)],
              [("1", 0, 0, "1"), ("2", 0, 20, "2"), ("3", 10, 0, "3"), ("4", 10, 20, "4"),
               ("5", 20, 0, "5"), ("6", 20, 20, "6")],
              role="aux", bom=False, aux_kind="MAIN", keywords="contactor power contacts"))
add(SymbolDef("pb_no", "Push-button NO", "Control", "S",
              _no() + [("D", -2.25, 10, -8, 10), ("L", -8, 7.5, -8, 12.5)],
              [("a", 0, 0, "13"), ("b", 0, 20, "14")], keywords="push button start",
              tag_anchor=(-10, 10)))
add(SymbolDef("pb_nc", "Push-button NC", "Control", "S",
              _nc() + [("D", 2, 9.5, -8, 9.5), ("L", -8, 7, -8, 12)],
              [("a", 0, 0, "11"), ("b", 0, 20, "12")], keywords="push button stop",
              tag_anchor=(-10, 10)))
add(SymbolDef("estop", "Emergency stop", "Control", "S",
              _nc() + [("D", 2, 9.5, -9, 9.5), ("L", -9, 6, -9, 13), ("A", -13, 5.5, 8, 8, 90, 180)],
              [("a", 0, 0, "11"), ("b", 0, 20, "12")], keywords="emergency stop mushroom",
              tag_anchor=(-15, 10)))
add(SymbolDef("selector", "Selector switch", "Control", "S",
              _no() + [("D", -2.25, 10, -8, 10), ("L", -8, 7, -8, 13), ("L", -8, 7, -10, 7),
                       ("L", -8, 13, -6, 13)],
              [("a", 0, 0, "13"), ("b", 0, 20, "14")], keywords="selector rotary switch hand auto",
              tag_anchor=(-11, 10)))
add(SymbolDef("lamp", "Indicator lamp", "Control", "P",
              [("L", 0, 0, 0, 6), ("C", 0, 10, 4), ("L", 0, 14, 0, 20),
               ("L", -2.83, 7.17, 2.83, 12.83), ("L", -2.83, 12.83, 2.83, 7.17)],
              [("X1", 0, 0, "X1"), ("X2", 0, 20, "X2")], props={"Colour": "green"},
              show_prop="Colour", keywords="lamp indicator pilot light"))
add(SymbolDef("buzzer", "Buzzer / horn", "Control", "P",
              [("L", 0, 0, 0, 10), ("L", -4, 10, 4, 10), ("A", -4, 6, 8, 8, 0, -180), ("L", 0, 14, 0, 20)],
              [("1", 0, 0, "1"), ("2", 0, 20, "2")], keywords="buzzer horn alarm siren"))
add(SymbolDef("resistor", "Resistor", "Control", "R",
              [("L", 0, 0, 0, 5), ("R", -2, 5, 4, 10), ("L", 0, 15, 0, 20)],
              [("1", 0, 0, "1"), ("2", 0, 20, "2")], props={"Value": "1 kΩ"}, show_prop="Value",
              keywords="resistor"))
add(SymbolDef("diode", "Diode", "Control", "R",
              [("L", 0, 0, 0, 7), ("P", [(-3, 7), (3, 7), (0, 12)], True), ("L", -3, 12, 3, 12),
               ("L", 0, 12, 0, 20)],
              [("A", 0, 0, "A"), ("K", 0, 20, "K")], keywords="diode freewheel"))
add(SymbolDef("terminal", "Terminal", "Terminals & potentials", "X",
              [("L", 0, 0, 0, 3.8), ("C", 0, 5, 1.2), ("L", 0, 6.2, 0, 10)],
              [("1", 0, 0, "1"), ("2", 0, 10, "2")], role="terminal",
              props={"Terminal": "1"}, keywords="terminal strip clamp", tag_anchor=(-2.5, 5)))
add(SymbolDef("potential", "Potential / interruption point", "Terminals & potentials", "",
              [("L", 0, 0, 0, 3), ("P", [(-2, 3), (2, 3), (0, 6)], True)],
              [("1", 0, 0, "")], role="link", bom=False, props={"Potential": "+24V"},
              keywords="potential interruption point rail net off page link +24v 0v"))
add(SymbolDef("pe", "Protective earth (PE)", "Terminals & potentials", "",
              [("L", 0, 0, 0, 5), ("L", -4, 5, 4, 5), ("L", -2.5, 6.5, 2.5, 6.5), ("L", -1, 8, 1, 8)],
              [("1", 0, 0, "")], role="link", bom=False, props={"Potential": "PE"},
              keywords="earth ground pe protective"))
add(SymbolDef("bond", "Hull bonding", "Terminals & potentials", "",
              [("L", 0, 0, 0, 5), ("L", -4, 5, 4, 5), ("L", -4, 5, -6, 8), ("L", 0, 5, -2, 8), ("L", 4, 5, 2, 8)],
              [("1", 0, 0, "")], role="link", bom=False, props={"Potential": "BOND"},
              keywords="bonding hull chassis anode"))

# ================================================================ PLC
for _k, _lbl, _desc in (("di", "DI", "PLC digital input"), ("do", "DO", "PLC digital output"),
                        ("ai", "AI", "PLC analog input"), ("ao", "AO", "PLC analog output")):
    add(SymbolDef("plc_" + _k, _desc, "PLC / automation", "A",
                  [("L", 0, 0, 0, 5), ("R", -7.5, 5, 15, 10), ("T", 0, 8, _lbl, 2.5)],
                  [("1", 0, 0, "")], role="channel", bom=False,
                  props={"Address": "", "Signal": ""}, keywords="plc io " + _desc.lower(),
                  tag_anchor=(-9, 10), aux_kind=_lbl))
add(SymbolDef("plc_module", "PLC / I/O module", "PLC / automation", "A",
              _box() + [("L", -10, 0, -10, 5), ("L", 10, 0, 10, 5), ("T", 0, 15, "PLC", 4)],
              [("L+", -10, 0, "L+"), ("M", 10, 0, "M")], keywords="plc controller io module",
              tag_anchor=(-17, 15)))
add(SymbolDef("blackbox", "Generic device (black box)", "PLC / automation", "A",
              _box() + [("L", -10, 0, -10, 5), ("L", 10, 0, 10, 5), ("L", -10, 25, -10, 30),
                        ("L", 10, 25, 10, 30)],
              [("1", -10, 0, "1"), ("2", 10, 0, "2"), ("3", -10, 30, "3"), ("4", 10, 30, "4")],
              keywords="device box generic panel unit", tag_anchor=(-17, 15)))
add(SymbolDef("nmea2000", "NMEA 2000 device", "PLC / automation", "A",
              [("L", 0, 0, 0, 5), ("R", -10, 5, 20, 10), ("T", 0, 10, "N2K", 3)],
              [("N2K", 0, 0, "N2K")], keywords="nmea 2000 n2k can network instrument",
              tag_anchor=(-12, 10)))

# ================================================================ SENSORS
add(SymbolDef("float_switch", "Level / float switch", "Sensors", "B",
              _no() + [("D", -2.25, 10, -8, 10), ("L", -8, 10, -8, 14), ("C", -8, 15.5, 1.5)],
              [("a", 0, 0, "1"), ("b", 0, 20, "2")], keywords="float level bilge switch",
              tag_anchor=(-11, 9)))
add(SymbolDef("pressure_switch", "Pressure switch", "Sensors", "B",
              _no() + [("D", -2.25, 10, -8, 10), ("R", -12, 8, 4, 4), ("T", -10, 10, "P", 2.5)],
              [("a", 0, 0, "1"), ("b", 0, 20, "2")], keywords="pressure switch oil",
              tag_anchor=(-13, 6)))
add(SymbolDef("temp_sensor", "Temperature sensor (PT100)", "Sensors", "B",
              [("L", 0, 0, 0, 5), ("R", -2.5, 5, 5, 10), ("L", -4, 14, 4, 6), ("L", 0, 15, 0, 20),
               ("T", 6, 10, "θ", 3)],
              [("1", 0, 0, "1"), ("2", 0, 20, "2")], props={"Range": "0-150 °C"},
              keywords="temperature pt100 sensor rtd"))
add(SymbolDef("shunt", "Battery shunt", "Sensors", "B",
              [("L", 0, 0, 0, 5), ("R", -2, 5, 4, 10), ("L", 0, 15, 0, 20),
               ("L", 2, 7, 5, 7), ("L", 2, 13, 5, 13)],
              [("1", 0, 0, "1"), ("2", 0, 20, "2")], props={"Rating": "500 A / 50 mV"},
              show_prop="Rating", keywords="shunt battery monitor current"))
add(SymbolDef("ammeter", "Ammeter", "Sensors", "P",
              [("L", 0, 0, 0, 5.5), ("C", 0, 10, 4.5), ("T", 0, 10, "A", 4), ("L", 0, 14.5, 0, 20)],
              [("1", 0, 0, "1"), ("2", 0, 20, "2")], keywords="ammeter meter current"))
add(SymbolDef("voltmeter", "Voltmeter", "Sensors", "P",
              [("L", 0, 0, 0, 5.5), ("C", 0, 10, 4.5), ("T", 0, 10, "V", 4), ("L", 0, 14.5, 0, 20)],
              [("1", 0, 0, "1"), ("2", 0, 20, "2")], keywords="voltmeter meter voltage"))

# ================================================================ MARINE
add(SymbolDef("battery", "Battery bank", "Marine power", "G",
              [("L", 0, 0, 0, 8), ("L", -5, 8, 5, 8), ("L", -2.5, 10, 2.5, 10), ("L", -5, 12, 5, 12),
               ("L", -2.5, 14, 2.5, 14), ("L", 0, 14, 0, 20), ("T", 6, 5, "+", 3), ("T", 6, 16, "−", 3)],
              [("+", 0, 0, "+"), ("-", 0, 20, "−")],
              props={"Voltage": "24 V DC", "Capacity": "800 Ah", "Chemistry": "LiFePO4"},
              show_prop="Capacity", keywords="battery bank house start lithium agm", tag_anchor=(-7, 11)))
add(SymbolDef("battery_switch", "Battery switch", "Marine power", "Q",
              _no() + [("D", -2.25, 10, -8, 10), ("C", -10, 10, 2)],
              [("1", 0, 0, "1"), ("2", 0, 20, "2")], props={"Rating": "300 A"}, show_prop="Rating",
              keywords="battery switch isolator main", tag_anchor=(-13, 10)))
add(SymbolDef("shore_inlet", "Shore power inlet", "Marine power", "X",
              [("R", -5, 0, 30, 12), ("C", 0, 6, 1.5), ("C", 10, 6, 1.5), ("C", 20, 6, 1.5),
               ("L", 0, 12, 0, 20), ("L", 10, 12, 10, 20), ("L", 20, 12, 20, 20),
               ("T", 10, -2.5, "SHORE POWER", 2.2)],
              [("L", 0, 20, "L"), ("N", 10, 20, "N"), ("PE", 20, 20, "PE")],
              props={"Rating": "63 A 230 V"}, show_prop="Rating", keywords="shore power inlet socket",
              tag_anchor=(-7, 6)))
add(SymbolDef("inverter", "Inverter / charger", "Marine power", "U",
              _box() + [("L", -15, 25, 15, 5), ("T", -8, 11, "=", 4), ("T", 8, 19, "~", 4),
                        ("L", -10, 0, -10, 5), ("L", 10, 0, 10, 5), ("L", -10, 25, -10, 30),
                        ("L", 10, 25, 10, 30)],
              [("+", -10, 0, "+"), ("-", 10, 0, "−"), ("L", -10, 30, "L"), ("N", 10, 30, "N")],
              props={"Power": "5000 VA"}, show_prop="Power", keywords="inverter charger multiplus quattro",
              tag_anchor=(-17, 15)))
add(SymbolDef("dcdc", "DC-DC converter", "Marine power", "U",
              _box() + [("L", -15, 25, 15, 5), ("T", -8, 11, "=", 4), ("T", 8, 19, "=", 4),
                        ("L", -10, 0, -10, 5), ("L", 10, 0, 10, 5), ("L", -10, 25, -10, 30),
                        ("L", 10, 25, 10, 30)],
              [("+i", -10, 0, "+IN"), ("-i", 10, 0, "−IN"), ("+o", -10, 30, "+OUT"), ("-o", 10, 30, "−OUT")],
              props={"Output": "24/12 V 30 A"}, show_prop="Output", keywords="dc dc converter orion",
              tag_anchor=(-17, 15)))
add(SymbolDef("solar", "Solar panel", "Marine power", "G",
              [("R", -10, 5, 20, 12), ("L", -10, 11, 10, 11), ("L", 0, 5, 0, 17),
               ("L", -15, 0, -11, 3), ("L", -13, -1, -9, 2), ("T", 0, 2, "PV", 2.5),
               ("L", -5, 17, -5, 25), ("L", 5, 17, 5, 25)],
              [("+", -5, 25, "+"), ("-", 5, 25, "−")], props={"Power": "400 Wp"}, show_prop="Power",
              keywords="solar pv panel", tag_anchor=(-12, 12)))
add(SymbolDef("galv_iso", "Galvanic isolator", "Marine power", "F",
              [("L", 0, 0, 0, 5), ("R", -5, 5, 10, 10), ("T", 0, 10, "GI", 3), ("L", 0, 15, 0, 20)],
              [("1", 0, 0, "1"), ("2", 0, 20, "2")], keywords="galvanic isolator shore earth"))
add(SymbolDef("motor_dc", "Motor DC", "Marine power", "M",
              [("L", 0, 0, 0, 6), ("C", 0, 12.5, 6.5), ("T", 0, 11.5, "M", 4), ("T", 0, 16, "=", 2.5),
               ("L", 0, 19, 0, 25)],
              [("+", 0, 0, "+"), ("-", 0, 25, "−")], props={"Power": "0.5 kW"}, show_prop="Power",
              keywords="motor dc windlass thruster winch", tag_anchor=(-8, 12)))
add(SymbolDef("pump_dc", "Pump DC (bilge / fresh water)", "Marine power", "M",
              [("L", 0, 0, 0, 6), ("C", 0, 12.5, 6.5), ("P", [(-5.6, 15.75), (5.6, 15.75), (0, 6)], False),
               ("L", 0, 19, 0, 25)],
              [("+", 0, 0, "+"), ("-", 0, 25, "−")], props={"Flow": "3700 GPH"}, show_prop="Flow",
              keywords="pump bilge water dc", tag_anchor=(-8, 12)))
add(SymbolDef("nav_light", "Navigation light", "Marine power", "E",
              [("L", 0, 0, 0, 6), ("C", 0, 10, 4), ("L", 0, 14, 0, 20),
               ("L", -2.83, 7.17, 2.83, 12.83), ("L", -2.83, 12.83, 2.83, 7.17), ("T", 7, 10, "NAV", 2)],
              [("1", 0, 0, "+"), ("2", 0, 20, "−")], props={"Sector": "masthead"}, show_prop="Sector",
              keywords="navigation light nav anchor masthead"))
add(SymbolDef("light", "Light fitting", "Marine power", "E",
              [("L", 0, 0, 0, 6), ("C", 0, 10, 4), ("L", 0, 14, 0, 20),
               ("L", -2.83, 7.17, 2.83, 12.83), ("L", -2.83, 12.83, 2.83, 7.17)],
              [("1", 0, 0, "+"), ("2", 0, 20, "−")], props={"Power": "10 W"}, show_prop="Power",
              keywords="light lamp led cabin"))


# ================================================================ v2 additions
def _thermal(x):
    return [("L", x, 0, x, 6), ("L", x, 6, x, 8), ("L", x, 8, x + 2, 8), ("L", x + 2, 8, x + 2, 12),
            ("L", x + 2, 12, x, 12), ("L", x, 12, x, 14), ("L", x, 14, x, 20)]


add(SymbolDef("overload_3p", "Thermal overload relay 3-pole", "Power distribution", "F",
              _thermal(0) + _thermal(10) + _thermal(20) + [("R", -3, 6, 27, 8), ("D", -3, 10, -8, 10)],
              [("1", 0, 0, "1"), ("2", 0, 20, "2"), ("3", 10, 0, "3"), ("4", 10, 20, "4"),
               ("5", 20, 0, "5"), ("6", 20, 20, "6")],
              has_contacts=True, props={"Setting": "4-6 A"}, show_prop="Setting",
              keywords="overload thermal relay lrd motor protection", tag_anchor=(-9, 10)))
add(SymbolDef("motor_cb_3p", "Motor protection breaker 3-pole", "Power distribution", "Q",
              _breaker_pole(0) + _breaker_pole(10) + _breaker_pole(20) +
              [("D", -2.25, 10, 17.75, 10), ("D", -2.25, 10, -8, 10), ("R", -10, 8.5, 2, 3),
               ("L", -13, 8, -13, 10), ("L", -13, 10, -11, 10), ("L", -11, 10, -11, 12)],
              [("1", 0, 0, "1"), ("2", 0, 20, "2"), ("3", 10, 0, "3"), ("4", 10, 20, "4"),
               ("5", 20, 0, "5"), ("6", 20, 20, "6")],
              has_contacts=True, props={"Setting": "4-6.3 A"}, show_prop="Setting",
              keywords="motor protection breaker gv2 3rv mpcb", tag_anchor=(-15, 10)))
add(SymbolDef("psu", "Power supply AC/DC", "Power distribution", "T",
              _box() + [("L", -15, 25, 15, 5), ("T", -8, 11, "~", 4), ("T", 8, 19, "=", 4),
                        ("L", -10, 0, -10, 5), ("L", 10, 0, 10, 5), ("L", -10, 25, -10, 30),
                        ("L", 10, 25, 10, 30)],
              [("L", -10, 0, "L"), ("N", 10, 0, "N"), ("+", -10, 30, "+"), ("-", 10, 30, "−")],
              props={"Output": "24 V DC 10 A"}, show_prop="Output", keywords="power supply psu 24v quint sitop",
              tag_anchor=(-17, 15)))

for _k in ("breaker_1p", "breaker_2p", "breaker_3p", "switch_disc", "pb_no", "pb_nc", "estop", "selector",
           "battery_switch"):
    LIB[_k].has_contacts = True


def body_bounds(sym):
    """(x0, y0, x1, y1) of the drawn body (excluding text)."""
    xs, ys = [], []
    for pr in sym.prims:
        k = pr[0]
        if k in ("L", "D"):
            xs += [pr[1], pr[3]]; ys += [pr[2], pr[4]]
        elif k in ("R", "A"):
            xs += [pr[1], pr[1] + pr[3]]; ys += [pr[2], pr[2] + pr[4]]
        elif k == "C":
            xs += [pr[1] - pr[3], pr[1] + pr[3]]; ys += [pr[2] - pr[3], pr[2] + pr[3]]
        elif k == "P":
            xs += [x for x, _ in pr[1]]; ys += [y for _, y in pr[1]]
    return min(xs), min(ys), max(xs), max(ys)


def pin_direction(sym, pid):
    """Outward direction of a pin in symbol coordinates: (dx, dy)."""
    x0, y0, x1, y1 = body_bounds(sym)
    for p, px, py, _ in sym.pins:
        if p != pid:
            continue
        cands = [(py - y0, 0, (0, -1)), (y1 - py, 1, (0, 1)), (px - x0, 2, (-1, 0)), (x1 - px, 3, (1, 0))]
        if sym.role == "link":
            return (1, 0) if sym.key == "interruption" else (0, -1)
        return min(cands)[2]
    return (0, -1)


add(SymbolDef("interruption", "Interruption point (signal continues on another page)", "Terminals & potentials", "",
              [("P", [(0, -1.5), (-3, 0), (0, 1.5)], True)],
              [("1", 0, 0, "")], role="link", bom=False, props={"Potential": "SIGNAL_1"},
              keywords="interruption point continuation off page arrow reference signal link"))

# ================================================================ custom devices (black box)
add(SymbolDef("custom_box", "Custom device / black box (named pins)", "PLC / automation", "A",
              [("R", 0, 5, 40, 25), ("L", 10, 0, 10, 5), ("L", 30, 0, 30, 5), ("T", 20, 17.5, "DEVICE", 3)],
              [("t0", 10, 0, "1"), ("t1", 30, 0, "2")],
              keywords="black box custom device fan coil unit controller motherboard named pins terminal block",
              tag_anchor=(-2, 17.5)))

DEFAULT_BOX = {"title": "DEVICE", "top": "POWER: PE, N, L", "bottom": "", "left": "", "right": "",
               "pitch": 5, "height": 0}
_box_cache = {}


def parse_side(text):
    """'POWER SUPPLY: PE,N,L | FAN1: VCC1,GND1' -> [(group, [(name, desc), ...]), ...]"""
    groups = []
    for part in (text or "").split("|"):
        part = part.strip()
        if not part:
            continue
        if ":" in part:
            g, pins = part.split(":", 1)
        else:
            g, pins = "", part
        lst = []
        for p in pins.split(","):
            p = p.strip()
            if not p:
                continue
            if "=" in p:
                a, b = p.split("=", 1)
                lst.append((a.strip(), b.strip()))
            else:
                lst.append((p, ""))
        if lst:
            groups.append((g.strip(), lst))
    return groups


def box_symbol(spec):
    """Build a SymbolDef for a custom device from its spec dict."""
    import json
    key = json.dumps(spec, sort_keys=True)
    if key in _box_cache:
        return _box_cache[key]
    pitch = float(spec.get("pitch") or 5)
    sides = {s: parse_side(spec.get(s, "")) for s in ("top", "bottom", "left", "right")}

    def span(groups):
        n = sum(len(p) for _, p in groups) + max(0, len(groups) - 1)
        return n * pitch

    title_lines = [l for l in str(spec.get("title", "")).split("\n")]
    tw = max([len(l) for l in title_lines] + [4]) * 1.6 + 10
    W = max(span(sides["top"]), span(sides["bottom"]), tw, 20) + 2 * pitch
    W = round(W / pitch) * pitch
    nlr = max(span(sides["left"]), span(sides["right"]))
    H = max(float(spec.get("height") or 0), nlr + 2 * pitch, 15 + (6 if sides["top"] else 0) + (6 if sides["bottom"] else 0)
            + 3.5 * len(title_lines))
    H = round(H / pitch) * pitch
    top, bot = 5.0, 5.0 + H
    prims = [("R", 0, top, W, H)]
    pins = []

    used = set()

    def fit(name):
        return max(0.8, min(1.5, (pitch - 0.7) / (max(1, len(name)) * 0.81)))

    def pid_for(side, name):
        base = f"{side[0]}:{name}"
        pid, k = base, 2
        while pid in used:
            pid = f"{base}#{k}"
            k += 1
        used.add(pid)
        return pid

    def lay_h(groups, side):
        x = pitch
        for gname, plist in groups:
            x0 = x
            for name, desc in plist:
                pid = pid_for(side, name)
                if side == "top":
                    pins.append((pid, x, 0, name))
                    prims.append(("L", x, 0, x, top))
                    prims.append(("T", x, top + 2.2, name, fit(name)))
                    if desc:
                        prims.append(("T", x, top + 4.4, desc, 1.3))
                else:
                    pins.append((pid, x, bot + 5, name))
                    prims.append(("L", x, bot, x, bot + 5))
                    prims.append(("T", x, bot - 2.2, name, fit(name)))
                    if desc:
                        prims.append(("T", x, bot - 4.4, desc, 1.3))
                x += pitch
            x1 = x - pitch
            if gname:
                if side == "top":
                    prims.append(("R", x0 - pitch / 2 + 0.4, top, x1 - x0 + pitch - 0.8, 6 if not any(d for _, d in plist) else 8))
                    prims.append(("T", (x0 + x1) / 2, top + (8 if not any(d for _, d in plist) else 10), gname, 1.6))
                else:
                    hh = 6 if not any(d for _, d in plist) else 8
                    prims.append(("R", x0 - pitch / 2 + 0.4, bot - hh, x1 - x0 + pitch - 0.8, hh))
                    prims.append(("T", (x0 + x1) / 2, bot - hh - 2, gname, 1.6))
            x += pitch

    def lay_v(groups, side):
        y = top + pitch
        for gname, plist in groups:
            for name, desc in plist:
                pid = pid_for(side, name)
                if side == "left":
                    pins.append((pid, -5, y, name))
                    prims.append(("L", -5, y, 0, y))
                    prims.append(("T", 1 + len(name) * 0.45, y, name, 1.5))
                else:
                    pins.append((pid, W + 5, y, name))
                    prims.append(("L", W, y, W + 5, y))
                    prims.append(("T", W - 1 - len(name) * 0.45, y, name, 1.5))
                y += pitch
            y += pitch

    lay_h(sides["top"], "top")
    lay_h(sides["bottom"], "bottom")
    lay_v(sides["left"], "left")
    lay_v(sides["right"], "right")
    cy = (top + bot) / 2
    for i, line in enumerate(title_lines):
        prims.append(("T", W / 2, cy + (i - (len(title_lines) - 1) / 2) * 3.4, line, 2.6))
    if not pins:
        pins.append(("t0", pitch, 0, "1"))
        prims.append(("L", pitch, 0, pitch, top))
    base = LIB["custom_box"]
    sym = SymbolDef("custom_box", base.name, base.category, spec.get("prefix") or "A", prims, pins,
                    keywords=base.keywords, tag_anchor=(-2, cy - 3))
    _box_cache[key] = sym
    return sym


def get(key):
    return LIB[key]


def by_category():
    out = {c: [] for c in CATEGORIES}
    for s in LIB.values():
        out[s.category].append(s)
    return out


def search(text):
    t = text.lower().strip()
    if not t:
        return list(LIB.values())
    return [s for s in LIB.values()
            if t in s.name.lower() or t in s.keywords or t == s.prefix.lower() or t in s.category.lower()]
''')

# ====================================================================================================
# MODULE secad.ui
# ====================================================================================================
_SOURCES['secad.ui'] = (True, r'''''')

# ====================================================================================================
# MODULE secad.ui.box_dialog
# ====================================================================================================
_SOURCES['secad.ui.box_dialog'] = (False, r'''"""Black-box / custom device editor: name the connection points, group them, see a live preview."""
import json

from PySide6.QtCore import Qt, QTimer
from PySide6.QtGui import QPixmap, QPainter, QColor
from PySide6.QtWidgets import (QDialog, QVBoxLayout, QHBoxLayout, QFormLayout, QLineEdit, QPlainTextEdit,
                               QComboBox, QLabel, QDialogButtonBox, QSpinBox, QPushButton, QGroupBox)

from .. import symbols
from . import draw

HELP = ("<b>How to write connection points</b><br>"
        "Separate pins with commas: <code>PE, N, L</code><br>"
        "Group pins with a title: <code>POWER SUPPLY: PE, N, L | FAN1_CONTROL: VCC1, GND1, VSP1, FG1</code><br>"
        "Pin with a second text line: <code>1=L1, 2=N1, 3=PE1</code> (terminal number = function)")

EXAMPLES = {
    "Fan coil motherboard": {"title": "MOTHERBOARD\nFAN COIL UNIT", "prefix": "A",
                             "top": "POWER SUPPLY: PE, N, L | FAN1_CONTROL: VCC1, GND1, VSP1, FG1 | "
                                    "FAN2_CONTROL: VCC2, GND2, VSP2, FG2",
                             "bottom": "FAN1_POWER: PE1, L1, N1 | FAN2_POWER: PE2, L2, N2 | VALVE1: V1, V2",
                             "right": "485: A, B", "left": "", "pitch": 5, "height": 0},
    "Terminal block (numbered)": {"title": "FAN COIL JB", "prefix": "X", "top": "",
                                  "bottom": "FAN1: 1=L1, 2=N1, 3=PE1 | 3 WAY VALVE: 8=V1, 9=V1 | "
                                            "HEATER: 12=H1, 13=H1",
                                  "left": "", "right": "", "pitch": 5, "height": 0},
    "Thermostat / display": {"title": "DIGITAL THERMOSTAT\nTOUCH DISPLAY", "prefix": "A", "top": "RJ45",
                             "bottom": "", "left": "", "right": "", "pitch": 5, "height": 0},
    "Simple 4-pin device": {"title": "DEVICE", "prefix": "A", "top": "+, -", "bottom": "OUT1, OUT2",
                            "left": "", "right": "", "pitch": 5, "height": 0},
}


class BoxDialog(QDialog):
    def __init__(self, spec=None, tag="", parent=None):
        super().__init__(parent)
        self.setWindowTitle("Custom device (black box)")
        self.resize(1050, 620)
        spec = dict(symbols.DEFAULT_BOX, **(spec or {}))
        lay = QHBoxLayout(self)
        left = QVBoxLayout()
        f = QFormLayout()
        self.example = QComboBox()
        self.example.addItem("— start from an example —")
        self.example.addItems(list(EXAMPLES))
        self.example.activated.connect(self._load_example)
        f.addRow("Example", self.example)
        self.tag = QLineEdit(tag)
        self.tag.setPlaceholderText("automatic, or type any name e.g. -73FCU3")
        f.addRow("Device tag (DT)", self.tag)
        self.prefix = QComboBox()
        self.prefix.setEditable(True)
        self.prefix.addItems(["A", "U", "X", "K", "B", "E", "M", "P", "Q", "T"])
        self.prefix.setCurrentText(spec.get("prefix") or "A")
        f.addRow("Identifying letter", self.prefix)
        self.title = QPlainTextEdit(spec.get("title", ""))
        self.title.setMaximumHeight(55)
        f.addRow("Text inside box", self.title)
        self.sides = {}
        for side, lbl in (("top", "Top pins"), ("bottom", "Bottom pins"), ("left", "Left pins"),
                          ("right", "Right pins")):
            e = QPlainTextEdit(spec.get(side, ""))
            e.setMaximumHeight(52)
            e.textChanged.connect(self._later)
            self.sides[side] = e
            f.addRow(lbl, e)
        self.pitch = QComboBox()
        self.pitch.addItems(["5", "10"])
        self.pitch.setCurrentText(str(int(float(spec.get("pitch") or 5))))
        f.addRow("Pin spacing mm", self.pitch)
        self.height = QSpinBox()
        self.height.setRange(0, 250)
        self.height.setSingleStep(5)
        self.height.setSpecialValueText("automatic")
        self.height.setValue(int(spec.get("height") or 0))
        f.addRow("Box height mm", self.height)
        left.addLayout(f)
        hl = QLabel(HELP)
        hl.setWordWrap(True)
        hl.setStyleSheet("color:#8A94A3; background:#F1F4F8; padding:6px; border-radius:4px;")
        left.addWidget(hl)
        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.accepted.connect(self.accept)
        bb.rejected.connect(self.reject)
        left.addWidget(bb)
        lay.addLayout(left, 5)
        right = QVBoxLayout()
        right.addWidget(QLabel("<b>Preview</b>"))
        self.preview = QLabel()
        self.preview.setAlignment(Qt.AlignCenter)
        self.preview.setStyleSheet("background:white; border:1px solid #D5DAE1;")
        self.preview.setMinimumSize(460, 460)
        right.addWidget(self.preview, 1)
        self.info = QLabel()
        right.addWidget(self.info)
        lay.addLayout(right, 4)
        for w in (self.title,):
            w.textChanged.connect(self._later)
        self.pitch.currentIndexChanged.connect(self._later)
        self.height.valueChanged.connect(self._later)
        self.prefix.currentTextChanged.connect(self._later)
        self._t = QTimer(self)
        self._t.setSingleShot(True)
        self._t.timeout.connect(self._render)
        self._render()

    def _later(self, *a):
        self._t.start(250)

    def _load_example(self, i):
        name = self.example.itemText(i)
        sp = EXAMPLES.get(name)
        if not sp:
            return
        self.title.setPlainText(sp["title"])
        self.prefix.setCurrentText(sp["prefix"])
        for k, e in self.sides.items():
            e.setPlainText(sp.get(k, ""))
        self.pitch.setCurrentText(str(sp["pitch"]))
        self._render()

    def spec(self):
        return {"title": self.title.toPlainText().strip(), "prefix": self.prefix.currentText().strip() or "A",
                "top": " ".join(self.sides["top"].toPlainText().split("\n")),
                "bottom": " ".join(self.sides["bottom"].toPlainText().split("\n")),
                "left": " ".join(self.sides["left"].toPlainText().split("\n")),
                "right": " ".join(self.sides["right"].toPlainText().split("\n")),
                "pitch": int(self.pitch.currentText()), "height": self.height.value()}

    def _render(self):
        sym = symbols.box_symbol(self.spec())
        x0, y0, x1, y1 = symbols.body_bounds(sym)
        W, H = 920, 920
        pm = QPixmap(W, H)
        pm.fill(Qt.white)
        p = QPainter(pm)
        p.setRenderHint(QPainter.Antialiasing)
        k = min((W - 40) / (x1 - x0 + 4), (H - 40) / (y1 - y0 + 4))
        p.translate(W / 2, H / 2)
        p.scale(k, k)
        p.translate(-(x0 + x1) / 2, -(y0 + y1) / 2)
        draw.draw_prims(p, sym.prims, QColor("#111"), 0.35)
        p.setPen(QColor("#18A558"))
        for pid, x, y, lbl in sym.pins:
            p.drawEllipse(x - 0.8, y - 0.8, 1.6, 1.6)
        p.end()
        pm.setDevicePixelRatio(2)
        self.preview.setPixmap(pm)
        self.info.setText(f"{len(sym.pins)} connection points · {x1 - x0:.0f} × {y1 - y0:.0f} mm")
''')

# ====================================================================================================
# MODULE secad.ui.cables
# ====================================================================================================
_SOURCES['secad.ui.cables'] = (False, r'''"""Cable schedule editor — spreadsheet-style, with auto From/To, voltage drop and cable take-off."""
import csv
import re
from collections import defaultdict

from PySide6.QtCore import Qt
from PySide6.QtGui import QColor, QBrush, QFont
from PySide6.QtWidgets import (QWidget, QVBoxLayout, QHBoxLayout, QTableWidget, QTableWidgetItem, QPushButton,
                               QLineEdit, QComboBox, QLabel, QHeaderView, QStyledItemDelegate, QSplitter,
                               QFileDialog, QMessageBox, QAbstractItemView, QTreeWidget, QTreeWidgetItem, QMenu,
                               QToolButton, QStyle)

from .. import reports
from ..engine import _natural, Netlist
from ..model import (CABLE_FIELDS, CABLE_STATUS, COMPUTED, new_cable, voltage_drop_pct, suggest_csa, _num,
                     cable_check)

KEYS = [k for k, _, _ in CABLE_FIELDS]
CABLE_TYPES = [
    "Tinned Cu marine 2×0.75", "Tinned Cu marine 2×1.5", "Tinned Cu marine 2×2.5", "Tinned Cu marine 2×4",
    "Tinned Cu marine 2×6", "Tinned Cu marine 2×10", "Tinned Cu marine 3×1.5", "Tinned Cu marine 3×2.5",
    "Tinned Cu battery 1×25", "Tinned Cu battery 1×35", "Tinned Cu battery 1×50", "Tinned Cu battery 1×70",
    "Tinned Cu battery 1×95", "Tinned Cu battery 1×120", "H07RN-F 3G2.5", "H07RN-F 3G6", "H07RN-F 3G16",
    "H07RN-F 5G4", "Marine control 7×1.0", "Marine control 12×1.0", "Marine instrument 2×2×0.75 screened",
    "NMEA 2000 micro", "NMEA 2000 mid", "Cat6 S/FTP marine", "Coax RG-58", "Coax RG-213",
]
READONLY = set(COMPUTED)
NUMERIC = {"length", "voltage", "current", "csa", "cores", "limit", "breaker", "ampacity", "vdrop"}


class _ComboDelegate(QStyledItemDelegate):
    def __init__(self, items, editable=True, parent=None):
        super().__init__(parent)
        self.items = items
        self.editable = editable

    def createEditor(self, parent, option, index):
        cb = QComboBox(parent)
        cb.setEditable(self.editable)
        cb.addItems(self.items() if callable(self.items) else self.items)
        return cb

    def setEditorData(self, editor, index):
        editor.setCurrentText(index.data(Qt.EditRole) or "")

    def setModelData(self, editor, model, index):
        model.setData(index, editor.currentText(), Qt.EditRole)


class CableSchedule(QWidget):
    def __init__(self, ctrl):
        super().__init__()
        self.ctrl = ctrl
        self._loading = False
        lay = QVBoxLayout(self)
        lay.setContentsMargins(6, 6, 6, 6)

        # ------------------------------------------------ toolbar
        bar = QHBoxLayout()
        st = self.style()

        def btn(text, tip, slot, icon=None):
            b = QPushButton(text)
            b.setToolTip(tip)
            if icon is not None:
                b.setIcon(st.standardIcon(icon))
            b.clicked.connect(slot)
            bar.addWidget(b)
            return b

        btn("Add cable", "Add a new cable with the next free tag (Ins)", self.add_cable, QStyle.SP_FileIcon)
        btn("Duplicate", "Copy selected cable(s)", self.duplicate, QStyle.SP_FileDialogNewFolder)
        btn("Delete", "Delete selected cable(s)", self.delete, QStyle.SP_TrashIcon)
        bar.addSpacing(10)
        btn("Fill From/To", "Write From/To devices derived from the schematic into empty cells", self.fill_ends)
        btn("Suggest CSA", "Set the smallest standard CSA that keeps voltage drop within the limit "
                           "(for selected cables)", self.suggest)
        bar.addSpacing(10)
        self.search = QLineEdit()
        self.search.setPlaceholderText("Search cables…")
        self.search.setClearButtonEnabled(True)
        self.search.textChanged.connect(self.apply_filter)
        self.search.setMaximumWidth(220)
        bar.addWidget(self.search)
        self.status_f = QComboBox()
        self.status_f.addItems(["All statuses"] + CABLE_STATUS + ["Problems (check ≠ OK)"])
        self.status_f.currentIndexChanged.connect(self.apply_filter)
        bar.addWidget(self.status_f)
        bar.addStretch()
        btn("Import…", "Import cables from Excel (.xlsx) or CSV", self.import_file, QStyle.SP_DialogOpenButton)
        btn("Export Excel…", "Export cable schedule + cores + take-off to Excel", self.export_xlsx,
            QStyle.SP_DialogSaveButton)
        lay.addLayout(bar)

        # ------------------------------------------------ table
        split = QSplitter(Qt.Vertical)
        self.table = QTableWidget(0, len(KEYS))
        self.table.setHorizontalHeaderLabels([lbl for _, lbl, _ in CABLE_FIELDS])
        for i, (_, _, w) in enumerate(CABLE_FIELDS):
            self.table.setColumnWidth(i, w)
        self.table.horizontalHeader().setStretchLastSection(True)
        self.table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table.setAlternatingRowColors(True)
        self.table.setSortingEnabled(False)
        self.table.verticalHeader().setDefaultSectionSize(24)
        self.table.setEditTriggers(QAbstractItemView.DoubleClicked | QAbstractItemView.EditKeyPressed |
                                   QAbstractItemView.AnyKeyPressed)
        self.table.itemChanged.connect(self._item_changed)
        self.table.itemSelectionChanged.connect(self._show_cores)
        self.table.setContextMenuPolicy(Qt.CustomContextMenu)
        self.table.customContextMenuRequested.connect(self._menu)
        self.table.setItemDelegateForColumn(KEYS.index("type"), _ComboDelegate(
            lambda: sorted(set(CABLE_TYPES) | {r.get("type_no") for r in self.ctrl.parts.cable_parts() if r.get("type_no")}),
            True, self))
        self.table.setItemDelegateForColumn(KEYS.index("part_no"), _ComboDelegate(
            lambda: [""] + [r["part_no"] for r in self.ctrl.parts.cable_parts()], True, self))
        self.table.setItemDelegateForColumn(KEYS.index("breaker"), _ComboDelegate(
            ["", "2", "4", "6", "10", "16", "20", "25", "32", "40", "50", "63", "80", "100", "125", "160", "200",
             "250", "300", "400"], True, self))
        self.table.setItemDelegateForColumn(KEYS.index("status"), _ComboDelegate(CABLE_STATUS, False, self))
        self.table.setItemDelegateForColumn(KEYS.index("csa"), _ComboDelegate(
            ["0.75", "1", "1.5", "2.5", "4", "6", "10", "16", "25", "35", "50", "70", "95", "120", "150"], True, self))
        self.table.setItemDelegateForColumn(KEYS.index("voltage"), _ComboDelegate(
            ["12", "24", "48", "230", "400"], True, self))
        self.table.setItemDelegateForColumn(KEYS.index("limit"), _ComboDelegate(["3", "10"], True, self))
        devs = lambda: [""] + sorted({self.ctrl.project.full_tag(d) for d in self.ctrl.project.devices
                                      if d.sym.role in ("main",) and d.tag}, key=_natural)
        self.table.setItemDelegateForColumn(KEYS.index("from_dev"), _ComboDelegate(devs, True, self))
        self.table.setItemDelegateForColumn(KEYS.index("to_dev"), _ComboDelegate(devs, True, self))
        split.addWidget(self.table)

        bottom = QWidget()
        bl = QHBoxLayout(bottom)
        bl.setContentsMargins(0, 0, 0, 0)
        left = QVBoxLayout()
        self.cores_lbl = QLabel("<b>Cores</b> — select a cable")
        left.addWidget(self.cores_lbl)
        self.cores = QTreeWidget()
        self.cores.setHeaderLabels(["Core", "Wire no.", "From", "To", "CSA", "Page"])
        self.cores.setRootIsDecorated(False)
        self.cores.itemDoubleClicked.connect(self._goto_core)
        left.addWidget(self.cores)
        bl.addLayout(left, 3)
        right = QVBoxLayout()
        right.addWidget(QLabel("<b>Cable take-off</b> (total length per type, +10% allowance)"))
        self.takeoff = QTreeWidget()
        self.takeoff.setHeaderLabels(["Cable type", "Cables", "Length m", "+10% m"])
        self.takeoff.setRootIsDecorated(False)
        self.takeoff.setColumnWidth(0, 230)
        right.addWidget(self.takeoff)
        bl.addLayout(right, 2)
        split.addWidget(bottom)
        split.setSizes([520, 200])
        lay.addWidget(split)
        self.footer = QLabel()
        self.footer.setStyleSheet("color:#8A94A3")
        lay.addWidget(self.footer)

    # ---------------------------------------------------------------- data
    @property
    def project(self):
        return self.ctrl.project

    def refresh(self):
        self._loading = True
        sel = self.selected_tags()
        auto = reports.cable_auto_ends(self.project)
        self.table.setRowCount(0)
        tags = defaultdict(int)
        for c in self.project.cables:
            tags[c["tag"]] += 1
        for c in sorted(self.project.cables, key=lambda c: _natural(c["tag"])):
            r = self.table.rowCount()
            self.table.insertRow(r)
            a = auto.get(c["tag"]) or {"from": [], "to": []}
            for i, k in enumerate(KEYS):
                it = QTableWidgetItem(str(c.get(k, "")))
                if i == 0:
                    it.setData(Qt.UserRole, c["id"])
                    f = it.font()
                    f.setBold(True)
                    it.setFont(f)
                    if tags[c["tag"]] > 1:
                        it.setBackground(QColor("#F8D7DA"))
                        it.setToolTip("Duplicate cable tag")
                if k == "breaker" and not c.get(k):
                    ab = reports.cable_auto_breaker(self.project, c, auto)
                    if ab:
                        it.setText(ab)
                        it.setForeground(QColor("#7A8594"))
                        f = it.font()
                        f.setItalic(True)
                        it.setFont(f)
                        it.setToolTip("Rating of the protective device feeding this cable (from the schematic)")
                        it.setData(Qt.UserRole + 1, "auto")
                if k in ("from_dev", "to_dev") and not c.get(k):
                    vals = a["from"] if k == "from_dev" else a["to"]
                    if vals:
                        it.setText(", ".join(vals))
                        it.setForeground(QColor("#7A8594"))
                        f = it.font()
                        f.setItalic(True)
                        it.setFont(f)
                        it.setToolTip("Derived from schematic wiring — type to override")
                        it.setData(Qt.UserRole + 1, "auto")
                if k in NUMERIC:
                    it.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                self.table.setItem(r, i, it)
            self._update_vdrop(r, c)
        self._loading = False
        self.select_tags(sel)
        self.apply_filter()
        self._update_takeoff()

    def _update_vdrop(self, r, c):
        old = self._loading
        self._loading = True
        try:
            self._update_vdrop_inner(r, c)
        finally:
            self._loading = old

    def _update_vdrop_inner(self, r, c):
        v = reports.cable_row_values(self.project, c)
        bad = v["check"] not in ("", "OK")
        for k in ("vdrop", "ampacity", "check"):
            i = KEYS.index(k)
            it = self.table.item(r, i)
            if it is None:
                it = QTableWidgetItem()
                self.table.setItem(r, i, it)
            it.setFlags(it.flags() & ~Qt.ItemIsEditable)
            it.setText(v[k])
            if k != "check":
                it.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
            it.setForeground(QBrush())
            if v[k] == "":
                it.setBackground(QBrush())
            elif k == "check" or k == "vdrop":
                vd_bad = k == "vdrop" and any(m.startswith("ΔU") for m in cable_check(v["_cc"]))
                is_bad = bad if k == "check" else vd_bad
                it.setBackground(QColor("#F8D7DA") if is_bad else QColor("#D4EDDA"))
                it.setForeground(QColor("#7A1C1C") if is_bad else QColor("#145A32"))
            sug = suggest_csa(v["_cc"])
            it.setToolTip(f"Ib ≤ In ≤ Iz and ΔU ≤ limit.  ΔU = {'√3' if _num(c.get('voltage') or 0) and _num(c.get('voltage')) >= 380 else '2'}·L·I·ρ/A"
                          + (f"\nSuggested CSA: {sug:g} mm²" if sug else "")
                          + "\nIz values are defaults (IEC 60092-352 style, 45 °C) — verify.")

    def loading_guard(self, fn):
        old = self._loading
        self._loading = True
        try:
            fn()
        finally:
            self._loading = old

    def _cable_of_row(self, r):
        it = self.table.item(r, 0)
        cid = it.data(Qt.UserRole) if it else None
        for c in self.project.cables:
            if c["id"] == cid:
                return c
        return None

    def _item_changed(self, it):
        if self._loading:
            return
        r, col = it.row(), it.column()
        c = self._cable_of_row(r)
        if c is None:
            return
        k = KEYS[col]
        val = it.text().strip()
        if it.data(Qt.UserRole + 1) == "auto":
            it.setData(Qt.UserRole + 1, None)
            self.loading_guard(lambda: (it.setForeground(QBrush()), it.setFont(QFont())))
        if c.get(k, "") == val:
            return
        self.ctrl.checkpoint()
        old = c.get(k, "")
        c[k] = val
        if k == "tag" and old:
            for w in self.project.wires:
                if w.cable == old:
                    w.cable = val
        if k == "part_no" and val:
            rec = self.ctrl.parts.get(val)
            if rec:
                for kk, src in (("type", "type_no"), ("cores", "cores"), ("csa", "csa")):
                    if rec.get(src):
                        c[kk] = rec[src]
                        self.loading_guard(lambda kk=kk: self.table.item(r, KEYS.index(kk)).setText(c[kk]))
        if k == "type":
            m = re.search(r"(\d+)\s*[×xX]\s*\d+\s*[×xX]\s*([\d.,]+)", val)
            if m:
                cores, csa = str(int(m.group(1)) * 2), m.group(2)
            else:
                m = re.search(r"(\d+)\s*[×xXG]\s*([\d.,]+)", val)
                cores, csa = (m.group(1), m.group(2).replace(",", ".")) if m else (None, None)
            if cores:
                c["cores"], c["csa"] = cores, csa
                self.loading_guard(lambda: (self.table.item(r, KEYS.index("cores")).setText(cores),
                                            self.table.item(r, KEYS.index("csa")).setText(csa)))
        self._update_vdrop(r, c)
        self._update_takeoff()
        self.ctrl.cables_changed(rebuild_table=False)

    # ---------------------------------------------------------------- selection helpers
    def selected_tags(self):
        rows = sorted({i.row() for i in self.table.selectedIndexes()})
        return [self.table.item(r, 0).text() for r in rows if self.table.item(r, 0)]

    def select_tags(self, tags):
        tags = set(tags)
        for r in range(self.table.rowCount()):
            if self.table.item(r, 0) and self.table.item(r, 0).text() in tags:
                self.table.selectRow(r)

    def _selected_cables(self):
        rows = sorted({i.row() for i in self.table.selectedIndexes()})
        return [c for c in (self._cable_of_row(r) for r in rows) if c]

    # ---------------------------------------------------------------- actions
    def next_tag(self):
        from ..engine import next_cable_tag
        return next_cable_tag(self.project)

    def add_cable(self, tag=None):
        self.ctrl.checkpoint()
        c = new_cable(tag or self.next_tag())
        sel = self._selected_cables()
        if sel:  # inherit useful defaults from the selected cable
            for k in ("type", "cores", "csa", "voltage", "from_loc", "route", "gland", "limit"):
                c[k] = sel[-1].get(k, "")
        self.project.cables.append(c)
        self.refresh()
        self.select_tags([c["tag"]])
        r = self.table.currentRow()
        self.table.editItem(self.table.item(r, KEYS.index("type")))
        self.ctrl.cables_changed()
        return c

    def duplicate(self):
        sel = self._selected_cables()
        if not sel:
            return
        self.ctrl.checkpoint()
        new = []
        for c in sel:
            n = dict(c)
            from ..model import new_id
            n["id"] = new_id()
            n["tag"] = self.next_tag()
            n["from_dev"] = n["to_dev"] = ""
            self.project.cables.append(n)
            new.append(n["tag"])
        self.refresh()
        self.select_tags(new)
        self.ctrl.cables_changed()

    def delete(self):
        sel = self._selected_cables()
        if not sel:
            return
        used = [c["tag"] for c in sel if any(w.cable == c["tag"] for w in self.project.wires)]
        msg = f"Delete {len(sel)} cable(s)?"
        if used:
            msg += f"\n\n{', '.join(used)} are assigned to wires — the assignment will be removed."
        if QMessageBox.question(self, "Delete cables", msg) != QMessageBox.Yes:
            return
        self.ctrl.checkpoint()
        ids = {c["id"] for c in sel}
        tags = {c["tag"] for c in sel}
        self.project.cables = [c for c in self.project.cables if c["id"] not in ids]
        for w in self.project.wires:
            if w.cable in tags:
                w.cable, w.core = "", ""
        self.refresh()
        self.ctrl.cables_changed(rebuild_scene=True)

    def fill_ends(self):
        auto = reports.cable_auto_ends(self.project)
        self.ctrl.checkpoint()
        n = 0
        for c in self.project.cables:
            a = auto.get(c["tag"])
            if not a:
                continue
            if not c.get("from_dev") and a["from"]:
                c["from_dev"] = ", ".join(a["from"])
                n += 1
            if not c.get("to_dev") and a["to"]:
                c["to_dev"] = ", ".join(a["to"])
                n += 1
        self.refresh()
        self.ctrl.cables_changed()
        self.ctrl.status(f"Filled {n} From/To cells from the schematic")

    def suggest(self):
        sel = self._selected_cables() or self.project.cables
        self.ctrl.checkpoint()
        changed = []
        for c in sel:
            s = suggest_csa(reports.cable_row_values(self.project, c)["_cc"])
            if s is not None and _num(c.get("csa")) != s:
                c["csa"] = f"{s:g}"
                changed.append(f"{c['tag']} → {s:g} mm²")
        self.refresh()
        self.ctrl.cables_changed()
        QMessageBox.information(self, "Suggest CSA",
                                "\n".join(changed) if changed else
                                "No changes — all cables with complete data are already sized correctly "
                                "(or length / load / voltage are missing).\n\nRule: Ib ≤ In ≤ Iz and ΔU ≤ limit.")

    def apply_filter(self, *a):
        t = self.search.text().lower().strip()
        sf = self.status_f.currentText()
        for r in range(self.table.rowCount()):
            row_text = " ".join((self.table.item(r, c).text() if self.table.item(r, c) else "")
                                for c in range(len(KEYS))).lower()
            ok = not t or t in row_text
            if sf in CABLE_STATUS:
                ok = ok and self.table.item(r, KEYS.index("status")).text() == sf
            elif sf == "Problems (check ≠ OK)":
                txt = self.table.item(r, KEYS.index("check")).text() if self.table.item(r, KEYS.index("check")) else ""
                ok = ok and txt not in ("", "OK")
            self.table.setRowHidden(r, not ok)
        n = len(self.project.cables)
        over = sum(1 for c in self.project.cables
                   if reports.cable_row_values(self.project, c)["check"] not in ("", "OK"))
        total = sum(_num(c.get("length")) or 0 for c in self.project.cables)
        st = defaultdict(int)
        for c in self.project.cables:
            st[c.get("status") or "—"] += 1
        self.footer.setText(f"{n} cables · {total:.1f} m total · "
                            + (f"<b style='color:#C0392B'>{over} with sizing problems</b> · " if over else "")
                            + " · ".join(f"{k}: {v}" for k, v in st.items()))

    def _update_takeoff(self):
        self.takeoff.clear()
        agg = defaultdict(lambda: [0, 0.0])
        for c in self.project.cables:
            key = c.get("type") or "(type not set)"
            agg[key][0] += 1
            agg[key][1] += _num(c.get("length")) or 0
        for k in sorted(agg):
            n, L = agg[k]
            it = QTreeWidgetItem([k, str(n), f"{L:.1f}", f"{L * 1.1:.0f}"])
            for i in (1, 2, 3):
                it.setTextAlignment(i, Qt.AlignRight)
            self.takeoff.addTopLevelItem(it)

    def _show_cores(self):
        self.cores.clear()
        sel = self._selected_cables()
        if len(sel) != 1:
            self.cores_lbl.setText("<b>Cores</b> — select one cable")
            return
        c = sel[0]
        p = self.project
        nl = Netlist(p)
        wires = [w for w in p.wires if w.cable == c["tag"]]
        self.cores_lbl.setText(f"<b>Cores of {c['tag']}</b> — {len(wires)} of {c.get('cores') or '?'} used. "
                               f"Assign cores by selecting wires on the schematic → Properties → Cable.")
        for w in sorted(wires, key=lambda w: _natural(w.core)):
            net = nl.net_of_wire(w.id)
            ends = []
            for e in (w.a, w.b):
                d = p.device(e["dev"]) if "dev" in e else None
                ends.append(p.endpoint_name(d, e["pin"]) if d else "junction")
            it = QTreeWidgetItem([w.core, net["name"] if net else "", ends[0], ends[1], w.csa or c.get("csa", ""),
                                  str(p.page_no(w.page))])
            it.setData(0, Qt.UserRole, w.id)
            self.cores.addTopLevelItem(it)

    def _goto_core(self, it, col):
        wid = it.data(0, Qt.UserRole)
        if wid:
            self.ctrl.goto_wire(wid)

    def _menu(self, pos):
        m = QMenu(self)
        m.addAction("Add cable", self.add_cable)
        m.addAction("Duplicate", self.duplicate)
        m.addAction("Delete", self.delete)
        m.addSeparator()
        sm = m.addMenu("Set status")
        for s in CABLE_STATUS:
            sm.addAction(s, lambda s=s: self._set_field("status", s))
        m.addAction("Suggest CSA", self.suggest)
        m.exec(self.table.viewport().mapToGlobal(pos))

    def _set_field(self, k, v):
        sel = self._selected_cables()
        if not sel:
            return
        self.ctrl.checkpoint()
        for c in sel:
            c[k] = v
        self.refresh()
        self.ctrl.cables_changed()

    # ---------------------------------------------------------------- import / export
    def export_xlsx(self):
        path, _ = QFileDialog.getSaveFileName(self, "Export cable schedule", self.ctrl.default_name("_cables.xlsx"),
                                              "Excel (*.xlsx)")
        if not path:
            return
        export_cable_xlsx(self.project, path)
        self.ctrl.status(f"Cable schedule exported to {path}")

    def import_file(self):
        path, _ = QFileDialog.getOpenFileName(self, "Import cables", "", "Excel or CSV (*.xlsx *.csv)")
        if not path:
            return
        try:
            rows = _read_rows(path)
        except Exception as ex:
            QMessageBox.warning(self, "Import", f"Could not read file:\n{ex}")
            return
        lbl2key = {lbl.lower(): k for k, lbl, _ in CABLE_FIELDS}
        lbl2key.update({k: k for k in KEYS})
        if not rows:
            return
        hdr = [lbl2key.get(str(h or "").strip().lower()) for h in rows[0]]
        if "tag" not in hdr:
            QMessageBox.warning(self, "Import", "No 'Cable tag' column found in the first row.")
            return
        self.ctrl.checkpoint()
        added = updated = 0
        for row in rows[1:]:
            rec = {k: str(v).strip() if v is not None else "" for k, v in zip(hdr, row) if k}
            if not rec.get("tag"):
                continue
            rec.pop("vdrop", None)
            c = self.project.cable(rec["tag"])
            if c:
                c.update({k: v for k, v in rec.items() if v})
                updated += 1
            else:
                c = new_cable(rec["tag"])
                c.update(rec)
                self.project.cables.append(c)
                added += 1
        self.refresh()
        self.ctrl.cables_changed()
        QMessageBox.information(self, "Import", f"{added} cables added, {updated} updated.")


def _read_rows(path):
    if path.lower().endswith(".csv"):
        with open(path, newline="", encoding="utf-8-sig") as f:
            sample = f.read(2048)
            f.seek(0)
            dialect = csv.Sniffer().sniff(sample, delimiters=",;\t")
            return list(csv.reader(f, dialect))
    from openpyxl import load_workbook
    wb = load_workbook(path, data_only=True, read_only=True)
    ws = wb["Cable schedule"] if "Cable schedule" in wb.sheetnames else wb.active
    return [list(r) for r in ws.iter_rows(values_only=True)]


def export_cable_xlsx(project, path):
    reports.export_xlsx(project, path, only=["Cable schedule", "Cable cores"])
    from openpyxl import load_workbook
    from openpyxl.styles import Font, PatternFill
    wb = load_workbook(path)
    ws = wb.create_sheet("Cable take-off")
    ws.append(["Cable type", "Cables", "Length m", "Length +10% m"])
    agg = defaultdict(lambda: [0, 0.0])
    for c in project.cables:
        k = c.get("type") or "(type not set)"
        agg[k][0] += 1
        agg[k][1] += _num(c.get("length")) or 0
    for k in sorted(agg):
        ws.append([k, agg[k][0], round(agg[k][1], 1), round(agg[k][1] * 1.1)])
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="0B2545")
    ws.column_dimensions["A"].width = 40
    for col in "BCD":
        ws.column_dimensions[col].width = 16
    wb.save(path)
''')

# ====================================================================================================
# MODULE secad.ui.canvas
# ====================================================================================================
_SOURCES['secad.ui.canvas'] = (False, r'''"""Schematic page: scene, graphics items and the interactive view."""
import math

from PySide6.QtCore import Qt, QRectF, QPointF, Signal
from shiboken6 import isValid
from PySide6.QtGui import (QPen, QBrush, QColor, QPainter, QPainterPath, QPainterPathStroker, QTransform,
                           QCursor)
from PySide6.QtWidgets import (QGraphicsScene, QGraphicsView, QGraphicsItem, QGraphicsPathItem,
                               QGraphicsEllipseItem, QStyle, QInputDialog)

from .. import model, engine, symbols
from ..model import rot_pt
from . import draw

GHOST = QColor("#1F6FEB")
SEL = QColor("#1F6FEB")
PINC = QColor("#18A558")
XREF = QColor("#7A3E9D")
WIRE_LBL = QColor("#5A6473")
MIME_SYMBOL = "application/x-secad-symbol"
MIME_DEVICE = "application/x-secad-device"
MIME_MACRO = "application/x-secad-macro"
COND_COL = {"BK": "#111111", "BN": "#8B4513", "RD": "#D32F2F", "OG": "#F57C00", "YE": "#E0A800",
            "GN": "#2E7D32", "BU": "#1565C0", "DBU": "#0D2F7A", "VT": "#7B1FA2", "GY": "#757575", "WH": "#9E9E9E",
            "PK": "#EC407A", "GNYE": "#2E7D32", "BK/WH": "#111111"}
CABLE_COL = QColor("#1A3E8C")
SEV_COL = {"error": QColor("#D93025"), "warning": QColor("#E8A000"), "info": QColor("#1F6FEB")}


# ============================================================================ items
class DeviceItem(QGraphicsItem):
    def __init__(self, scene, dev, xref_lines=(), ghost=False):
        super().__init__()
        self.sc = scene
        self.dev = dev
        self.ghost = ghost
        self.xref_lines = list(xref_lines)
        self.setPos(dev.x, dev.y)
        self.setZValue(10 if not ghost else 100)
        if ghost:
            self.setOpacity(0.55)
            self.setAcceptedMouseButtons(Qt.NoButton)
        else:
            self.setFlags(QGraphicsItem.ItemIsSelectable | QGraphicsItem.ItemIsMovable |
                          QGraphicsItem.ItemSendsGeometryChanges)
            self.setAcceptHoverEvents(True)
            self.setToolTip(self._tooltip())
        self._layout()

    def _tooltip(self):
        d, p = self.dev, self.sc.project
        s = f"<b>{p.full_tag(d)}</b>  {d.sym.name}"
        if d.description:
            s += f"<br>{d.description}"
        if d.part_no:
            s += f"<br>{d.manufacturer} {d.part_no}"
        mk = self.sc.markers.get(d.id)
        if mk:
            s += "<br>" + "<br>".join(f"<span style='color:{SEV_COL[mk[0]].name()}'>⚠ {m}</span>" for m in mk[1])
        s += "<br><i>Double-click for device properties</i>"
        return s

    # ------------------------------------------------------------ layout
    def _layout(self):
        d, sym, rot = self.dev, self.dev.sym, self.dev.rot
        p = self.sc.project
        T = []  # (x, y, s, size, align, bold, color, valign)
        ax, ay = rot_pt(*sym.tag_anchor, rot)
        disp_tag = d.tag
        if not self.ghost:
            pg = p.page(d.page)
            if pg and ((d.func and d.func != pg.func) or (d.loc and d.loc != pg.loc)):
                disp_tag = p.full_tag(d)
        role = sym.role
        if role == "link" and d.symbol == "interruption":
            name = d.props.get("Potential", "")
            refs = []
            if not self.ghost:
                for o in self.sc.link_refs.get(name.strip().upper(), []):
                    if o.id != d.id:
                        refs.append(p.location(o, d.page))
            txt = (" , ".join(refs) + " / " if refs else "") + name
            lx, ly = rot_pt(-4.5, 0, rot)
            al = "r" if lx <= 0 else "l"
            if rot in (90, 270):
                lx, ly = rot_pt(-4.5, 0, rot)
                al = "c"
            T.append((lx, ly, txt, 2.3, al, False, draw.NAVY, "c"))
        elif role == "link":
            lx, ly = rot_pt(0, 8.5, rot)
            al = "c"
            if rot in (90, 270):
                lx, ly = rot_pt(0, 7, rot)
                al = "r" if lx < 0 else "l"
            T.append((lx, ly, d.props.get("Potential", ""), 2.8, al, True, draw.NAVY, "c"))
        elif role == "terminal":
            T.append((ax, ay, disp_tag, 2.6, "r", True, None, "c"))
            nx, ny = rot_pt(2.2, 5, rot)
            T.append((nx, ny, d.props.get("Terminal", ""), 2.6, "l", True, None, "c"))
        elif role == "channel":
            T.append((ax, ay, disp_tag, 2.6, "r", True, None, "c"))
            cx, cy = rot_pt(0, 12, rot)
            T.append((cx, cy, d.props.get("Address", ""), 2.0, "c", False, None, "c"))
            sx, sy = rot_pt(9, 10, rot)
            T.append((sx, sy, d.props.get("Signal", "") or d.description, 2.0, "l", False, WIRE_LBL, "c"))
        else:
            lines = []
            if d.props.get("_show_part") and d.part_no:
                lines.append((d.part_no, 1.9, False, WIRE_LBL))
            lines.append((disp_tag, 3.0, True, None))
            if d.description and role == "main" and not d.props.get("_hide_desc"):
                for dl in d.description.split("\n"):
                    lines.append((dl, 2.0, False, WIRE_LBL))
            if sym.show_prop and d.props.get(sym.show_prop) and role == "main" and not d.props.get("_hide_tech"):
                lines.append((d.props.get(sym.show_prop), 2.0, False, WIRE_LBL))
            if role == "aux":
                for xl in self.xref_lines:
                    lines.append((xl, 2.2, False, XREF))
            total = sum(sz + 0.8 for _, sz, _, _ in lines)
            yy = ay - total / 2
            for s, sz, b, c in lines:
                T.append((ax, yy + sz / 2, s, sz, "r", b, c, "c"))
                yy += sz + 0.8
            if role == "main" and sym.has_contacts:
                xx, xy = rot_pt(7, 2.5, rot)
                for i, xl in enumerate(self.xref_lines):
                    T.append((xx, xy + i * 2.6, xl, 2.0, "l", False, XREF, "c"))
        # connection point labels
        if role not in ("link", "terminal", "channel") and not d.props.get("_hide_pins") and d.symbol != "custom_box":
            b = draw.prims_bounds(sym.prims, sym.pins)
            cy = b.center().y()
            for i, (pid, px, py, lbl) in enumerate(sym.pins):
                lab = p.pin_label(d, pid) if not self.ghost else (d.conn[i] if i < len(d.conn) else lbl)
                if not lab:
                    continue
                oy = 2.2 if py <= cy else -2.2
                lx, ly = rot_pt(px + 0.9, py + oy, rot)
                T.append((lx, ly, lab, 1.8, "l", False, WIRE_LBL, "c"))
        self.texts = T
        body = QTransform().rotate(rot).mapRect(draw.prims_bounds(sym.prims, sym.pins))
        self.body = body
        r = QRectF(body)
        for x, y, s, sz, al, *_ in T:
            if not s:
                continue
            w = draw.text_width(s, sz) + 1
            x0 = {"l": x, "c": x - w / 2, "r": x - w}[al]
            r = r.united(QRectF(x0, y - sz, w, 2 * sz))
        self.bounds = r.adjusted(-1.5, -1.5, 1.5, 1.5).united(body.adjusted(0, -3, 4, 0))
        self.tag_rect = QRectF()
        for x, y, s_, sz, al, bold, *_ in T:
            if s_ and s_ == disp_tag and bold:
                w = draw.text_width(s_, sz) + 1
                x0 = {"l": x, "c": x - w / 2, "r": x - w}[al]
                self.tag_rect = QRectF(x0, y - sz * 0.8, w, sz * 1.6)
                break

    def boundingRect(self):
        return self.bounds

    def shape(self):
        path = QPainterPath()
        path.addRect(self.body.adjusted(-1.5, -1.5, 1.5, 1.5))
        if not self.tag_rect.isNull():
            path.addRect(self.tag_rect)
        return path

    def paint(self, painter, option, widget=None):
        sel = bool(option.state & QStyle.State_Selected)
        col = GHOST if self.ghost else (SEL if sel else draw.LINE)
        if sel:
            painter.setPen(QPen(QColor(31, 111, 235, 90), 0.3, Qt.DashLine))
            painter.setBrush(QColor(31, 111, 235, 18))
            painter.drawRect(self.body.adjusted(-1.5, -1.5, 1.5, 1.5))
        painter.save()
        painter.rotate(self.dev.rot)
        draw.draw_prims(painter, self.dev.sym.prims, col)
        painter.restore()
        for x, y, s, sz, al, bold, c, va in self.texts:
            draw.text(painter, x, y, s, sz, al, bold, col if (sel or self.ghost) else (c or draw.LINE), va)
        mk = None if (self.ghost or self.sc.printing) else self.sc.markers.get(self.dev.id)
        if mk and mk[0] in ("error", "warning"):
            r = self.body
            c = QPointF(r.right() + 1.8, r.top() - 0.5)
            painter.setPen(Qt.NoPen)
            painter.setBrush(SEV_COL[mk[0]])
            painter.drawEllipse(c, 1.6, 1.6)
            draw.text(painter, c.x(), c.y() + 0.05, "!", 2.4, "c", True, QColor("white"))
        if self.sc.show_pins and not self.sc.printing:
            painter.setPen(QPen(PINC, 0.25))
            painter.setBrush(Qt.NoBrush)
            for pid, px, py, _ in self.dev.sym.pins:
                x, y = rot_pt(px, py, self.dev.rot)
                painter.drawEllipse(QPointF(x, y), 0.8, 0.8)

    def itemChange(self, change, value):
        if change == QGraphicsItem.ItemPositionChange and not self.ghost:
            g = self.sc.grid()
            return QPointF(round(value.x() / g) * g, round(value.y() / g) * g)
        if change == QGraphicsItem.ItemPositionHasChanged and not self.ghost:
            self.dev.x, self.dev.y = self.pos().x(), self.pos().y()
            self.sc.device_moved(self.dev)
        return super().itemChange(change, value)


class WireItem(QGraphicsItem):
    def __init__(self, scene, wire, label="", junctions=(), net_name="", cable_def=""):
        super().__init__()
        self.sc = scene
        self.wire = wire
        self.label = label
        self.net_name = net_name
        self.cable_def = cable_def          # "-73W4.3\n3G2,5" on the first wire of a cable on this page
        self.junctions = list(junctions)
        self.setFlags(QGraphicsItem.ItemIsSelectable)
        self.setZValue(5)
        self.update_path()

    def update_path(self):
        self.prepareGeometryChange()
        pts = self.sc.project.wire_path(self.wire)
        self.pts = pts
        path = QPainterPath(QPointF(*pts[0]))
        for x, y in pts[1:]:
            path.lineTo(x, y)
        self.path = path
        st = QPainterPathStroker()
        st.setWidth(1.8)
        self._shape = st.createStroke(path)
        best, self.lbl_pos, seg = -1, None, None
        for (x1, y1), (x2, y2) in zip(pts, pts[1:]):
            L = abs(x2 - x1) + abs(y2 - y1)
            if L > best:
                best = L
                self.lbl_pos = ((x1 + x2) / 2, (y1 + y2) / 2, abs(x2 - x1) < 1e-6)
                seg = ((x1, y1), (x2, y2))
        # cable marker at 30 % of the longest segment
        self.cab_pos = None
        if seg:
            (x1, y1), (x2, y2) = seg
            self.cab_pos = (x1 + (x2 - x1) * 0.3, y1 + (y2 - y1) * 0.3, abs(x2 - x1) < 1e-6)
        self.bounds = path.boundingRect().adjusted(-14, -9, 16, 6)

    def full_label(self):
        return self.label if self.sc.show_wire_numbers else ""

    def boundingRect(self):
        return self.bounds

    def shape(self):
        return self._shape

    def _colour(self):
        mode = self.sc.wire_colour_mode
        if mode == "red":
            return QColor("#D32F2F")
        if mode == "conductor":
            code = self.sc.project.wire_colour(self.net_name, self.wire)
            return QColor(COND_COL.get((code or "").upper(), "#111111"))
        return draw.LINE

    def paint(self, painter, option, widget=None):
        sel = bool(option.state & QStyle.State_Selected)
        col = SEL if sel else self._colour()
        pen = QPen(col, 0.5 if sel else 0.3)
        pen.setJoinStyle(Qt.MiterJoin)
        painter.setPen(pen)
        painter.setBrush(Qt.NoBrush)
        painter.drawPath(self.path)
        painter.setBrush(QBrush(col))
        painter.setPen(Qt.NoPen)
        for x, y in self.junctions:
            painter.drawEllipse(QPointF(x, y), 0.8, 0.8)
        lbl = self.full_label()
        tcol = SEL if sel else WIRE_LBL
        if lbl and self.lbl_pos and len(self.pts) > 1:
            x, y, vertical = self.lbl_pos
            if vertical:
                draw.text(painter, x + 0.8, y, lbl, 1.9, "l", False, tcol)
            else:
                draw.text(painter, x, y - 1.4, lbl, 1.9, "c", False, tcol)
        # conductor colour code (when set explicitly on the wire)
        if self.wire.colour and self.cab_pos and not self.wire.cable and self.sc.show_colour_codes:
            x, y, vertical = self.lbl_pos
            if vertical:
                draw.text(painter, x - 0.8, y + 3, self.wire.colour, 1.6, "r", False, tcol)
            else:
                draw.text(painter, x + 6, y - 1.3, self.wire.colour, 1.6, "l", False, tcol)
        # cable marker: slash + core, cable tag/type on the first wire of the cable
        if self.wire.cable and self.cab_pos:
            x, y, vertical = self.cab_pos
            ccol = SEL if sel else CABLE_COL
            painter.setPen(QPen(ccol, 0.3))
            painter.drawLine(QPointF(x - 1.3, y + 1.3), QPointF(x + 1.3, y - 1.3))
            core = self.wire.core or ""
            if vertical:
                if core:
                    draw.text(painter, x + 1.2, y + 2.0, core, 1.6, "l", False, ccol)
                if self.cable_def:
                    lines = self.cable_def.split("\n")
                    for i, s in enumerate(lines):
                        draw.text(painter, x - 1.6, y - 3.2 + i * 2.5 - (len(lines) - 1) * 2.5, s, 2.2, "r",
                                  i == 0, ccol)
            else:
                if core:
                    draw.text(painter, x + 1.6, y - 1.4, core, 1.6, "l", False, ccol)
                if self.cable_def:
                    lines = self.cable_def.split("\n")
                    for i, s in enumerate(lines):
                        draw.text(painter, x, y - 4.2 - (len(lines) - 1 - i) * 2.5, s, 2.2, "c", i == 0, ccol)


class ImageItem(QGraphicsItem):
    def __init__(self, scene, img):
        super().__init__()
        from PySide6.QtGui import QImage
        import base64
        self.sc = scene
        self.img = img
        self.qimg = QImage.fromData(base64.b64decode(img.data)) if img.data else QImage()
        self.setPos(img.x, img.y)
        self.setZValue(2)
        self.setFlags(QGraphicsItem.ItemIsSelectable | QGraphicsItem.ItemIsMovable |
                      QGraphicsItem.ItemSendsGeometryChanges)

    def _h(self):
        if self.qimg.isNull() or not self.qimg.width():
            return self.img.w
        return self.img.w * self.qimg.height() / self.qimg.width()

    def boundingRect(self):
        return QRectF(0, 0, self.img.w, self._h())

    def paint(self, painter, option, widget=None):
        painter.setRenderHint(QPainter.SmoothPixmapTransform)
        painter.drawImage(self.boundingRect(), self.qimg)
        if option.state & QStyle.State_Selected:
            painter.setPen(QPen(SEL, 0.3, Qt.DashLine))
            painter.setBrush(Qt.NoBrush)
            painter.drawRect(self.boundingRect())

    def itemChange(self, change, value):
        if change == QGraphicsItem.ItemPositionChange:
            g = self.sc.grid() / 2
            return QPointF(round(value.x() / g) * g, round(value.y() / g) * g)
        if change == QGraphicsItem.ItemPositionHasChanged:
            self.img.x, self.img.y = self.pos().x(), self.pos().y()
        return super().itemChange(change, value)


class TextItem(QGraphicsItem):
    def __init__(self, scene, t):
        super().__init__()
        self.sc = scene
        self.t = t
        self.setPos(t.x, t.y)
        self.setZValue(8)
        self.setFlags(QGraphicsItem.ItemIsSelectable | QGraphicsItem.ItemIsMovable |
                      QGraphicsItem.ItemSendsGeometryChanges)

    def boundingRect(self):
        lines = self.t.text.split("\n")
        w = max(draw.text_width(l, self.t.size) for l in lines) + 1
        return QRectF(-0.5, -self.t.size, w, self.t.size * 1.5 * len(lines) + 1)

    def paint(self, painter, option, widget=None):
        sel = bool(option.state & QStyle.State_Selected)
        t = self.t
        col = SEL if sel else (QColor(t.colour) if getattr(t, "colour", "") else draw.LINE)
        for i, line in enumerate(t.text.split("\n")):
            y = i * t.size * 1.5
            draw.text(painter, 0, y, line, t.size, "l", getattr(t, "bold", False), col)
            if getattr(t, "underline", False) and line:
                painter.setPen(QPen(col, max(0.2, t.size * 0.07)))
                painter.drawLine(QPointF(0, y + t.size * 0.62), QPointF(draw.text_width(line, t.size), y + t.size * 0.62))
        if sel:
            painter.setPen(QPen(SEL, 0.2, Qt.DashLine))
            painter.setBrush(Qt.NoBrush)
            painter.drawRect(self.boundingRect())

    def itemChange(self, change, value):
        if change == QGraphicsItem.ItemPositionChange:
            g = self.sc.grid() / 2
            return QPointF(round(value.x() / g) * g, round(value.y() / g) * g)
        if change == QGraphicsItem.ItemPositionHasChanged:
            self.t.x, self.t.y = self.pos().x(), self.pos().y()
        return super().itemChange(change, value)


# ============================================================================ scene
class PageScene(QGraphicsScene):
    def __init__(self, project, page_id, parent=None):
        super().__init__(parent)
        self.project = project
        self.page_id = page_id
        self.show_grid = True
        self.show_pins = False
        self.show_wire_numbers = True
        self.printing = False
        self.show_unconnected = False
        self.wire_colour_mode = "black"      # black | red | conductor
        self.show_colour_codes = True
        self.link_refs = {}
        self.image_items = {}
        self.markers = {}
        self.unconnected = []
        self.setSceneRect(-30, -30, model.PAGE_W + 60, model.PAGE_H + 60)
        self.dev_items, self.wire_items, self.text_items = {}, {}, {}

    def grid(self):
        return float(self.project.settings.get("grid", 5.0)) or 5.0

    def build(self):
        selected = self.selected_ids()
        self.clear()
        self.dev_items, self.wire_items, self.text_items = {}, {}, {}
        self.image_items = {}
        p = self.project
        if not p.page(self.page_id):
            return
        xr = engine.xref(p)
        nl = engine.Netlist(p)
        self.wire_colour_mode = p.settings.get("wire_colour_mode", "red")
        self.show_colour_codes = p.settings.get("show_colour_codes", True)
        self.link_refs = {}
        for d in p.devices:
            if d.symbol == "interruption" and d.page:
                self.link_refs.setdefault(d.props.get("Potential", "").strip().upper(), []).append(d)
        if not self.printing:
            self.markers = engine.checks_by_device(p)
            self.unconnected = engine.unconnected_pins(p, self.page_id, nl)
        else:
            self.markers, self.unconnected = {}, []
        devs, wires, texts = p.on_page(self.page_id)
        for d in devs:
            it = DeviceItem(self, d, engine.xref_text_for(p, d, xr))
            self.addItem(it)
            self.dev_items[d.id] = it
        junctions = self._junctions(wires)
        # one wire-number label per potential per page (on its longest wire) keeps drawings clean
        best = {}
        for w in wires:
            net = nl.net_of_wire(w.id)
            if not net:
                continue
            path = p.wire_path(w)
            L = sum(abs(b[0] - a[0]) + abs(b[1] - a[1]) for a, b in zip(path, path[1:]))
            if L > best.get(net["name"], (None, -1))[1]:
                best[net["name"]] = (w.id, L)
        labelled = {v[0] for v in best.values()}
        # cable definition label on the left-/top-most wire of each cable on this page
        first = {}
        for w in wires:
            if w.cable:
                a = p.end_pos(w.a)
                if w.cable not in first or (a[0], a[1]) < first[w.cable][1]:
                    first[w.cable] = (w.id, (a[0], a[1]))
        for w in wires:
            net = nl.net_of_wire(w.id)
            lbl = net["name"] if (net and w.id in labelled and not (net["pots"] and not any(
                p.wire(x).number for x in net["wires"] if p.wire(x)))) else ""
            cdef = ""
            if w.cable and first.get(w.cable, (None,))[0] == w.id:
                cab = p.cable(w.cable) or {}
                spec = ""
                if cab.get("cores") and cab.get("csa"):
                    g = "G" if any(x.core.upper().startswith("GNYE") or x.core.upper() == "PE"
                                   for x in p.wires if x.cable == w.cable) else "x"
                    spec = f"{cab['cores']}{g}{cab['csa']}".replace(".", ",")
                elif cab.get("type"):
                    spec = cab["type"][:18]
                cdef = w.cable + (f"\n{spec}" if spec else "")
            it = WireItem(self, w, lbl, junctions.get(w.id, []), net["name"] if net else "", cdef)
            self.addItem(it)
            self.wire_items[w.id] = it
        for t in texts:
            it = TextItem(self, t)
            self.addItem(it)
            self.text_items[t.id] = it
        self.image_items = {}
        for img in getattr(p, "images", []):
            if img.page == self.page_id:
                it = ImageItem(self, img)
                self.addItem(it)
                self.image_items[img.id] = it
        self.select_ids(selected)

    def _junctions(self, wires):
        p = self.project
        paths = {w.id: p.wire_path(w) for w in wires}
        out = {}
        for w in wires:
            for end, pt in ((w.a, paths[w.id][0]), (w.b, paths[w.id][-1])):
                if "dev" in end:
                    continue
                branches = 1
                for o in wires:
                    if o.id == w.id:
                        continue
                    op = paths[o.id]
                    if _same(pt, op[0]) or _same(pt, op[-1]):
                        branches += 1
                    elif engine.on_path(pt, op):
                        branches += 2
                if branches >= 3:
                    out.setdefault(w.id, []).append(pt)
        return out

    def device_moved(self, dev):
        for wid, it in self.wire_items.items():
            w = it.wire
            if w.a.get("dev") == dev.id or w.b.get("dev") == dev.id:
                it.update_path()

    def selected_ids(self):
        out = []
        for it in self.selectedItems():
            if isinstance(it, DeviceItem):
                out.append(it.dev.id)
            elif isinstance(it, WireItem):
                out.append(it.wire.id)
            elif isinstance(it, TextItem):
                out.append(it.t.id)
            elif isinstance(it, ImageItem):
                out.append(it.img.id)
        return out

    def select_ids(self, ids):
        ids = set(ids)
        for d in (self.dev_items, self.wire_items, self.text_items, self.image_items):
            for k, it in d.items():
                if k in ids:
                    it.setSelected(True)

    def drawBackground(self, painter, rect):
        W, H = model.PAGE_W, model.PAGE_H
        if not self.printing:
            painter.fillRect(rect, QColor("#E6E6E6"))
            painter.fillRect(QRectF(0.8, 0.8, W, H), QColor(0, 0, 0, 35))
        painter.fillRect(QRectF(0, 0, W, H), Qt.white)
        if self.show_grid and not self.printing:
            g = self.grid()
            painter.setPen(QPen(QColor("#C5CCD6"), 0.25))
            x0 = max(rect.left(), model.FRAME)
            y0 = max(rect.top(), model.DRAW_TOP)
            x1 = min(rect.right(), W - model.FRAME)
            y1 = min(rect.bottom(), model.DRAW_BOTTOM)
            step = g if (x1 - x0) / g < 220 else g * 2
            x = math.ceil(x0 / step) * step
            pts = []
            while x <= x1:
                y = math.ceil(y0 / step) * step
                while y <= y1:
                    pts.append(QPointF(x, y))
                    y += step
                x += step
            if pts:
                painter.drawPoints(pts)
        pg = self.project.page(self.page_id)
        if pg:
            draw.draw_frame(painter, self.project, pg.title, self.project.page_label(pg.id),
                            self.project.page_count_label(pg.id), pg.func, pg.loc, page_id=pg.id)


def _draw_foreground(self, painter, rect):
    if self.printing or not self.show_unconnected:
        return
    painter.setPen(QPen(QColor("#D93025"), 0.3))
    for x, y in self.unconnected:
        painter.drawLine(QPointF(x - 0.9, y - 0.9), QPointF(x + 0.9, y + 0.9))
        painter.drawLine(QPointF(x - 0.9, y + 0.9), QPointF(x + 0.9, y - 0.9))


PageScene.drawForeground = _draw_foreground


class MacroGhost(QGraphicsItem):
    """Preview of a macro / pasted content following the mouse."""

    def __init__(self, data):
        super().__init__()
        from ..model import Project, Page, Device, Wire
        self.tmp = Project()
        pg = Page(title="ghost")
        self.tmp.pages.append(pg)
        dk = set(Device.__dataclass_fields__)
        for dd in data.get("devices", []):
            d = Device(**{k: v for k, v in dd.items() if k in dk})
            d.page = pg.id
            self.tmp.devices.append(d)
        for wd in data.get("wires", []):
            w = Wire(**wd)
            w.page = pg.id
            self.tmp.wires.append(w)
        self.data = data
        self.setZValue(100)
        self.setOpacity(0.6)
        self.setAcceptedMouseButtons(Qt.NoButton)
        r = QRectF()
        for d in self.tmp.devices:
            b = QTransform().rotate(d.rot).mapRect(draw.prims_bounds(d.sym.prims, d.sym.pins))
            r = r.united(b.translated(d.x, d.y))
        for w in self.tmp.wires:
            for x, y in self.tmp.wire_path(w):
                r = r.united(QRectF(x - 1, y - 1, 2, 2))
        self.r = r.adjusted(-3, -3, 3, 3)

    def boundingRect(self):
        return self.r

    def paint(self, painter, option, widget=None):
        painter.setPen(QPen(GHOST, 0.3, Qt.DashLine))
        painter.setBrush(QColor(31, 111, 235, 15))
        painter.drawRect(self.r)
        for d in self.tmp.devices:
            painter.save()
            painter.translate(d.x, d.y)
            painter.rotate(d.rot)
            draw.draw_prims(painter, d.sym.prims, GHOST)
            painter.restore()
        pen = QPen(GHOST, 0.3)
        painter.setPen(pen)
        painter.setBrush(Qt.NoBrush)
        for w in self.tmp.wires:
            pts = self.tmp.wire_path(w)
            for a, b in zip(pts, pts[1:]):
                painter.drawLine(QPointF(*a), QPointF(*b))


def _same(a, b, tol=0.3):
    return abs(a[0] - b[0]) < tol and abs(a[1] - b[1]) < tol


# ============================================================================ view
class SchematicView(QGraphicsView):
    zoomChanged = Signal(float)

    def __init__(self, ctrl, parent=None):
        super().__init__(parent)
        self.ctrl = ctrl
        self.mode = "select"
        self.setRenderHints(QPainter.Antialiasing | QPainter.TextAntialiasing | QPainter.SmoothPixmapTransform)
        self.setViewportUpdateMode(QGraphicsView.FullViewportUpdate)
        self.setTransformationAnchor(QGraphicsView.AnchorUnderMouse)
        self.setResizeAnchor(QGraphicsView.AnchorViewCenter)
        self.setDragMode(QGraphicsView.RubberBandDrag)
        self.setMouseTracking(True)
        self.setAcceptDrops(True)
        self.ghost = None
        self.ghost_key = None
        self.ghost_rot = 0
        self.preset = {}          # tag / conn / part for the symbol being placed
        self.queue = []           # remaining functions of a device being inserted [(key, preset)]
        self.existing_id = None   # placing an unplaced device
        self.macro = None         # macro data being placed
        self.w_start = None
        self.w_pts = []
        self.w_quick = False
        self.preview = None
        self.marker = None
        self._pan = None
        self._press = None

    # ------------------------------------------------------------ helpers
    @property
    def sc(self):
        return self.scene()

    def snap(self, pt):
        g = self.sc.grid()
        return QPointF(round(pt.x() / g) * g, round(pt.y() / g) * g)

    def fit_page(self):
        self.fitInView(QRectF(-5, -5, model.PAGE_W + 10, model.PAGE_H + 10), Qt.KeepAspectRatio)
        self.zoomChanged.emit(self.transform().m11())

    def zoom(self, f):
        s = self.transform().m11() * f
        if 0.3 < s < 80:
            self.scale(f, f)
            self.zoomChanged.emit(s)

    def find_pin(self, pt, tol=2.0):
        p = self.sc.project
        best, bd = None, tol
        for d in p.devices:
            if d.page != self.sc.page_id:
                continue
            for pid, x, y in p.pins_abs(d):
                dist = math.hypot(x - pt.x(), y - pt.y())
                if dist < bd:
                    best, bd = (d, pid, (x, y)), dist
        return best

    def find_wire_point(self, pt, tol=1.5):
        p = self.sc.project
        g = self.sc.grid()
        best, bd = None, tol
        for w in p.wires:
            if w.page != self.sc.page_id:
                continue
            path = p.wire_path(w)
            for (x1, y1), (x2, y2) in zip(path, path[1:]):
                if abs(x1 - x2) < 1e-6:
                    y = min(max(round(pt.y() / g) * g, min(y1, y2)), max(y1, y2))
                    cand = (x1, y)
                else:
                    x = min(max(round(pt.x() / g) * g, min(x1, x2)), max(x1, x2))
                    cand = (x, y1)
                dist = math.hypot(cand[0] - pt.x(), cand[1] - pt.y())
                if dist < bd:
                    best, bd = (w, cand), dist
        return best

    def resolve(self, pt):
        pin = self.find_pin(pt)
        if pin:
            d, pid, pos = pin
            return {"dev": d.id, "pin": pid}, pos, "pin"
        wp = self.find_wire_point(pt)
        if wp:
            return {"x": wp[1][0], "y": wp[1][1]}, wp[1], "wire"
        s = self.snap(pt)
        return {"x": s.x(), "y": s.y()}, (s.x(), s.y()), "free"

    def _show_marker(self, pos, kind="pin"):
        if self.marker is None or not isValid(self.marker) or self.marker.scene() is not self.sc:
            self.marker = QGraphicsEllipseItem(-1.8, -1.8, 3.6, 3.6)
            self.marker.setZValue(200)
            self.sc.addItem(self.marker)
        col = PINC if kind == "pin" else QColor("#E08E0B")
        self.marker.setPen(QPen(col, 0.5))
        self.marker.setBrush(QColor(col.red(), col.green(), col.blue(), 60))
        self.marker.setPos(*pos)
        self.marker.show()

    def _hide_marker(self):
        if self.marker is not None and isValid(self.marker) and self.marker.scene() is self.sc:
            self.marker.hide()

    # ------------------------------------------------------------ modes
    def set_mode(self, mode, symkey=None, preset=None, existing=None, macro=None, keep_queue=False):
        self.cancel_wire()
        self._remove_ghost()
        if self.mode == "place" and not keep_queue and getattr(self, "chain_tag", None):
            rest = [(self.ghost_key, self.preset)] + self.queue
            self.ctrl.leave_unplaced(rest, self.chain_tag)
        if not keep_queue:
            self.queue = []
            self.chain_tag = None
        self.mode = mode
        self.preset = dict(preset or {})
        self.existing_id = existing
        self.macro = macro
        self.sc.show_pins = mode == "wire"
        self.sc.update()
        if mode in ("place", "macro"):
            self.ghost_key = symkey
            self.ghost_rot = 0
            self._make_ghost(self.mapToScene(self.mapFromGlobal(QCursor.pos())))
            self.setDragMode(QGraphicsView.NoDrag)
            self.viewport().setCursor(Qt.CrossCursor)
        elif mode in ("wire", "text"):
            self.setDragMode(QGraphicsView.NoDrag)
            self.viewport().setCursor(Qt.CrossCursor)
        else:
            self.setDragMode(QGraphicsView.RubberBandDrag)
            self.viewport().setCursor(Qt.ArrowCursor)
        self.ctrl.on_mode_changed(mode)

    def _make_ghost(self, pt):
        self._remove_ghost()
        p = self.sc.project
        s = self.snap(pt)
        if self.mode == "macro" and self.macro:
            self.ghost = MacroGhost(self.macro)
            self.ghost.setPos(s)
            self.sc.addItem(self.ghost)
            self.ctrl.status("Placing macro — click to insert (devices are re-tagged automatically), Esc cancel")
            return
        if self.existing_id:
            import copy as _c
            src = p.device(self.existing_id)
            if src is None:
                return
            dev = _c.deepcopy(src)
            dev.rot = self.ghost_rot
        else:
            dev = engine.create_device(p, self.ghost_key, self.sc.page_id, 0, 0, self.ghost_rot, add=False,
                                       **self.preset)
        dev.x, dev.y = s.x(), s.y()
        self.ghost = DeviceItem(self.sc, dev, ghost=True)
        self.sc.addItem(self.ghost)
        extra = f"  ({len(self.queue)} more function(s) of this device to place — Esc leaves them unplaced)" \
            if self.queue else ""
        self.ctrl.status(f"Placing {dev.sym.name} {p.full_tag(dev) if dev.page else dev.tag} {'-'.join(dev.conn)}"
                         f" — click to place, R rotate, Esc finish{extra}")

    def _remove_ghost(self):
        if self.ghost is not None and isValid(self.ghost) and self.ghost.scene() is not None:
            self.ghost.scene().removeItem(self.ghost)
        self.ghost = None

    def refresh_ghost(self):
        if self.mode in ("place", "macro") and (self.ghost_key or self.existing_id or self.macro):
            pos = self.ghost.pos() if (self.ghost and isValid(self.ghost)) else self.mapToScene(self.mapFromGlobal(QCursor.pos()))
            self._make_ghost(pos)

    def cancel_wire(self):
        self.w_start = None
        self.w_pts = []
        if self.preview is not None and isValid(self.preview) and self.preview.scene() is not None:
            self.preview.scene().removeItem(self.preview)
        self.preview = None

    def _update_preview(self, end_pos):
        if not self.w_start:
            return
        if self.preview is None or not isValid(self.preview) or self.preview.scene() is not self.sc:
            self.preview = QGraphicsPathItem()
            pen = QPen(QColor("#E08E0B"), 0.4, Qt.DashLine)
            self.preview.setPen(pen)
            self.preview.setZValue(150)
            self.sc.addItem(self.preview)
        raw = [self.w_start[1]] + [tuple(p) for p in self.w_pts] + [end_pos]
        path = QPainterPath(QPointF(*raw[0]))
        cur = raw[0]
        for q in raw[1:]:
            if abs(cur[0] - q[0]) > 1e-6 and abs(cur[1] - q[1]) > 1e-6:
                path.lineTo(cur[0], q[1])
            path.lineTo(*q)
            cur = q
        self.preview.setPath(path)

    def finish_wire(self, end, pos):
        start = self.w_start
        if start and (abs(start[1][0] - pos[0]) > 1e-6 or abs(start[1][1] - pos[1]) > 1e-6 or self.w_pts):
            self.ctrl.add_wire(start[0], end, list(self.w_pts))
        self.cancel_wire()
        if self.w_quick:
            self.w_quick = False
            self.set_mode("select")

    # ------------------------------------------------------------ events
    def wheelEvent(self, e):
        self.zoom(1.18 if e.angleDelta().y() > 0 else 1 / 1.18)

    def mousePressEvent(self, e):
        pt = self.mapToScene(e.position().toPoint())
        if e.button() == Qt.MiddleButton:
            self._pan = e.position()
            self.viewport().setCursor(Qt.ClosedHandCursor)
            return
        if self.mode == "macro":
            if e.button() == Qt.LeftButton and self.ghost and isValid(self.ghost):
                self.ctrl.place_macro(self.macro, self.ghost.pos().x(), self.ghost.pos().y())
            self.set_mode("select")
            return
        if self.mode == "place":
            if e.button() == Qt.LeftButton and self.ghost and isValid(self.ghost):
                x, y = self.ghost.pos().x(), self.ghost.pos().y()
                if self.existing_id:
                    self.ctrl.place_existing(self.existing_id, x, y, self.ghost_rot)
                    self.existing_id = None
                    self.set_mode("select")
                    return
                dev = self.ctrl.place_at(self.ghost_key, x, y, self.ghost_rot, self.preset)
                if self.queue:
                    self.chain_tag = self.chain_tag or dev.tag
                    key, pre = self.queue.pop(0)
                    pre = dict(pre)
                    pre["tag"] = pre.get("tag") or self.chain_tag
                    self.ghost_key, self.preset, self.ghost_rot = key, pre, 0
                elif self.preset:
                    self.chain_tag = None
                    self.set_mode("select")
                    return
                self.refresh_ghost()
            elif e.button() == Qt.RightButton:
                self.set_mode("select")
            return
        if self.mode == "text":
            if e.button() == Qt.LeftButton:
                s = self.snap(pt)
                self.ctrl.add_text(s.x(), s.y())
            self.set_mode("select")
            return
        if self.mode == "wire":
            if e.button() == Qt.RightButton:
                if self.w_start:
                    self.cancel_wire()
                else:
                    self.set_mode("select")
                return
            end, pos, kind = self.resolve(pt)
            if not self.w_start:
                self.w_start = (end, pos)
                self.w_pts = []
                self.ctrl.status("Click to add bend points, click a pin or wire to finish, double-click to end free")
            elif kind in ("pin", "wire"):
                self.finish_wire(end, pos)
            else:
                last = tuple(self.w_pts[-1]) if self.w_pts else self.w_start[1]
                if abs(last[0] - pos[0]) > 1e-6 or abs(last[1] - pos[1]) > 1e-6:
                    self.w_pts.append([pos[0], pos[1]])
            return
        # select mode
        if e.button() == Qt.LeftButton and not e.modifiers():
            pin = self.find_pin(pt, 1.3)
            if pin:
                d, pid, pos = pin
                self.set_mode("wire")
                self.w_quick = True
                self.w_start = ({"dev": d.id, "pin": pid}, pos)
                self.ctrl.status("Quick wire: click a pin to connect, click empty space for a bend, Esc to cancel")
                return
        if e.button() == Qt.LeftButton:
            tpos = {i.t.id: (i.t.x, i.t.y) for i in self.sc.text_items.values()}
            tpos.update({i.img.id: (i.img.x, i.img.y) for i in self.sc.image_items.values()})
            self._press = (self.ctrl.snapshot(), {i.dev.id: (i.dev.x, i.dev.y) for i in self.sc.dev_items.values()},
                           tpos)
        super().mousePressEvent(e)

    def mouseMoveEvent(self, e):
        pt = self.mapToScene(e.position().toPoint())
        if self._pan is not None:
            d = e.position() - self._pan
            self._pan = e.position()
            self.horizontalScrollBar().setValue(self.horizontalScrollBar().value() - int(d.x()))
            self.verticalScrollBar().setValue(self.verticalScrollBar().value() - int(d.y()))
            return
        s = self.snap(pt)
        self.ctrl.coords(s.x(), s.y())
        if self.mode in ("place", "macro") and self.ghost and isValid(self.ghost):
            self.ghost.setPos(s)
            return
        if self.mode == "wire":
            end, pos, kind = self.resolve(pt)
            if kind in ("pin", "wire"):
                self._show_marker(pos, kind)
            else:
                self._hide_marker()
            self._update_preview(pos)
            return
        if self.mode == "select" and not (e.buttons() & Qt.LeftButton):
            pin = self.find_pin(pt, 1.3)
            if pin:
                self._show_marker(pin[2])
                self.viewport().setCursor(Qt.CrossCursor)
                self.ctrl.status(f"Pin {self.sc.project.endpoint_name(pin[0], pin[1])} — click to start a wire")
            else:
                self._hide_marker()
                self.viewport().setCursor(Qt.ArrowCursor)
        super().mouseMoveEvent(e)

    def mouseReleaseEvent(self, e):
        if e.button() == Qt.MiddleButton and self._pan is not None:
            self._pan = None
            self.viewport().setCursor(Qt.CrossCursor if self.mode != "select" else Qt.ArrowCursor)
            return
        super().mouseReleaseEvent(e)
        if self._press and e.button() == Qt.LeftButton:
            snap, before, tbefore = self._press
            self._press = None
            moved = [i.dev for i in self.sc.dev_items.values() if before.get(i.dev.id) != (i.dev.x, i.dev.y)]
            tmoved = [i.t for i in self.sc.text_items.values() if tbefore.get(i.t.id) != (i.t.x, i.t.y)]
            tmoved += [i.img for i in self.sc.image_items.values() if tbefore.get(i.img.id) != (i.img.x, i.img.y)]
            if moved or tmoved:
                if moved:
                    d0 = moved[0]
                    dx, dy = d0.x - before[d0.id][0], d0.y - before[d0.id][1]
                else:
                    dx = dy = 0
                self.ctrl.commit_move(snap, [d.id for d in moved], dx, dy)

    def mouseDoubleClickEvent(self, e):
        pt = self.mapToScene(e.position().toPoint())
        if self.mode == "wire" and self.w_start:
            if self.w_pts:
                last = self.w_pts.pop()
                self.finish_wire({"x": last[0], "y": last[1]}, tuple(last))
            return
        it = self.itemAt(e.position().toPoint())
        if isinstance(it, TextItem):
            self.ctrl.edit_text(it.t)
            return
        if isinstance(it, ImageItem):
            self.ctrl.focus_properties()
            return
        if isinstance(it, DeviceItem):
            if it.tag_rect.adjusted(-1, -1, 1, 1).contains(it.mapFromScene(pt)):
                self.ctrl.rename_tag(it.dev)
            else:
                self.ctrl.device_dialog(it.dev)
            return
        if isinstance(it, WireItem):
            self.ctrl.focus_properties()
            return
        super().mouseDoubleClickEvent(e)

    def contextMenuEvent(self, e):
        if self.mode != "select":
            return
        it = self.itemAt(e.pos())
        if it is not None and not it.isSelected() and it.flags() & QGraphicsItem.ItemIsSelectable:
            self.sc.clearSelection()
            it.setSelected(True)
        self.ctrl.context_menu(it, e.globalPos(), self.mapToScene(e.pos()))

    def keyPressEvent(self, e):
        if e.key() == Qt.Key_Escape:
            if self.mode == "wire" and self.w_start and not self.w_quick:
                self.cancel_wire()
            elif self.mode != "select":
                self.w_quick = False
                self.set_mode("select")
            else:
                self.sc.clearSelection()
            return
        super().keyPressEvent(e)

    def rotate_ghost(self):
        if self.mode == "place" and self.ghost and isValid(self.ghost):
            self.ghost_rot = (self.ghost_rot + 90) % 360
            self.refresh_ghost()
            return True
        return False

    def leaveEvent(self, e):
        self._hide_marker()
        super().leaveEvent(e)

    # ------------------------------------------------------------ drag & drop from library
    def _ours(self, md):
        return any(md.hasFormat(f) for f in (MIME_SYMBOL, MIME_DEVICE, MIME_MACRO))

    def dragEnterEvent(self, e):
        if self._ours(e.mimeData()):
            e.acceptProposedAction()
        else:
            super().dragEnterEvent(e)

    def dragMoveEvent(self, e):
        if self._ours(e.mimeData()):
            e.acceptProposedAction()
        else:
            super().dragMoveEvent(e)

    def dropEvent(self, e):
        md = e.mimeData()
        s = self.snap(self.mapToScene(e.position().toPoint()))
        if md.hasFormat(MIME_SYMBOL):
            key = bytes(md.data(MIME_SYMBOL)).decode()
            self.ctrl.place_at(key, s.x(), s.y(), 0)
        elif md.hasFormat(MIME_DEVICE):
            self.ctrl.place_existing(bytes(md.data(MIME_DEVICE)).decode(), s.x(), s.y(), 0)
        elif md.hasFormat(MIME_MACRO):
            self.ctrl.place_macro_path(bytes(md.data(MIME_MACRO)).decode(), s.x(), s.y())
        else:
            super().dropEvent(e)
            return
        e.acceptProposedAction()
''')

# ====================================================================================================
# MODULE secad.ui.device_dialog
# ====================================================================================================
_SOURCES['secad.ui.device_dialog'] = (False, r'''"""EPLAN-style device properties dialog (tabs: Device, Parts, Technical data, Connection points,
Functions, Display)."""
from PySide6.QtCore import Qt
from PySide6.QtWidgets import (QDialog, QVBoxLayout, QHBoxLayout, QFormLayout, QTabWidget, QWidget, QLineEdit,
                               QComboBox, QTableWidget, QTableWidgetItem, QHeaderView, QPushButton, QLabel,
                               QDialogButtonBox, QCheckBox, QAbstractItemView, QMessageBox, QCompleter)

from .. import engine, symbols
from ..engine import _natural
from .panels import symbol_icon, make_completer


class DeviceDialog(QDialog):
    def __init__(self, ctrl, dev, parent=None):
        super().__init__(parent)
        self.ctrl = ctrl
        self.p = ctrl.project
        self.dev = dev
        sym = dev.sym
        self.setWindowTitle(f"Properties — {self.p.full_tag(dev) or sym.name}")
        self.resize(760, 560)
        lay = QVBoxLayout(self)
        head = QHBoxLayout()
        ic = QLabel()
        ic.setPixmap(symbol_icon(dev.symbol, 30).pixmap(48, 48))
        head.addWidget(ic)
        head.addWidget(QLabel(f"<b style='font-size:15px'>{self.p.full_tag(dev)}</b><br>"
                              f"<span style='color:#8A94A3'>{sym.name} · /{self.p.location(dev)}</span>"))
        head.addStretch()
        lay.addLayout(head)
        self.tabs = QTabWidget()
        lay.addWidget(self.tabs)
        self._tab_device()
        if sym.bom or dev.part_no:
            self._tab_parts()
        self._tab_tech()
        if sym.role != "link":
            self._tab_conn()
            self._tab_functions()
        self._tab_display()
        if dev.symbol == "custom_box":
            b = QPushButton("Edit pins / black box…")
            b.clicked.connect(lambda: (self.apply(), self.accept(), self.ctrl.edit_box(self.dev)))
            lay.addWidget(b)
        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel | QDialogButtonBox.Apply)
        bb.accepted.connect(self._ok)
        bb.rejected.connect(self.reject)
        bb.button(QDialogButtonBox.Apply).clicked.connect(self.apply)
        lay.addWidget(bb)

    # ------------------------------------------------------------------ tabs
    def _tab_device(self):
        d, p = self.dev, self.p
        w = QWidget()
        f = QFormLayout(w)
        self.tag = QComboBox()
        self.tag.setEditable(True)
        tags = sorted({x.tag for x in p.devices if x.tag}, key=_natural)
        if d.sym.role == "aux":
            self.tag.addItems(engine.main_tags_with_contacts(p))
        self.tag.setCurrentText(d.tag)
        self.tag.setCompleter(make_completer(tags, self.tag))
        row = QHBoxLayout()
        row.addWidget(self.tag, 1)
        if d.sym.role == "main" and d.sym.prefix:
            b = QPushButton("Next free")
            b.clicked.connect(lambda: self.tag.setCurrentText(engine.next_tag(p, d.sym.prefix, d.page or
                                                                              p.pages[0].id, d.id)))
            row.addWidget(b)
        f.addRow("Device tag (−)", row)
        pg = p.page(d.page) if d.page else None
        self.func = QLineEdit(d.func)
        self.func.setPlaceholderText(f"from page: {pg.func}" if pg and pg.func else "")
        self.func.setCompleter(make_completer(sorted({x.func for x in p.pages if x.func}), self.func))
        self.loc = QLineEdit(d.loc)
        self.loc.setPlaceholderText(f"from page: {pg.loc}" if pg and pg.loc else "")
        self.loc.setCompleter(make_completer(sorted({x.loc for x in p.pages if x.loc}), self.loc))
        f.addRow("Function (=)", self.func)
        f.addRow("Location (+)", self.loc)
        from PySide6.QtWidgets import QPlainTextEdit
        self.desc = QPlainTextEdit(d.description)
        self.desc.setMaximumHeight(62)
        self.desc.setPlaceholderText("e.g.  MOTHERBOARD\nFAN COIL UNIT\nGUEST CABIN AFT PORT")
        f.addRow("Function text\n(multi-line)", self.desc)
        # symbol variant: same role and same number of pins
        self.symbol = QComboBox()
        same = [s for s in symbols.LIB.values() if s.role == d.sym.role and len(s.pins) == len(d.sym.pins)
                and s.key != d.symbol]
        same.insert(0, symbols.get(d.symbol))
        for s in same:
            self.symbol.addItem(symbol_icon(s.key, 16), s.name, s.key)
        self.symbol.setCurrentIndex(max(0, [s.key for s in same].index(d.symbol)))
        f.addRow("Symbol", self.symbol)
        self.rot = QComboBox()
        self.rot.addItems(["0°", "90°", "180°", "270°"])
        self.rot.setCurrentIndex(d.rot // 90)
        f.addRow("Rotation", self.rot)
        if d.sym.role == "terminal":
            self.term = QLineEdit(d.props.get("Terminal", ""))
            f.addRow("Terminal number", self.term)
        if d.sym.role == "channel":
            self.addr = QLineEdit(d.props.get("Address", ""))
            f.addRow("PLC address", self.addr)
            self.signal = QLineEdit(d.props.get("Signal", ""))
            f.addRow("Signal text", self.signal)
        if d.sym.role == "link":
            self.pot = QComboBox()
            self.pot.setEditable(True)
            self.pot.addItems(sorted({x.props.get("Potential", "") for x in p.devices if x.sym.role == "link"}))
            self.pot.setCurrentText(d.props.get("Potential", ""))
            f.addRow("Potential name", self.pot)
        self.tabs.addTab(w, "Device")

    def _tab_parts(self):
        d = self.dev
        w = QWidget()
        v = QVBoxLayout(w)
        v.addWidget(QLabel("First row is the main part. Add accessories / additional parts below "
                           "(they appear in the parts list, summarized parts list and order list)."))
        self.parts = QTableWidget(0, 4)
        self.parts.setHorizontalHeaderLabels(["Part number", "Qty", "Manufacturer", "Designation"])
        self.parts.horizontalHeader().setSectionResizeMode(3, QHeaderView.Stretch)
        self.parts.setColumnWidth(0, 170)
        self.parts.setColumnWidth(1, 50)
        self.parts.setColumnWidth(2, 140)
        self.parts.setSelectionBehavior(QAbstractItemView.SelectRows)
        rows = d.all_parts()
        for r in rows:
            self._add_part_row(r.get("part_no", ""), r.get("qty", "1"))
        v.addWidget(self.parts)
        row = QHBoxLayout()
        for t, fn in (("Add from parts database…", self._pick_part), ("Add accessories of main part",
                                                                       self._add_accessories),
                      ("Remove", lambda: self.parts.removeRow(self.parts.currentRow())),
                      ("Move up", lambda: self._move(-1)), ("Move down", lambda: self._move(1))):
            b = QPushButton(t)
            b.clicked.connect(fn)
            row.addWidget(b)
        row.addStretch()
        v.addLayout(row)
        self.parts.itemChanged.connect(self._part_changed)
        self.tabs.addTab(w, "Parts")

    def _add_part_row(self, pn, qty="1"):
        info = self.ctrl.parts.get(pn) or {}
        r = self.parts.rowCount()
        self.parts.blockSignals(True)
        self.parts.insertRow(r)
        it = QTableWidgetItem(pn)
        self.parts.setItem(r, 0, it)
        self.parts.setItem(r, 1, QTableWidgetItem(str(qty)))
        for c, k in ((2, "manufacturer"), (3, "description")):
            x = QTableWidgetItem(info.get(k, "") if info else ("(not in database)" if pn and c == 3 else ""))
            x.setFlags(x.flags() & ~Qt.ItemIsEditable)
            self.parts.setItem(r, c, x)
        self.parts.blockSignals(False)

    def _part_changed(self, it):
        if it.column() == 0:
            info = self.ctrl.parts.get(it.text().strip()) or {}
            self.parts.blockSignals(True)
            self.parts.item(it.row(), 2).setText(info.get("manufacturer", ""))
            self.parts.item(it.row(), 3).setText(info.get("description", "") or "(not in database)")
            self.parts.blockSignals(False)

    def _pick_part(self):
        from .parts_manager import PartsManager
        dlg = PartsManager(self.ctrl, self, pick_prefix=self.dev.sym.prefix)
        if dlg.exec() and dlg.chosen:
            self._add_part_row(dlg.chosen["part_no"], "1")

    def _add_accessories(self):
        if self.parts.rowCount() == 0:
            return
        main = self.ctrl.parts.get(self.parts.item(0, 0).text().strip()) or {}
        acc = [a.strip() for a in (main.get("accessories") or "").replace(";", ",").split(",") if a.strip()]
        if not acc:
            QMessageBox.information(self, "Accessories", "The main part has no accessories defined in the parts "
                                                         "database (Parts management → Accessories tab).")
            return
        have = {self.parts.item(r, 0).text() for r in range(self.parts.rowCount())}
        for a in acc:
            if a not in have:
                self._add_part_row(a, "1")

    def _move(self, d):
        r = self.parts.currentRow()
        j = r + d
        if r < 0 or not (0 <= j < self.parts.rowCount()):
            return
        vals = [[(self.parts.item(x, c).text() if self.parts.item(x, c) else "") for c in range(2)] for x in (r, j)]
        self.parts.blockSignals(True)
        for x, v in zip((j, r), vals):
            self.parts.item(x, 0).setText(v[0])
            self.parts.item(x, 1).setText(v[1])
        self.parts.blockSignals(False)
        for x in (r, j):
            self._part_changed(self.parts.item(x, 0))
        self.parts.selectRow(j)

    def _tab_tech(self):
        w = QWidget()
        v = QVBoxLayout(w)
        self.props = QTableWidget(0, 2)
        self.props.setHorizontalHeaderLabels(["Property", "Value"])
        self.props.horizontalHeader().setSectionResizeMode(1, QHeaderView.Stretch)
        skip = {"Terminal", "Address", "Signal", "Potential"}
        for k, val in self.dev.props.items():
            if k.startswith("_") or k in skip:
                continue
            r = self.props.rowCount()
            self.props.insertRow(r)
            self.props.setItem(r, 0, QTableWidgetItem(k))
            self.props.setItem(r, 1, QTableWidgetItem(str(val)))
        v.addWidget(self.props)
        row = QHBoxLayout()
        b = QPushButton("+ Property")
        b.clicked.connect(lambda: (self.props.insertRow(self.props.rowCount()),
                                   self.props.setItem(self.props.rowCount() - 1, 0, QTableWidgetItem("New"))))
        row.addWidget(b)
        b = QPushButton("− Remove")
        b.clicked.connect(lambda: self.props.removeRow(self.props.currentRow()))
        row.addWidget(b)
        b = QPushButton("Copy technical data from part")
        b.clicked.connect(self._tech_from_part)
        row.addWidget(b)
        row.addStretch()
        v.addLayout(row)
        self.tabs.addTab(w, "Technical data")

    def _tech_from_part(self):
        pn = self.parts.item(0, 0).text().strip() if hasattr(self, "parts") and self.parts.rowCount() else self.dev.part_no
        info = self.ctrl.parts.get(pn) or {}
        for k, lbl in (("rating", "Technical characteristics"), ("voltage", "Voltage"), ("current", "Current"),
                       ("power", "Power"), ("coil_voltage", "Coil voltage")):
            if info.get(k):
                r = self.props.rowCount()
                self.props.insertRow(r)
                self.props.setItem(r, 0, QTableWidgetItem(lbl))
                self.props.setItem(r, 1, QTableWidgetItem(info[k]))

    def _tab_conn(self):
        d, p = self.dev, self.p
        w = QWidget()
        v = QVBoxLayout(w)
        self.conn = QTableWidget(len(d.sym.pins), 3)
        self.conn.setHorizontalHeaderLabels(["Pin", "Designation", "Connected to"])
        self.conn.horizontalHeader().setSectionResizeMode(2, QHeaderView.Stretch)
        nl = engine.Netlist(p)
        for i, (pid, *_rest) in enumerate(d.sym.pins):
            a = QTableWidgetItem(pid)
            a.setFlags(a.flags() & ~Qt.ItemIsEditable)
            self.conn.setItem(i, 0, a)
            self.conn.setItem(i, 1, QTableWidgetItem(p.pin_label(d, pid) if d.sym.role != "terminal" else
                                                     (d.conn[i] if i < len(d.conn) else "")))
            others = [p.endpoint_name(p.device(did), op) for did, op in nl.connected_pins(d.id, pid) if p.device(did)]
            net = nl.net_of_pin(d.id, pid)
            txt = (f"[{net['name']}]  " if net else "") + ", ".join(others[:6]) + (" …" if len(others) > 6 else "")
            c = QTableWidgetItem(txt or "— not connected —")
            c.setFlags(c.flags() & ~Qt.ItemIsEditable)
            self.conn.setItem(i, 2, c)
        v.addWidget(self.conn)
        self.tabs.addTab(w, "Connection points")

    def _tab_functions(self):
        d, p = self.dev, self.p
        w = QWidget()
        v = QVBoxLayout(w)
        v.addWidget(QLabel("All functions (symbols) belonging to this device tag. Unplaced functions can be "
                           "placed from here or dragged from the Device navigator."))
        self.funcs = QTableWidget(0, 4)
        self.funcs.setHorizontalHeaderLabels(["Function", "Connection points", "Page/column", "Status"])
        self.funcs.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        self.funcs.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.funcs.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self._func_ids = []
        for f in sorted(p.functions_of(d), key=lambda x: (not x.page, p.page_no(x.page), x.x)):
            r = self.funcs.rowCount()
            self.funcs.insertRow(r)
            cp = f.props.get("Address", "") if f.sym.role == "channel" else "-".join(
                p.pin_label(f, pid) for pid, *_ in f.sym.pins)
            for c, val in enumerate((f.sym.name, cp, "/" + p.location(f), "placed" if f.page else "UNPLACED")):
                self.funcs.setItem(r, c, QTableWidgetItem(val))
            self._func_ids.append(f.id)
        v.addWidget(self.funcs)
        row = QHBoxLayout()
        b = QPushButton("Go to")
        b.clicked.connect(self._goto_func)
        row.addWidget(b)
        b = QPushButton("Place selected…")
        b.clicked.connect(self._place_func)
        row.addWidget(b)
        b = QPushButton("Add contact (NO)")
        b.clicked.connect(lambda: self._add_func("contact_no"))
        row.addWidget(b)
        b = QPushButton("Add contact (NC)")
        b.clicked.connect(lambda: self._add_func("contact_nc"))
        row.addWidget(b)
        row.addStretch()
        v.addLayout(row)
        self.tabs.addTab(w, "Functions")

    def _sel_func(self):
        r = self.funcs.currentRow()
        return self._func_ids[r] if 0 <= r < len(self._func_ids) else None

    def _goto_func(self):
        fid = self._sel_func()
        f = self.p.device(fid) if fid else None
        if f and f.page:
            self.accept()
            self.ctrl.goto_device(fid)

    def _place_func(self):
        fid = self._sel_func()
        f = self.p.device(fid) if fid else None
        if f and not f.page:
            self.apply()
            self.accept()
            self.ctrl.arm_existing(fid)

    def _add_func(self, key):
        self.apply()
        self.ctrl.add_unplaced_function(self.dev, key)
        self.accept()

    def _tab_display(self):
        d = self.dev
        w = QWidget()
        v = QVBoxLayout(w)
        self.show_desc = QCheckBox("Show function text on the drawing")
        self.show_desc.setChecked(not d.props.get("_hide_desc"))
        self.show_tech = QCheckBox("Show technical value on the drawing")
        self.show_tech.setChecked(not d.props.get("_hide_tech"))
        self.show_pins = QCheckBox("Show connection point designations")
        self.show_pins.setChecked(not d.props.get("_hide_pins"))
        self.show_part = QCheckBox("Show part number above the tag (like EPLAN)")
        self.show_part.setChecked(bool(d.props.get("_show_part")))
        for c in (self.show_desc, self.show_tech, self.show_pins, self.show_part):
            v.addWidget(c)
        v.addStretch()
        self.tabs.addTab(w, "Display")

    # ------------------------------------------------------------------ apply
    def collect(self):
        d = self.dev
        out = {"tag": self.tag.currentText().strip(), "func": self.func.text().strip().lstrip("="),
               "loc": self.loc.text().strip().lstrip("+"), "description": self.desc.toPlainText().strip(),
               "symbol": self.symbol.currentData(), "rot": self.rot.currentIndex() * 90}
        props = {k: v for k, v in d.props.items() if k.startswith("_") or k in ("Terminal", "Address", "Signal",
                                                                                   "Potential")}
        for r in range(self.props.rowCount()):
            k = self.props.item(r, 0)
            val = self.props.item(r, 1)
            if k and k.text().strip():
                props[k.text().strip()] = val.text() if val else ""
        for flag, cb in (("_hide_desc", self.show_desc), ("_hide_tech", self.show_tech), ("_hide_pins", self.show_pins)):
            if cb.isChecked():
                props.pop(flag, None)
            else:
                props[flag] = "1"
        if self.show_part.isChecked():
            props["_show_part"] = "1"
        else:
            props.pop("_show_part", None)
        if hasattr(self, "term"):
            props["Terminal"] = self.term.text().strip()
        if hasattr(self, "addr"):
            props["Address"] = self.addr.text().strip()
            props["Signal"] = self.signal.text()
        if hasattr(self, "pot"):
            props["Potential"] = self.pot.currentText().strip()
        out["props"] = props
        if hasattr(self, "conn") and d.sym.role != "terminal" and d.symbol != "custom_box":
            out["conn"] = [(self.conn.item(i, 1).text().strip() if self.conn.item(i, 1) else "")
                           for i in range(self.conn.rowCount())]
        if hasattr(self, "parts"):
            rows = []
            for r in range(self.parts.rowCount()):
                pn = self.parts.item(r, 0).text().strip() if self.parts.item(r, 0) else ""
                q = self.parts.item(r, 1).text().strip() if self.parts.item(r, 1) else "1"
                if pn:
                    rows.append({"part_no": pn, "qty": q or "1",
                                 "manufacturer": self.parts.item(r, 2).text() if self.parts.item(r, 2) else ""})
            out["parts"] = rows
        return out

    def apply(self):
        self.ctrl.apply_device_dialog(self.dev, self.collect())
        self.dev = self.ctrl.project.device(self.dev.id) or self.dev
        self.p = self.ctrl.project

    def _ok(self):
        self.apply()
        self.accept()
''')

# ====================================================================================================
# MODULE secad.ui.dialogs
# ====================================================================================================
_SOURCES['secad.ui.dialogs'] = (False, r'''"""Dialogs: project properties, page properties, parts database, reports."""
from PySide6.QtCore import Qt
from PySide6.QtWidgets import (QDialog, QVBoxLayout, QHBoxLayout, QFormLayout, QLineEdit, QComboBox, QDialogButtonBox,
                               QTabWidget, QWidget, QTableWidget, QTableWidgetItem, QPushButton, QLabel, QHeaderView,
                               QFileDialog, QMessageBox, QAbstractItemView, QCheckBox, QDoubleSpinBox, QPlainTextEdit,
                               QListWidget)

from .. import partsdb, reports


class ProjectDialog(QDialog):
    def __init__(self, project, parent=None, new=False):
        super().__init__(parent)
        self.setWindowTitle("New project" if new else "Project properties")
        self.project = project
        self.resize(640, 560)
        lay = QVBoxLayout(self)
        tabs = QTabWidget()
        lay.addWidget(tabs)
        w = QWidget()
        f = QFormLayout(w)
        self.e = {}
        for k, lbl in (("name", "Project name"), ("yacht_model", "Yacht model"), ("hull", "Hull number"),
                       ("customer", "Customer"), ("description", "Description"),
                       ("discipline", "Discipline (title block)"), ("drawn_by", "Designed by"),
                       ("checked_by", "Checked by"), ("checked_date", "Checked date"),
                       ("approved_by", "Last modified by"), ("last_mod", "Last modified date"),
                       ("revision", "Revision"), ("date", "Date"), ("company", "Company")):
            e = QLineEdit(project.info.get(k, ""))
            self.e[k] = e
            f.addRow(lbl, e)
        tabs.addTab(w, "Project")
        w = QWidget()
        f = QFormLayout(w)
        from .. import engine as _eng
        self.tagfmt = QComboBox()
        self.tagfmt.setEditable(True)
        for fmt, lbl in _eng.TAG_FORMATS:
            self.tagfmt.addItem(lbl, fmt)
        cur = _eng.tag_format(project)
        idx = next((i for i, (f_, _) in enumerate(_eng.TAG_FORMATS) if f_ == cur), -1)
        if idx >= 0:
            self.tagfmt.setCurrentIndex(idx)
        else:
            self.tagfmt.setEditText(cur)
        f.addRow("Device tag (DT) format", self.tagfmt)
        self.tag_example = QLabel()
        self.tag_example.setStyleSheet("color:#1F6FEB")
        f.addRow("", self.tag_example)
        f.addRow("", QLabel("<span style='color:#8A94A3'>Tokens: {L} letter · {N} number · {P} page · "
                            "{F} function digits (=E73 → 73) · {FUNC} function · {LOC} location.<br>"
                            "You can always type any custom tag on a device — this only sets the automatic "
                            "suggestion.</span>"))
        self.tagfmt.currentIndexChanged.connect(self._example)
        self.tagfmt.editTextChanged.connect(self._example)
        self.pagenum = QComboBox()
        self.pagenum.addItems(["Continuous (1, 2, 3 … for the whole project)",
                               "Per function, like EPLAN (=E73/1, =E73/2 … )"])
        self.pagenum.setCurrentIndex(1 if project.settings.get("page_numbering") == "function" else 0)
        f.addRow("Page numbering", self.pagenum)
        self.col0 = QCheckBox("Column numbers start at 0 (0 … 9)")
        self.col0.setChecked(bool(project.settings.get("columns_from_zero")))
        f.addRow("", self.col0)
        self.grid = QComboBox()
        self.grid.addItems(["2.5", "5"])
        self.grid.setCurrentText(f"{float(project.settings.get('grid', 5)):g}")
        f.addRow("Grid (mm)", self.grid)
        self.csa = QLineEdit(project.settings.get("default_csa", "1.0"))
        f.addRow("Default wire CSA mm²", self.csa)
        self.col = QLineEdit(project.settings.get("default_colour", "BK"))
        f.addRow("Default wire colour", self.col)
        tabs.addTab(w, "Settings")
        # wiring rules
        w = QWidget()
        vl = QVBoxLayout(w)
        self.autoconn = QCheckBox("Auto-connect: connect pins that face each other (or face a wire) automatically "
                                  "when symbols are placed or moved")
        self.autoconn.setChecked(bool(project.settings.get("autoconnect", True)))
        vl.addWidget(self.autoconn)
        vl.addWidget(QLabel("Wire colour / CSA rules by potential name (regular expression, first match wins). "
                            "Used when a wire has no explicit colour / CSA."))
        self.rules = QTableWidget(0, 3)
        self.rules.setHorizontalHeaderLabels(["Potential pattern", "Colour", "CSA mm²"])
        self.rules.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        for rule in project.settings.get("colour_rules", []):
            i = self.rules.rowCount()
            self.rules.insertRow(i)
            for j in range(3):
                self.rules.setItem(i, j, QTableWidgetItem(rule[j] if j < len(rule) else ""))
        vl.addWidget(self.rules)
        hb = QHBoxLayout()
        b = QPushButton("+ Rule")
        b.clicked.connect(lambda: self.rules.insertRow(self.rules.rowCount()))
        hb.addWidget(b)
        b = QPushButton("− Remove")
        b.clicked.connect(lambda: self.rules.removeRow(self.rules.currentRow()))
        hb.addWidget(b)
        hb.addStretch()
        vl.addLayout(hb)
        tabs.addTab(w, "Wiring rules")
        # structure identifiers
        w = QWidget()
        vl = QVBoxLayout(w)
        vl.addWidget(QLabel("Descriptions of functions (=) and locations (+) — used in the structure identifier "
                            "overview."))
        self.struct = QTableWidget(0, 2)
        self.struct.setHorizontalHeaderLabels(["Identifier", "Description"])
        self.struct.horizontalHeader().setSectionResizeMode(1, QHeaderView.Stretch)
        ids = dict(project.settings.get("structure", {}))
        for pg in project.pages:
            if pg.func:
                ids.setdefault("=" + pg.func, "")
            if pg.loc:
                ids.setdefault("+" + pg.loc, "")
        for k in sorted(ids):
            i = self.struct.rowCount()
            self.struct.insertRow(i)
            self.struct.setItem(i, 0, QTableWidgetItem(k))
            self.struct.setItem(i, 1, QTableWidgetItem(ids[k]))
        vl.addWidget(self.struct)
        b = QPushButton("+ Identifier")
        b.clicked.connect(lambda: self.struct.insertRow(self.struct.rowCount()))
        vl.addWidget(b)
        tabs.addTab(w, "Structure identifiers")
        w = QWidget()
        vl = QVBoxLayout(w)
        vl.addWidget(QLabel("Revision history (shown in the PDF cover sheet)"))
        self.revs = QTableWidget(0, 4)
        self.revs.setHorizontalHeaderLabels(["Rev", "Date", "Description", "By"])
        self.revs.horizontalHeader().setSectionResizeMode(2, QHeaderView.Stretch)
        for r in project.revisions:
            i = self.revs.rowCount()
            self.revs.insertRow(i)
            for j, k in enumerate(("rev", "date", "text", "by")):
                self.revs.setItem(i, j, QTableWidgetItem(r.get(k, "")))
        vl.addWidget(self.revs)
        hb = QHBoxLayout()
        b = QPushButton("+ Revision")
        b.clicked.connect(self._add_rev)
        hb.addWidget(b)
        b = QPushButton("− Remove")
        b.clicked.connect(lambda: self.revs.removeRow(self.revs.currentRow()))
        hb.addWidget(b)
        hb.addStretch()
        vl.addLayout(hb)
        tabs.addTab(w, "Revisions")
        self.demo = None
        if new:
            self.demo = QCheckBox("Start from the marine example project (DC distribution, bilge, shore power, "
                                  "motor starter, cable schedule)")
            lay.addWidget(self.demo)
        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.accepted.connect(self.accept)
        bb.rejected.connect(self.reject)
        lay.addWidget(bb)
        self._example()

    def _fmt(self):
        t = self.tagfmt.currentText()
        d = self.tagfmt.currentData()
        if d and self.tagfmt.itemText(self.tagfmt.currentIndex()) == t:
            return d
        return t.strip()

    def _example(self, *a):
        from .. import engine as _eng
        fmt = self._fmt()
        if "{" not in fmt:
            self.tag_example.setText("")
            return
        pid = self.project.pages[0].id if self.project.pages else None
        ex = [_eng.format_tag(self.project, fmt, L, pid, n) for L, n in (("K", 1), ("W", 3), ("Q", 12))]
        self.tag_example.setText("Example on page 1:  " + "   ".join(ex))

    def _add_rev(self):
        i = self.revs.rowCount()
        self.revs.insertRow(i)
        self.revs.setItem(i, 0, QTableWidgetItem(self.e["revision"].text()))
        self.revs.setItem(i, 1, QTableWidgetItem(self.e["date"].text()))
        self.revs.setItem(i, 2, QTableWidgetItem(""))
        self.revs.setItem(i, 3, QTableWidgetItem(self.e["drawn_by"].text()))

    def apply(self, project=None):
        p = project or self.project
        for k, e in self.e.items():
            p.info[k] = e.text()
        p.settings["tag_format"] = self._fmt() or "-{L}{N}"
        p.settings["tagging"] = "page" if "{P}" in p.settings["tag_format"] else "sequential"
        p.settings["page_numbering"] = "function" if self.pagenum.currentIndex() == 1 else "global"
        p.settings["columns_from_zero"] = self.col0.isChecked()
        p.settings["grid"] = float(self.grid.currentText())
        p.settings["default_csa"] = self.csa.text()
        p.settings["default_colour"] = self.col.text()
        p.settings["autoconnect"] = self.autoconn.isChecked()
        rules = []
        for i in range(self.rules.rowCount()):
            vals = [(self.rules.item(i, j).text() if self.rules.item(i, j) else "") for j in range(3)]
            if vals[0].strip():
                rules.append(vals)
        p.settings["colour_rules"] = rules
        st = {}
        for i in range(self.struct.rowCount()):
            k = self.struct.item(i, 0).text().strip() if self.struct.item(i, 0) else ""
            if k:
                st[k] = self.struct.item(i, 1).text() if self.struct.item(i, 1) else ""
        p.settings["structure"] = st
        revs = []
        for i in range(self.revs.rowCount()):
            vals = [(self.revs.item(i, j).text() if self.revs.item(i, j) else "") for j in range(4)]
            revs.append(dict(zip(("rev", "date", "text", "by"), vals)))
        p.revisions = revs


class PageDialog(QDialog):
    def __init__(self, page, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Page properties")
        f = QFormLayout(self)
        self.title = QLineEdit(page.title)
        self.func = QLineEdit(page.func)
        self.func.setPlaceholderText("e.g. PWR, BLG, NAV")
        self.loc = QLineEdit(page.loc)
        self.loc.setPlaceholderText("e.g. ER, FLY, SAL, MDP")
        self.number = QLineEdit(getattr(page, "number", ""))
        self.number.setPlaceholderText("automatic")
        f.addRow("Page title", self.title)
        f.addRow("Function (=)", self.func)
        f.addRow("Location (+)", self.loc)
        f.addRow("Page number", self.number)
        f.addRow(QLabel("<span style='color:#8A94A3'>Devices on this page inherit = and + unless they override them."
                        "</span>"))
        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.accepted.connect(self.accept)
        bb.rejected.connect(self.reject)
        f.addRow(bb)
        self.resize(420, 180)


class PartsDialog(QDialog):
    """Browse / edit the parts database. In pick mode returns the chosen record."""

    def __init__(self, db, parent=None, pick_prefix=None):
        super().__init__(parent)
        self.db = db
        self.pick = pick_prefix is not None
        self.chosen = None
        self.setWindowTitle("Select part" if self.pick else "Parts database")
        self.resize(1000, 560)
        lay = QVBoxLayout(self)
        top = QHBoxLayout()
        self.search = QLineEdit()
        self.search.setPlaceholderText("Search part number, manufacturer, description…")
        self.search.setClearButtonEnabled(True)
        self.search.textChanged.connect(self.load)
        top.addWidget(self.search, 1)
        self.only = QCheckBox(f"Only letter code '{pick_prefix}'" if pick_prefix else "")
        self.only.setVisible(bool(pick_prefix))
        self.only.setChecked(bool(pick_prefix))
        self.only.toggled.connect(self.load)
        self.prefix = pick_prefix
        top.addWidget(self.only)
        lay.addLayout(top)
        self.table = QTableWidget(0, len(partsdb.FIELDS))
        self.table.setHorizontalHeaderLabels([l for _, l in partsdb.FIELDS])
        self.table.horizontalHeader().setSectionResizeMode(2, QHeaderView.Stretch)
        self.table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table.setAlternatingRowColors(True)
        self.table.verticalHeader().hide()
        if self.pick:
            self.table.setEditTriggers(QAbstractItemView.NoEditTriggers)
            self.table.itemDoubleClicked.connect(lambda *_: self._choose())
        else:
            self.table.itemChanged.connect(self._changed)
        lay.addWidget(self.table)
        bar = QHBoxLayout()
        if not self.pick:
            for t, s in (("+ New part", self._new), ("Delete", self._delete), ("Import CSV…", self._import),
                         ("Export CSV…", self._export)):
                b = QPushButton(t)
                b.clicked.connect(s)
                bar.addWidget(b)
        bar.addStretch()
        lbl = QLabel(f"<span style='color:#8A94A3'>Database: {db.path}</span>")
        bar.addWidget(lbl)
        if self.pick:
            b = QPushButton("Select")
            b.setDefault(True)
            b.clicked.connect(self._choose)
            bar.addWidget(b)
        b = QPushButton("Close" if not self.pick else "Cancel")
        b.clicked.connect(self.reject)
        bar.addWidget(b)
        lay.addLayout(bar)
        self._loading = False
        self.load()

    def load(self, *a):
        self._loading = True
        rows = self.db.search(self.search.text(), self.prefix if (self.pick and self.only.isChecked()) else "")
        self.table.setRowCount(0)
        for r in rows:
            i = self.table.rowCount()
            self.table.insertRow(i)
            for j, (k, _) in enumerate(partsdb.FIELDS):
                it = QTableWidgetItem(r.get(k) or "")
                if j == 0:
                    it.setData(Qt.UserRole, r["part_no"])
                self.table.setItem(i, j, it)
        self.table.resizeColumnsToContents()
        self.table.horizontalHeader().setSectionResizeMode(2, QHeaderView.Stretch)
        self._loading = False

    def _row(self, i):
        return {k: (self.table.item(i, j).text() if self.table.item(i, j) else "")
                for j, (k, _) in enumerate(partsdb.FIELDS)}

    def _changed(self, it):
        if self._loading:
            return
        i = it.row()
        rec = self._row(i)
        old = self.table.item(i, 0).data(Qt.UserRole)
        if not rec["part_no"]:
            return
        if old and old != rec["part_no"]:
            self.db.delete(old)
        self.db.upsert(rec)
        self.table.item(i, 0).setData(Qt.UserRole, rec["part_no"])

    def _new(self):
        n = 1
        while self.db.get(f"NEW-{n}"):
            n += 1
        self.db.upsert({"part_no": f"NEW-{n}"})
        self.search.setText("")
        self.load()
        for i in range(self.table.rowCount()):
            if self.table.item(i, 0).text() == f"NEW-{n}":
                self.table.selectRow(i)
                self.table.editItem(self.table.item(i, 0))

    def _delete(self):
        rows = sorted({i.row() for i in self.table.selectedIndexes()})
        if rows and QMessageBox.question(self, "Delete", f"Delete {len(rows)} part(s)?") == QMessageBox.Yes:
            for i in rows:
                self.db.delete(self.table.item(i, 0).text())
            self.load()

    def _import(self):
        path, _ = QFileDialog.getOpenFileName(self, "Import parts", "", "CSV (*.csv)")
        if path:
            n = self.db.import_csv(path)
            self.load()
            QMessageBox.information(self, "Import", f"{n} parts imported.")

    def _export(self):
        path, _ = QFileDialog.getSaveFileName(self, "Export parts", "parts.csv", "CSV (*.csv)")
        if path:
            n = self.db.export_csv(path)
            QMessageBox.information(self, "Export", f"{n} parts exported.")

    def _choose(self):
        i = self.table.currentRow()
        if i < 0:
            return
        self.chosen = self._row(i)
        self.accept()


class ReportsDialog(QDialog):
    """All report types (EPLAN-style) — pick on the left, view on the right, export to CSV / Excel / PDF."""

    def __init__(self, ctrl, parent=None, start=None):
        super().__init__(parent)
        from PySide6.QtWidgets import QSplitter, QStackedWidget
        self.ctrl = ctrl
        self.setWindowTitle("Reports")
        self.resize(1280, 700)
        lay = QVBoxLayout(self)
        split = QSplitter(Qt.Horizontal)
        self.list = QListWidget()
        self.list.setMaximumWidth(280)
        self.stack = QStackedWidget()
        self.list.currentRowChanged.connect(self.stack.setCurrentIndex)
        split.addWidget(self.list)
        split.addWidget(self.stack)
        split.setSizes([260, 1000])
        lay.addWidget(split)
        bar = QHBoxLayout()
        for t, s in (("Refresh", self.load), ("Export this report to CSV…", self.export_csv),
                     ("Export all reports to Excel…", self.export_xlsx), ("Export PDF (drawings + reports)…",
                                                                          self.ctrl.export_pdf)):
            b = QPushButton(t)
            b.clicked.connect(s)
            bar.addWidget(b)
        bar.addStretch()
        b = QPushButton("Close")
        b.clicked.connect(self.accept)
        bar.addWidget(b)
        lay.addLayout(bar)
        self.data = {}
        self.load()
        names = list(reports.REPORTS)
        start = reports.ALIASES.get(start, start)
        self.list.setCurrentRow(names.index(start) if start in names else 0)

    def load(self):
        cur = max(0, self.list.currentRow())
        self.list.clear()
        while self.stack.count():
            w = self.stack.widget(0)
            self.stack.removeWidget(w)
            w.deleteLater()
        for name, fn in reports.REPORTS.items():
            hdr, rows = fn(self.ctrl.project, self.ctrl.parts)
            self.data[name] = (hdr, rows)
            t = QTableWidget(len(rows), len(hdr))
            t.setHorizontalHeaderLabels(hdr)
            t.setEditTriggers(QAbstractItemView.NoEditTriggers)
            t.setAlternatingRowColors(True)
            t.verticalHeader().setDefaultSectionSize(22)
            for i, r in enumerate(rows):
                for j, v in enumerate(r):
                    t.setItem(i, j, QTableWidgetItem(str(v)))
            t.setSortingEnabled(True)
            t.horizontalHeader().setSortIndicator(-1, Qt.AscendingOrder)
            t.resizeColumnsToContents()
            for j in range(len(hdr)):
                t.setColumnWidth(j, min(t.columnWidth(j), 380))
            self.stack.addWidget(t)
            self.list.addItem(f"{name}   ({len(rows)})")
        self.list.setCurrentRow(cur)

    def export_csv(self):
        name = list(reports.REPORTS)[self.list.currentRow()]
        fn = name.replace("/", "-").replace(" ", "_")
        path, _ = QFileDialog.getSaveFileName(self, "Export CSV", self.ctrl.default_name(f"_{fn}.csv"), "CSV (*.csv)")
        if path:
            reports.export_csv(*self.data[name], path)

    def export_xlsx(self):
        self.ctrl.export_excel()
''')

# ====================================================================================================
# MODULE secad.ui.draw
# ====================================================================================================
_SOURCES['secad.ui.draw'] = (False, r'''"""Shared painting helpers (screen, icons, PDF)."""
from PySide6.QtCore import Qt, QRectF, QPointF
from PySide6.QtGui import QPen, QBrush, QColor, QFont, QPainterPath, QPolygonF, QFontMetricsF

from .. import model

NAVY = QColor("#0B2545")
ACCENT = QColor("#1F6FEB")
LINE = QColor("#111111")
_REF = 100.0  # reference pixel size for fonts, scaled down to mm


def font(bold=False, family="Arial"):
    f = QFont(family)
    f.setPixelSize(int(_REF))
    f.setBold(bold)
    return f


def text(painter, x, y, s, size=2.5, align="l", bold=False, color=None, valign="c"):
    """Draw text with height `size` (mm) anchored at (x, y). align: l|c|r, valign: t|c|b"""
    if not s:
        return
    painter.save()
    if color is not None:
        painter.setPen(QPen(color))
    painter.translate(x, y)
    k = size / _REF * 1.35
    painter.scale(k, k)
    f = font(bold)
    painter.setFont(f)
    fm = QFontMetricsF(f)
    w = fm.horizontalAdvance(s)
    h = fm.height()
    dx = {"l": 0, "c": -w / 2, "r": -w}[align]
    dy = {"t": 0, "c": -h / 2, "b": -h}[valign]
    painter.drawText(QRectF(dx, dy, w + 2, h), Qt.AlignLeft | Qt.AlignVCenter, s)
    painter.restore()


def text_width(s, size):
    fm = QFontMetricsF(font())
    return fm.horizontalAdvance(s) * size / _REF * 1.35


def draw_prims(painter, prims, color=LINE, width=0.35):
    pen = QPen(color, width)
    pen.setCapStyle(Qt.RoundCap)
    pen.setJoinStyle(Qt.RoundJoin)
    dash = QPen(pen)
    dash.setStyle(Qt.DashLine)
    dash.setWidthF(width * 0.8)
    painter.setBrush(Qt.NoBrush)
    for pr in prims:
        k = pr[0]
        if k == "L":
            painter.setPen(pen)
            painter.drawLine(QPointF(pr[1], pr[2]), QPointF(pr[3], pr[4]))
        elif k == "D":
            painter.setPen(dash)
            painter.drawLine(QPointF(pr[1], pr[2]), QPointF(pr[3], pr[4]))
        elif k == "R":
            painter.setPen(pen)
            painter.drawRect(QRectF(pr[1], pr[2], pr[3], pr[4]))
        elif k == "C":
            painter.setPen(pen)
            painter.drawEllipse(QPointF(pr[1], pr[2]), pr[3], pr[3])
        elif k == "A":
            painter.setPen(pen)
            painter.drawArc(QRectF(pr[1], pr[2], pr[3], pr[4]), int(pr[5] * 16), int(pr[6] * 16))
        elif k == "P":
            painter.setPen(pen)
            painter.setBrush(QBrush(color) if pr[2] else Qt.NoBrush)
            painter.drawPolygon(QPolygonF([QPointF(x, y) for x, y in pr[1]]))
            painter.setBrush(Qt.NoBrush)
        elif k == "T":
            painter.setPen(QPen(color))
            text(painter, pr[1], pr[2], pr[3], pr[4], "c")


def prims_bounds(prims, pins):
    xs, ys = [], []
    for pr in prims:
        k = pr[0]
        if k in ("L", "D"):
            xs += [pr[1], pr[3]]
            ys += [pr[2], pr[4]]
        elif k in ("R", "A"):
            xs += [pr[1], pr[1] + pr[3]]
            ys += [pr[2], pr[2] + pr[4]]
        elif k == "C":
            xs += [pr[1] - pr[3], pr[1] + pr[3]]
            ys += [pr[2] - pr[3], pr[2] + pr[3]]
        elif k == "P":
            xs += [x for x, _ in pr[1]]
            ys += [y for _, y in pr[1]]
        elif k == "T":
            w = text_width(pr[3], pr[4]) / 2
            xs += [pr[1] - w, pr[1] + w]
            ys += [pr[2] - pr[4] / 2, pr[2] + pr[4] / 2]
    for _, x, y, _ in pins:
        xs.append(x)
        ys.append(y)
    return QRectF(min(xs), min(ys), max(xs) - min(xs), max(ys) - min(ys))


# ------------------------------------------------------------------ page frame & title block
def draw_frame(painter, project, page_title, page_no, page_count, func="", loc="", page_id=None):
    """A3 frame + Sunreef title block (layout follows the Sunreef EPLAN P8 pages)."""
    W, H, F = model.PAGE_W, model.PAGE_H, model.FRAME
    st = project.settings
    info = project.info
    grey = QColor("#666")
    painter.save()
    thin = QPen(LINE, 0.25)
    thick = QPen(LINE, 0.5)
    painter.setBrush(Qt.NoBrush)
    painter.setPen(thick)
    painter.drawRect(QRectF(F, F, W - 2 * F, H - 2 * F))
    painter.setPen(thin)
    # column band
    painter.drawLine(QPointF(F, model.DRAW_TOP), QPointF(W - F, model.DRAW_TOP))
    c0 = 0 if st.get("columns_from_zero") else 1
    for i in range(model.COLS):
        x = F + i * model.COL_W
        if i:
            painter.drawLine(QPointF(x, F), QPointF(x, model.DRAW_TOP))
        text(painter, x + model.COL_W / 2, F + model.COL_BAND / 2, str(i + c0), 2.5, "c")
    text(painter, W - F - 2, model.DRAW_TOP + 3, f"All information property of {info.get('company') or 'Sunreef Yachts'}",
         2.0, "r", False, grey)
    # previous / next page numbers (like EPLAN)
    if page_id and project.page(page_id):
        n = project.page_no(page_id)
        if n > 1:
            text(painter, F + 2, model.DRAW_BOTTOM - 3, project.page_label(project.pages[n - 2].id), 2.6, "l", True)
        if n < len(project.pages):
            text(painter, W - F - 2, model.DRAW_BOTTOM - 3, project.page_label(project.pages[n].id), 2.6, "r", True)
    ty = H - F - model.TB_H
    yb = H - F
    painter.setPen(thick)
    painter.drawLine(QPointF(F, ty), QPointF(W - F, ty))
    painter.setPen(thin)
    rh = model.TB_H / 4
    # ---- revision table (left)
    xs = [F, 25, 110, 132, 150]
    for x in xs[1:]:
        painter.drawLine(QPointF(x, ty), QPointF(x, yb))
    for i in range(1, 4):
        painter.drawLine(QPointF(F, ty + i * rh), QPointF(150, ty + i * rh))
    for (a, b), lbl in zip(zip(xs, xs[1:]), ("REV. NO", "REVISION NOTE", "NAME", "DATE")):
        text(painter, (a + b) / 2, yb - rh / 2, lbl, 1.6, "c", False, grey)
    revs = list(project.revisions)[-3:]
    for i, r in enumerate(reversed(revs)):
        y = yb - rh * (i + 1.5)
        text(painter, (xs[0] + xs[1]) / 2, y, r.get("rev", ""), 2.2, "c", True)
        text(painter, xs[1] + 1, y, r.get("text", ""), 2.0, "l")
        text(painter, xs[2] + 1, y, r.get("by", ""), 1.8, "l")
        text(painter, xs[3] + 1, y, r.get("date", ""), 1.8, "l")
    # ---- designed / checked / last modified
    px = [150, 165, 205, 235]
    for x in px[1:]:
        painter.drawLine(QPointF(x, ty), QPointF(x, yb))
    for i in range(1, 3):
        painter.drawLine(QPointF(150, ty + i * model.TB_H / 3), QPointF(235, ty + i * model.TB_H / 3))
    rows = [("DESIGNED BY", info.get("drawn_by", ""), info.get("date", "")),
            ("CHECKED", info.get("checked_by", ""), info.get("checked_date", "")),
            ("LAST MOD", info.get("approved_by", ""), info.get("last_mod", ""))]
    for i, (k, v, dte) in enumerate(rows):
        y = ty + (i + 0.5) * model.TB_H / 3
        text(painter, 157.5, y, k, 1.4, "c", False, grey)
        text(painter, 166, y, v, 2.4, "l")
        text(painter, 206, y, dte, 2.2, "l")
    # ---- centre: page title + discipline / hull
    painter.drawLine(QPointF(235, ty), QPointF(235, yb))
    painter.drawLine(QPointF(235, ty + 8), QPointF(335, ty + 8))
    text(painter, 285, ty + 4, page_title, 3.0, "c")
    disc = info.get("discipline") or "Electrical"
    hull = " ".join(x for x in (info.get("hull", ""), info.get("yacht_model", "")) if x) or info.get("name", "")
    text(painter, 262, ty + 19, disc, 4.2, "c")
    text(painter, 310, ty + 19, hull, 4.2, "c")
    # ---- right: =func | +loc | page, page x / y, logo
    painter.drawLine(QPointF(335, ty), QPointF(335, yb))
    painter.drawLine(QPointF(335, ty + 7), QPointF(W - F, ty + 7))
    painter.drawLine(QPointF(335, ty + 14), QPointF(W - F, ty + 14))
    for x in (360, 385):
        painter.drawLine(QPointF(x, ty), QPointF(x, ty + 7))
    painter.drawLine(QPointF(360, ty + 7), QPointF(360, ty + 14))
    text(painter, 347.5, ty + 3.5, f"={func}" if func else "=", 3.0, "c", True)
    text(painter, 372.5, ty + 3.5, f"+{loc}" if loc else "+", 3.0, "c", True)
    text(painter, (385 + W - F) / 2, ty + 3.5, str(page_no), 3.0, "c", True)
    text(painter, 347.5, ty + 10.5, "Page", 2.0, "c", False, grey)
    text(painter, (360 + W - F) / 2, ty + 10.5, f"{page_no} / {page_count}", 3.0, "c", True)
    # logo
    painter.setPen(QPen(QColor("#1E88E5"), 0.6))
    cx, cy = 345, ty + 22
    for a in range(4):
        import math as _m
        ang = _m.radians(a * 45)
        painter.drawLine(QPointF(cx - 3 * _m.cos(ang), cy - 3 * _m.sin(ang)),
                         QPointF(cx + 3 * _m.cos(ang), cy + 3 * _m.sin(ang)))
    text(painter, 350, cy - 0.5, info.get("company") or "Sunreef Yachts", 4.2, "l", False, NAVY)
    text(painter, 350, cy + 4.2, "LUXURY CATAMARAN MANUFACTURER", 1.4, "l", False, grey)
    painter.restore()
''')

# ====================================================================================================
# MODULE secad.ui.mainwindow
# ====================================================================================================
_SOURCES['secad.ui.mainwindow'] = (False, r'''"""Main application window — the controller tying model, canvas and panels together."""
import copy
import json
import os
import re

from PySide6.QtCore import Qt, QTimer, QSettings, QSize, QPointF
from PySide6.QtGui import QAction, QKeySequence, QIcon, QActionGroup, QGuiApplication, QPixmap, QPainter, QColor, QPen
from PySide6.QtWidgets import (QMainWindow, QDockWidget, QTabWidget, QFileDialog, QMessageBox, QInputDialog,
                               QLabel, QToolBar, QStyle, QApplication, QDialog, QVBoxLayout, QPushButton,
                               QHBoxLayout, QWidget, QCheckBox)

from .. import model, engine, partsdb, reports, samples, macros, symbols
from ..model import Project, Page, Wire, Text
from .canvas import PageScene, SchematicView, DeviceItem, WireItem, TextItem, ImageItem
from .panels import (SymbolLibrary, PageNavigator, DeviceNavigator, PropertiesPanel, ChecksPanel, MacroPanel,
                     symbol_icon, make_completer)
from .parts_manager import PartsManager
from .device_dialog import DeviceDialog
from .box_dialog import BoxDialog
from . import ribbon as rbn
from .ribbon import Ribbon
from PySide6.QtWidgets import QMenu, QTabBar
from .cables import CableSchedule, export_cable_xlsx
from .dialogs import ProjectDialog, PageDialog, ReportsDialog

APP = "Sunreef ECAD"
STYLE = """
QMainWindow, QDialog { background: #F4F6F9; }
QToolBar { background: #FFFFFF; border-bottom: 1px solid #D5DAE1; spacing: 2px; padding: 3px; }
QToolBar QToolButton { padding: 4px 7px; border-radius: 5px; color: #1b2733; }
QToolBar QToolButton:hover { background: #E8EEF7; }
QToolBar QToolButton:checked { background: #D6E4FA; color: #0B2545; font-weight: 600; }
QDockWidget::title { background: #0B2545; color: white; padding: 5px 8px; font-weight: 600; }
QDockWidget { color: white; }
QTabWidget::pane { border: 1px solid #D5DAE1; background: white; }
QTabBar::tab { padding: 6px 14px; background: #E9EDF3; border: 1px solid #D5DAE1; border-bottom: none;
               border-top-left-radius: 5px; border-top-right-radius: 5px; margin-right: 2px; color:#1b2733; }
QTabBar::tab:selected { background: white; color: #0B2545; font-weight: 600; }
QPushButton { padding: 5px 10px; border-radius: 5px; border: 1px solid #C4CCD7; background: white; }
QPushButton:hover { background: #EEF3FA; border-color: #1F6FEB; }
QLineEdit, QComboBox, QPlainTextEdit, QDoubleSpinBox { padding: 3px 5px; border: 1px solid #C4CCD7;
               border-radius: 4px; background: white; }
QLineEdit:focus, QComboBox:focus { border-color: #1F6FEB; }
QTreeWidget, QTableWidget { background: white; alternate-background-color: #F6F8FB; border: 1px solid #D5DAE1;
               selection-background-color: #D6E4FA; selection-color: #0B2545; }
QHeaderView::section { background: #EEF1F5; padding: 4px; border: none; border-right: 1px solid #D5DAE1;
               border-bottom: 1px solid #D5DAE1; font-weight: 600; color: #1b2733; }
QStatusBar { background: white; border-top: 1px solid #D5DAE1; }
"""


def _glyph(kind):
    """Tiny programmatic toolbar icons."""
    pm = QPixmap(48, 48)
    pm.fill(Qt.transparent)
    p = QPainter(pm)
    p.setRenderHint(QPainter.Antialiasing)
    pen = QPen(QColor("#0B2545"), 4, Qt.SolidLine, Qt.RoundCap, Qt.RoundJoin)
    p.setPen(pen)
    if kind == "select":
        from PySide6.QtGui import QPolygonF
        p.setBrush(QColor("#0B2545"))
        p.drawPolygon(QPolygonF([QPointF(12, 6), QPointF(12, 40), QPointF(21, 31), QPointF(28, 44),
                                 QPointF(33, 41), QPointF(26, 29), QPointF(38, 28)]))
    elif kind == "wire":
        p.drawPolyline([QPointF(6, 10), QPointF(24, 10), QPointF(24, 38), QPointF(42, 38)])
        p.setBrush(QColor("#18A558"))
        p.setPen(Qt.NoPen)
        p.drawEllipse(QPointF(6, 10), 5, 5)
        p.drawEllipse(QPointF(42, 38), 5, 5)
    elif kind == "text":
        f = p.font()
        f.setPixelSize(38)
        f.setBold(True)
        p.setFont(f)
        p.drawText(pm.rect(), Qt.AlignCenter, "T")
    elif kind == "rotate":
        p.drawArc(10, 10, 28, 28, 30 * 16, 280 * 16)
        p.drawLine(QPointF(36, 6), QPointF(36, 17))
        p.drawLine(QPointF(36, 17), QPointF(26, 17))
    elif kind == "fit":
        for a, b, c in (((6, 16), (6, 6), (16, 6)), ((32, 6), (42, 6), (42, 16)),
                        ((42, 32), (42, 42), (32, 42)), ((16, 42), (6, 42), (6, 32))):
            p.drawPolyline([QPointF(*a), QPointF(*b), QPointF(*c)])
    elif kind == "cable":
        for i, col in enumerate(("#C0392B", "#1b2733", "#1F6FEB")):
            p.setPen(QPen(QColor(col), 4, Qt.SolidLine, Qt.RoundCap))
            p.drawLine(QPointF(6, 14 + i * 10), QPointF(42, 14 + i * 10))
        p.setPen(QPen(QColor("#0B2545"), 3))
        p.drawRoundedRect(16, 8, 16, 32, 5, 5)
    elif kind == "report":
        p.drawRect(10, 6, 28, 36)
        for y in (16, 24, 32):
            p.drawLine(QPointF(16, y), QPointF(32, y))
    elif kind == "pdf":
        p.drawRect(10, 6, 28, 36)
        f = p.font()
        f.setPixelSize(13)
        f.setBold(True)
        p.setFont(f)
        p.setPen(QColor("#C0392B"))
        p.drawText(pm.rect().adjusted(0, 6, 0, 0), Qt.AlignCenter, "PDF")
    elif kind == "xls":
        p.drawRect(10, 6, 28, 36)
        f = p.font()
        f.setPixelSize(13)
        f.setBold(True)
        p.setFont(f)
        p.setPen(QColor("#1E7B45"))
        p.drawText(pm.rect().adjusted(0, 6, 0, 0), Qt.AlignCenter, "XLS")
    elif kind == "check":
        p.setPen(QPen(QColor("#18A558"), 6, Qt.SolidLine, Qt.RoundCap, Qt.RoundJoin))
        p.drawPolyline([QPointF(8, 26), QPointF(19, 37), QPointF(40, 12)])
    elif kind == "device":
        p.drawRect(10, 14, 28, 20)
        p.drawLine(QPointF(24, 4), QPointF(24, 14))
        p.drawLine(QPointF(24, 34), QPointF(24, 44))
        p.setPen(QPen(QColor("#18A558"), 4))
        p.drawLine(QPointF(36, 2), QPointF(36, 12))
        p.drawLine(QPointF(31, 7), QPointF(41, 7))
    elif kind == "macro":
        p.drawRoundedRect(6, 8, 36, 32, 4, 4)
        p.drawLine(QPointF(14, 18), QPointF(34, 18))
        p.drawLine(QPointF(14, 26), QPointF(28, 26))
        p.drawLine(QPointF(14, 34), QPointF(31, 34))
    elif kind == "auto":
        p.drawLine(QPointF(24, 4), QPointF(24, 14))
        p.drawLine(QPointF(24, 34), QPointF(24, 44))
        p.setPen(QPen(QColor("#18A558"), 4, Qt.DashLine))
        p.drawLine(QPointF(24, 15), QPointF(24, 33))
        p.setPen(QPen(QColor("#0B2545"), 4))
        p.drawLine(QPointF(16, 14), QPointF(32, 14))
        p.drawLine(QPointF(16, 34), QPointF(32, 34))
    elif kind == "parts":
        p.drawRect(8, 10, 14, 14)
        p.drawRect(26, 10, 14, 14)
        p.drawRect(8, 28, 14, 14)
        p.drawRect(26, 28, 14, 14)
    p.end()
    return QIcon(pm)


class MainWindow(QMainWindow):
    def __init__(self, path=None, welcome=True):
        super().__init__()
        self.settings = QSettings("Sunreef", "SunreefECAD")
        self.parts = partsdb.PartsDB()
        self.project = Project()
        self.project.pages.append(Page(title="Main distribution"))
        self.page_id = self.project.pages[0].id
        self.path = None
        self.dirty = False
        self.undo_stack, self.redo_stack = [], []
        self._clip = None
        self._paste_n = 0

        self.setWindowTitle(APP)
        self.resize(1600, 950)
        rbn.THEME["dark"] = self.settings.value("theme", "dark") != "light"
        self.setStyleSheet(rbn.DARK if rbn.THEME["dark"] else rbn.LIGHT)
        self.setDockOptions(QMainWindow.AnimatedDocks | QMainWindow.AllowTabbedDocks)

        # central tabs
        self.scene = PageScene(self.project, self.page_id)
        self.scene.selectionChanged.connect(self.on_selection)
        self.view = SchematicView(self)
        self.view.setScene(self.scene)
        self.view.zoomChanged.connect(lambda s: self.zoom_lbl.setText(f"{s * 100 / 3.78:.0f}%"))
        self.cables = CableSchedule(self)
        self.tabs = QTabWidget()
        self.tabs.addTab(self.view, "Schematic")
        self.tabs.addTab(self.cables, "Cable schedule")
        self.tabs.tabBar().hide()
        self.tabs.setDocumentMode(True)
        self.tabs.currentChanged.connect(self._tab_changed)
        # EPLAN-style open-page tabs above the drawing
        self.page_tabs = QTabBar()
        self.page_tabs.setObjectName("pageTabs")
        self.page_tabs.setTabsClosable(True)
        self.page_tabs.setMovable(True)
        self.page_tabs.setExpanding(False)
        self.page_tabs.setDocumentMode(True)
        self.page_tabs.currentChanged.connect(self._page_tab_clicked)
        self.page_tabs.tabCloseRequested.connect(self._page_tab_close)
        central = QWidget()
        cl = QVBoxLayout(central)
        cl.setContentsMargins(0, 0, 0, 0)
        cl.setSpacing(0)
        cl.addWidget(self.page_tabs)
        cl.addWidget(self.tabs)
        self.setCentralWidget(central)

        # docks
        self.pages_nav = PageNavigator(self)
        self.dev_nav = DeviceNavigator(self)
        self.library = SymbolLibrary(self)
        self.props = PropertiesPanel(self)
        self.checks = ChecksPanel(self)
        self.d_pages = self._dock("Pages", self.pages_nav, Qt.LeftDockWidgetArea)
        self.d_devs = self._dock("Devices", self.dev_nav, Qt.LeftDockWidgetArea)
        self.tabifyDockWidget(self.d_pages, self.d_devs)
        self.d_pages.raise_()
        self.macro_panel = MacroPanel(self)
        self.lib_tabs = QTabWidget()
        self.lib_tabs.addTab(self.library, "Symbols")
        self.lib_tabs.addTab(self.macro_panel, "Macros")
        self.d_lib = self._dock("Symbols and macros", self.lib_tabs, Qt.RightDockWidgetArea)
        self.d_props = self._dock("Properties", self.props, Qt.RightDockWidgetArea)
        self.splitDockWidget(self.d_lib, self.d_props, Qt.Vertical)
        self.d_checks = self._dock("Messages", self.checks, Qt.BottomDockWidgetArea)
        self.resizeDocks([self.d_pages, self.d_lib], [300, 330], Qt.Horizontal)
        self.resizeDocks([self.d_checks], [150], Qt.Vertical)
        self.resizeDocks([self.d_lib, self.d_props], [330, 520], Qt.Vertical)

        self._build_actions()
        self._build_status()
        self.macro_panel.refresh()
        self.autosave = QTimer(self)
        self.autosave.timeout.connect(self._autosave)
        self.autosave.start(180_000)

        if path:
            self.open_file(path)
        else:
            self.refresh()
        QTimer.singleShot(0, self.view.fit_page)
        self.zoom_lbl.setText("")
        if welcome and not path and not self.settings.value("skip_welcome", False, bool):
            QTimer.singleShot(150, self.show_welcome)

    def _dock(self, title, w, area):
        d = QDockWidget(title, self)
        d.setObjectName(title)
        d.setWidget(w)
        d.setFeatures(QDockWidget.DockWidgetMovable | QDockWidget.DockWidgetFloatable | QDockWidget.DockWidgetClosable)
        self.addDockWidget(area, d)
        return d

    # ================================================================= actions / menus
    def _act(self, text, slot, shortcut=None, icon=None, tip=None, view_only=False, checkable=False):
        a = QAction(text, self)
        if icon is not None:
            a.setIcon(icon)
        if shortcut:
            a.setShortcuts(shortcut if isinstance(shortcut, list) else [QKeySequence(shortcut)])
        if tip:
            a.setStatusTip(tip)
            a.setToolTip(f"{text.replace('&', '')}  ({a.shortcut().toString()})\n{tip}" if shortcut else tip)
        a.setCheckable(checkable)
        a.triggered.connect(slot)
        if view_only:
            a.setShortcutContext(Qt.WidgetWithChildrenShortcut)
            self.view.addAction(a)
        return a

    def _build_actions(self):
        st = self.style()
        A = self._act
        self.a_new = A("&New project…", self.new_project, "Ctrl+N", st.standardIcon(QStyle.SP_FileIcon), "Create a new project")
        self.a_open = A("&Open…", lambda: self.open_file(), "Ctrl+O", st.standardIcon(QStyle.SP_DialogOpenButton), "Open a project")
        self.a_save = A("&Save", self.save, "Ctrl+S", st.standardIcon(QStyle.SP_DialogSaveButton), "Save project")
        self.a_saveas = A("Save &as…", self.save_as, "Ctrl+Shift+S")
        self.a_pdf = A("Export &PDF…", self.export_pdf, "Ctrl+P", _glyph("pdf"), "Export drawings + reports to PDF")
        self.a_xls = A("Export &Excel…", self.export_excel, "Ctrl+E", _glyph("xls"), "Export all reports to Excel")
        self.a_undo = A("&Undo", self.undo, "Ctrl+Z", st.standardIcon(QStyle.SP_ArrowBack), "Undo")
        self.a_redo = A("&Redo", self.redo, [QKeySequence("Ctrl+Y"), QKeySequence("Ctrl+Shift+Z")],
                        st.standardIcon(QStyle.SP_ArrowForward), "Redo")
        self.a_copy = A("&Copy", self.copy, "Ctrl+C", view_only=True)
        self.a_cut = A("Cu&t", self.cut, "Ctrl+X", view_only=True)
        self.a_paste = A("&Paste", self.paste, "Ctrl+V", view_only=True)
        self.a_dup = A("&Duplicate", self.duplicate, "Ctrl+D", tip="Duplicate selection", view_only=True)
        self.a_del = A("De&lete", self.delete_selected, [QKeySequence(Qt.Key_Delete), QKeySequence(Qt.Key_Backspace)],
                       st.standardIcon(QStyle.SP_TrashIcon), "Delete selection", view_only=True)
        self.a_all = A("Select &all", lambda: [i.setSelected(True) for i in self.scene.items() if i.flags() & i.ItemIsSelectable], "Ctrl+A", view_only=True)
        self.a_rename = A("Rename device tag (DT)…", self.rename_selected, "F2", tip="Give the selected device a custom tag",
                          view_only=True)
        self.a_rot = A("&Rotate", self.rotate_selected, "R", _glyph("rotate"), "Rotate symbol 90°", view_only=True)
        self.a_select = A("Select", lambda: self.set_mode("select"), "S", _glyph("select"), "Select and move objects", True, True)
        self.a_wire = A("Wire", lambda: self.set_mode("wire"), "W", _glyph("wire"), "Draw connections pin to pin", True, True)
        self.a_text = A("Text", lambda: self.set_mode("text"), "T", _glyph("text"), "Place free text", True, True)
        grp = QActionGroup(self)
        for a in (self.a_select, self.a_wire, self.a_text):
            grp.addAction(a)
        self.a_select.setChecked(True)
        self.a_fit = A("Zoom to page", self.view.fit_page, "F", _glyph("fit"), "Fit page in window", True)
        self.a_zin = A("Zoom in", lambda: self.view.zoom(1.25), "Ctrl++")
        self.a_zout = A("Zoom out", lambda: self.view.zoom(0.8), "Ctrl+-")
        self.a_pgup = A("Previous page", lambda: self.step_page(-1), "PgUp", view_only=True)
        self.a_pgdn = A("Next page", lambda: self.step_page(1), "PgDown", view_only=True)
        self.a_grid = A("Show grid", self._toggle_grid, checkable=True)
        self.a_grid.setChecked(True)
        self.a_wn = A("Show wire numbers", self._toggle_wn, checkable=True)
        self.a_wn.setChecked(True)
        self.a_newpage = A("New page…", self.add_page, "Ctrl+Shift+N")
        self.a_proj = A("Project properties…", self.edit_project, "Ctrl+Shift+P")
        self.a_renum = A("Renumber devices…", self.renumber, tip="Re-tag all devices in page/column order")
        self.a_check = A("Check project", self.run_check, "F5", _glyph("check"), "Run project checks")
        self.a_reports = A("Reports…", self.show_reports, "Ctrl+R", _glyph("report"), "BOM, device, wire, terminal, PLC lists")
        self.a_cables = A("Cable schedule", self.show_cables, "Ctrl+L", _glyph("cable"), "Open the cable schedule")
        self.a_parts = A("Parts management…", self.show_parts, "Ctrl+Shift+M", _glyph("parts"),
                         "Parts management: product groups, function templates, accessories, EPLAN import")
        self.a_box = A("Custom device (black box)…", self.insert_box, "Ctrl+B",
                       tip="Draw a device with your own named connection points (fan coil, controller, JB…)")
        self.a_device = A("Insert device…", self.insert_device_dialog, "Ctrl+I", _glyph("device"),
                          "Insert a device from the parts database — its coil, contacts etc. are placed one after another")
        self.a_newdev = A("New unplaced device…", lambda: self.new_device_dialog(), tip="Device pre-planning")
        self.a_impdev = A("Import device list…", lambda: self.import_device_list(), tip="Device pre-planning from Excel/CSV")
        self.a_macro = A("Save selection as macro…", self.save_macro, "Ctrl+M", _glyph("macro"),
                         "Save the selected circuit as a reusable macro", view_only=True)
        self.a_auto = A("Auto-connect", self._toggle_autoconnect, icon=_glyph("auto"), checkable=True,
                        tip="Connect facing pins automatically when placing or moving symbols")
        self.a_auto.setChecked(True)
        self.a_pic = A("Picture…", lambda: self.insert_picture(), tip="Insert a photo / drawing of the device on the page")
        self.a_unc = A("Show unconnected pins", self._toggle_unconnected, checkable=True)
        self.a_unc.setChecked(False)
        self.a_findsym = A("Find symbol", lambda: (self.lib_tabs.setCurrentIndex(0), self.library.search.setFocus(),
                                                  self.library.search.selectAll()), "Ctrl+F")
        self.a_help = A("Keyboard shortcuts", self.show_shortcuts, "F1")
        self.a_about = A("About", self.about)

        # ---------------------------------------------------------------- extra actions for the ribbon
        A = self._act
        self.a_newcable = A("New cable", lambda: (self.show_cables(), self.cables.add_cable()), tip="Add a cable")
        self.a_cable_from_wires = A("Cable from selected wires", lambda: self.new_cable_for_wires(
            [it.wire for it in self.scene.selectedItems() if isinstance(it, WireItem)]),
            tip="Create a cable and assign the selected wires as its cores")
        self.a_autopage = A("Connect page now", self.autoconnect_page, tip="Auto-connect all facing pins on this page")
        self.a_devprops = A("Device properties", lambda: self._sel_device(self.device_dialog),
                            tip="Open the device dialog of the selected device")
        self.a_selpart = A("Select part", lambda: self._sel_device(self.pick_part),
                           tip="Pick a part from the parts database for the selected device")
        self.a_unplace = A("Unplace", lambda: self.unplace(self.scene.selected_ids()),
                           tip="Move the selected functions back to the Device navigator")
        self.a_pageprops = A("Page properties", self.edit_page, tip="Title, =function, +location, page number")
        self.a_pagedup = A("Duplicate page", self.duplicate_page)
        self.a_pagedel = A("Delete page", self.delete_page)
        self.a_pagemacro = A("Page from macro", lambda: (self.lib_tabs.setCurrentWidget(self.macro_panel),
                                                         self.status("Select a macro and press 'Page' in the "
                                                                     "Macros panel")))
        self.a_ins_macro = A("Insert macro", lambda: (self.d_lib.show(), self.d_lib.raise_(),
                                                      self.lib_tabs.setCurrentWidget(self.macro_panel)),
                             tip="Choose a macro in the Macros panel")
        self.a_symbols = A("Symbol", lambda: (self.d_lib.show(), self.lib_tabs.setCurrentIndex(0),
                                              self.library.search.setFocus()), tip="Pick a symbol from the library")
        self.a_pot = A("Potential", lambda: self.arm_symbol("potential"), tip="Potential arrow (+24V, 0V, L1 …)")
        self.a_intr = A("Interruption point", lambda: self.arm_symbol("interruption"),
                        tip="Signal continues on another page — partner shown automatically")
        self.a_pe = A("PE / earth", lambda: self.arm_symbol("pe"))
        self.a_term = A("Terminal", lambda: self.arm_symbol("terminal"), tip="Terminal with automatic numbering")
        self.a_plc_di = A("PLC input", lambda: self.arm_symbol("plc_di"))
        self.a_plc_do = A("PLC output", lambda: self.arm_symbol("plc_do"))
        self.a_structure = A("Structure identifiers", self.edit_project, tip="Descriptions of =functions / +locations")
        self.a_impparts = A("Import EPLAN parts", lambda: (lambda d: (d._import(), d.exec()))(PartsManager(self, self)),
                            tip="Import parts from EPLAN XML / EDZ / Excel / CSV")
        self.a_macrofolder = A("Macro folder", self.open_macro_folder)
        self.a_theme = A("Dark / light theme", self.toggle_theme, tip="Switch between dark (EPLAN 2027) and light")
        self.a_saveas_ = self.a_saveas
        self.a_close = A("Exit", self.close)
        self.a_wc = {}
        self.wc_group = QActionGroup(self)
        self.wc_actions = {}
        for key, lbl in (("black", "Wires black"), ("red", "Wires red (EPLAN)"), ("conductor", "Conductor colours")):
            a = QAction(lbl, self, checkable=True)
            a.triggered.connect(lambda _=False, k=key: self.set_wire_colour_mode(k))
            self.wc_group.addAction(a)
            self.wc_actions[key] = a
        self.wc_actions["red"].setChecked(True)
        self.a_nav_pages = self.d_pages.toggleViewAction()
        self.a_nav_devs = self.d_devs.toggleViewAction()
        self.a_nav_lib = self.d_lib.toggleViewAction()
        self.a_nav_props = self.d_props.toggleViewAction()
        self.a_nav_msgs = self.d_checks.toggleViewAction()
        for a, t in ((self.a_nav_pages, "Pages"), (self.a_nav_devs, "Devices"), (self.a_nav_lib, "Symbols"),
                     (self.a_nav_props, "Properties"), (self.a_nav_msgs, "Messages")):
            a.setText(t)

        # icons (re-applied when the theme changes)
        self._icons = {
            self.a_new: "new", self.a_open: "open", self.a_save: "save", self.a_saveas: "saveas",
            self.a_pdf: "pdf", self.a_xls: "excel", self.a_undo: "undo", self.a_redo: "redo", self.a_copy: "copy",
            self.a_cut: "cut", self.a_paste: "paste", self.a_dup: "duplicate", self.a_del: "delete",
            self.a_all: "selectall", self.a_rename: "rename", self.a_rot: "rotate", self.a_select: "select",
            self.a_wire: "wire", self.a_text: "text", self.a_fit: "fit", self.a_zin: "zoomin", self.a_zout: "zoomout",
            self.a_pgup: "prev", self.a_pgdn: "next", self.a_grid: "grid", self.a_wn: "wirenum",
            self.a_newpage: "page_new", self.a_proj: "project", self.a_renum: "renumber", self.a_check: "check",
            self.a_reports: "reports", self.a_cables: "cable", self.a_parts: "parts", self.a_box: "box",
            self.a_device: "device", self.a_newdev: "preplan", self.a_impdev: "import", self.a_macro: "macro_save",
            self.a_auto: "auto", self.a_pic: "picture", self.a_unc: "unconnected", self.a_findsym: "find",
            self.a_help: "help", self.a_about: "help", self.a_newcable: "cable_new",
            self.a_cable_from_wires: "cable_new", self.a_autopage: "auto", self.a_devprops: "properties",
            self.a_selpart: "parts", self.a_unplace: "preplan", self.a_pageprops: "page_props",
            self.a_pagedup: "copy", self.a_pagedel: "delete", self.a_pagemacro: "macro", self.a_ins_macro: "macro",
            self.a_symbols: "symbols", self.a_pot: "potential", self.a_intr: "interruption", self.a_pe: "potential",
            self.a_term: "terminal", self.a_plc_di: "plc", self.a_plc_do: "plc", self.a_structure: "structure",
            self.a_impparts: "import", self.a_macrofolder: "open", self.a_theme: "theme", self.a_close: "delete",
            self.a_nav_pages: "navigator", self.a_nav_devs: "devices", self.a_nav_lib: "symbols",
            self.a_nav_props: "properties", self.a_nav_msgs: "messages",
            self.wc_actions["black"]: "wire", self.wc_actions["red"]: "wire", self.wc_actions["conductor"]: "cable",
        }
        self._apply_icons()
        # all actions belong to the window so their shortcuts work without menus
        for a in self._icons:
            if a.shortcutContext() != Qt.WidgetWithChildrenShortcut:
                self.addAction(a)

        # ---------------------------------------------------------------- ribbon
        self.menuBar().hide()
        rb = self.ribbon = Ribbon(self)
        self.setMenuWidget(rb)
        for a, n in ((self.a_save, "save"), (self.a_undo, "undo"), (self.a_redo, "redo")):
            rb.add_quick(a, n)
        fm = QMenu(self)
        fm.addActions([self.a_new, self.a_open])
        self.recent_menu = fm.addMenu("Open recent")
        self._update_recent()
        ex = fm.addMenu("Examples")
        ex.addAction("DC distribution / bilge / shore / motor", self.open_example)
        ex.addAction("=E73 Fancoil Port (EPLAN style)", self.open_example_fancoil)
        fm.addSeparator()
        fm.addActions([self.a_save, self.a_saveas])
        fm.addSeparator()
        fm.addActions([self.a_proj, self.a_pdf, self.a_xls])
        fm.addSeparator()
        fm.addActions([self.a_help, self.a_about, self.a_close])
        rb.file_btn.setMenu(fm)

        t = rb.add_tab("Home")
        g = t.group("Clipboard")
        g.large(self.a_paste, "Paste")
        g.small([(self.a_cut, "Cut"), (self.a_copy, "Copy"), (self.a_dup, "Duplicate")])
        g = t.group("Edit")
        g.large(self.a_select, "Select")
        g.large(self.a_wire, "Connect")
        g.small([(self.a_rot, "Rotate"), (self.a_del, "Delete"), (self.a_rename, "Rename DT")])
        g = t.group("Insert")
        g.large(self.a_device, "Device")
        g.large(self.a_box, "Black box")
        g.large(self.a_symbols, "Symbol")
        g = t.group("Page")
        g.large(self.a_newpage, "New page")
        g.small([(self.a_pageprops, "Properties"), (self.a_pgup, "Previous"), (self.a_pgdn, "Next")])
        g = t.group("Navigators")
        g.small([self.a_nav_pages, self.a_nav_devs, self.a_nav_lib])
        g.small([self.a_nav_props, self.a_nav_msgs])
        g = t.group("Output")
        g.large(self.a_pdf, "PDF")
        g.large(self.a_reports, "Reports")

        t = rb.add_tab("Insert")
        g = t.group("Devices")
        g.large(self.a_device, "Device")
        g.large(self.a_box, "Black box")
        g.large(self.a_symbols, "Symbol")
        g = t.group("Connections")
        g.large(self.a_wire, "Connection")
        g.small([(self.a_pot, "Potential"), (self.a_intr, "Interruption point"), (self.a_pe, "PE / earth")])
        g.small([(self.a_term, "Terminal"), (self.a_plc_di, "PLC input"), (self.a_plc_do, "PLC output")])
        g = t.group("Graphics")
        g.large(self.a_text, "Text")
        g.large(self.a_pic, "Picture")
        g = t.group("Macros")
        g.large(self.a_ins_macro, "Insert macro")
        g.large(self.a_macro, "Save macro")
        g.small([(self.a_pagemacro, "Page from macro"), (self.a_macrofolder, "Macro folder")])

        t = rb.add_tab("Edit")
        g = t.group("Undo")
        g.large(self.a_undo, "Undo")
        g.large(self.a_redo, "Redo")
        g = t.group("Modify")
        g.large(self.a_rot, "Rotate")
        g.large(self.a_del, "Delete")
        g.small([(self.a_all, "Select all"), (self.a_dup, "Duplicate"), (self.a_unplace, "Unplace")])
        g = t.group("Device tags (DT)")
        g.large(self.a_rename, "Rename DT")
        g.large(self.a_renum, "Renumber")
        g = t.group("Page")
        g.small([(self.a_pageprops, "Page properties"), (self.a_pagedup, "Duplicate page"), (self.a_pagedel, "Delete page")])

        t = rb.add_tab("View")
        g = t.group("Zoom")
        g.large(self.a_fit, "Whole page")
        g.small([(self.a_zin, "Zoom in"), (self.a_zout, "Zoom out")])
        g = t.group("Show")
        g.small([(self.a_grid, "Grid"), (self.a_wn, "Wire numbers"), (self.a_unc, "Unconnected pins")])
        g = t.group("Wire colour")
        g.small([self.wc_actions["black"], self.wc_actions["red"], self.wc_actions["conductor"]])
        g = t.group("Workspace")
        g.large(self.a_theme, "Theme")
        g.small([self.a_nav_pages, self.a_nav_devs, self.a_nav_props])

        t = rb.add_tab("Devices")
        g = t.group("Device")
        g.large(self.a_device, "Insert device")
        g.large(self.a_box, "Black box")
        g.large(self.a_devprops, "Properties")
        g.small([(self.a_rename, "Rename DT"), (self.a_selpart, "Select part"), (self.a_renum, "Renumber")])
        g = t.group("Navigator")
        g.large(self.a_nav_devs, "Devices")

        t = rb.add_tab("Connections")
        g = t.group("Connect")
        g.large(self.a_wire, "Connection")
        g.large(self.a_auto, "Auto-connect")
        g.small([(self.a_autopage, "Connect page now"), (self.a_unc, "Show unconnected")])
        g = t.group("Cables")
        g.large(self.a_cables, "Cable schedule")
        g.small([(self.a_newcable, "New cable"), (self.a_cable_from_wires, "Cable from wires")])
        g = t.group("Potentials")
        g.small([(self.a_pot, "Potential"), (self.a_intr, "Interruption point"), (self.a_pe, "PE / earth")])

        t = rb.add_tab("Tools")
        g = t.group("Review")
        g.large(self.a_nav_msgs, "Messages")
        g.large(self.a_check, "Check")
        g = t.group("Reports")
        g.large(self.a_reports, "Generate")
        g.large(self.a_xls, "Excel")
        g.large(self.a_pdf, "PDF")
        g = t.group("Management")
        g.large(self.a_structure, "Structure identifiers")
        g.large(self.a_proj, "Project")

        t = rb.add_tab("Pre-planning")
        g = t.group("Devices")
        g.large(self.a_newdev, "New device")
        g.large(self.a_impdev, "Import list")
        g.large(self.a_nav_devs, "Navigator")

        t = rb.add_tab("Master data")
        g = t.group("Parts")
        g.large(self.a_parts, "Parts management")
        g.large(self.a_impparts, "Import EPLAN parts")
        g = t.group("Macros / symbols")
        g.large(self.a_ins_macro, "Macros")
        g.small([(self.a_macrofolder, "Macro folder"), (self.a_findsym, "Find symbol")])

        t = rb.add_tab("Help")
        g = t.group("Help")
        g.large(self.a_help, "Shortcuts")
        g.large(self.a_about, "About")
        rb.tabbar.setCurrentIndex(0)
        rb.set_commands(list(self._icons) + [self.a_close])
        user = (self.project.info.get("drawn_by") or "")
        rb.user.setText(user)

    def _build_status(self):
        sb = self.statusBar()
        self.mode_lbl = QLabel("Select")
        self.mode_lbl.setStyleSheet("font-weight:600")
        self.xy_lbl = QLabel()
        self.xy_lbl.setMinimumWidth(260)
        self.grid_lbl = QLabel()
        self.zoom_lbl = QLabel()
        self.zoom_lbl.setMinimumWidth(60)
        for w in (self.xy_lbl, self.grid_lbl, self.zoom_lbl, self.mode_lbl):
            sb.addPermanentWidget(w)

    # ================================================================= controller API
    def status(self, msg, ms=6000):
        self.statusBar().showMessage(msg, ms)

    def coords(self, x, y):
        self.xy_lbl.setText(f"RX: {x:.2f}   RY: {y:.2f}   |   Column: {self.project.column_of_page(x)}")
        self.grid_lbl.setText(f"Grid: {float(self.project.settings.get('grid', 5)):.2f} mm")

    # ------------------------------------------------------------ theme / page tabs
    def _apply_icons(self):
        for a, n in self._icons.items():
            a.setIcon(rbn.icon(n))

    def toggle_theme(self):
        rbn.THEME["dark"] = not rbn.THEME["dark"]
        self.settings.setValue("theme", "dark" if rbn.THEME["dark"] else "light")
        self.setStyleSheet(rbn.DARK if rbn.THEME["dark"] else rbn.LIGHT)
        self._apply_icons()
        self.ribbon.refresh_icons()
        self.pages_nav.refresh()

    def _sel_device(self, fn):
        devs = [it.dev for it in self.scene.selectedItems() if isinstance(it, DeviceItem)]
        if devs:
            fn(devs[0])
        else:
            self.status("Select a device first")

    def show_cables(self):
        self._sync_page_tabs(cables=True)
        self.tabs.setCurrentIndex(1)

    def _tab_label(self, pid):
        hull = self.project.info.get("hull") or self.project.info.get("name", "")
        return f"{self.project.page_name(pid)} ({hull})" if hull else self.project.page_name(pid)

    def _sync_page_tabs(self, cables=False):
        tb = self.page_tabs
        tb.blockSignals(True)
        valid = {pg.id for pg in self.project.pages} | {"__cables__"}
        for i in reversed(range(tb.count())):
            if tb.tabData(i) not in valid:
                tb.removeTab(i)
        ids = [tb.tabData(i) for i in range(tb.count())]
        want = "__cables__" if cables else self.page_id
        if want not in ids and want:
            if want == "__cables__":
                i = tb.addTab(rbn.icon("cable"), "Cable schedule")
            else:
                i = tb.addTab(rbn.icon("schem_page"), self._tab_label(want))
            tb.setTabData(i, want)
            ids.append(want)
        for i in range(tb.count()):
            d = tb.tabData(i)
            if d != "__cables__":
                tb.setTabText(i, self._tab_label(d))
            if d == want:
                tb.setCurrentIndex(i)
        tb.blockSignals(False)

    def _page_tab_clicked(self, i):
        d = self.page_tabs.tabData(i)
        if d == "__cables__":
            self.tabs.setCurrentIndex(1)
        elif d:
            self.open_page(d)

    def _page_tab_close(self, i):
        if self.page_tabs.count() <= 1:
            return
        self.page_tabs.removeTab(i)

    def snapshot(self):
        return self.project.to_json()

    def checkpoint(self):
        self.undo_stack.append(self.snapshot())
        if len(self.undo_stack) > 150:
            self.undo_stack.pop(0)
        self.redo_stack.clear()
        self.set_dirty()

    def set_dirty(self, v=True):
        self.dirty = v
        name = os.path.basename(self.path) if self.path else self.project.info.get("name", "Untitled")
        self.setWindowTitle(f"{name}{' •' if v else ''} — {APP}")

    def _restore(self, s):
        sel = self.scene.selected_ids()
        self.project = Project.from_json(s)
        if not self.project.page(self.page_id):
            self.page_id = self.project.pages[0].id if self.project.pages else None
        self.scene.project = self.project
        self.scene.page_id = self.page_id
        self.refresh()
        self.scene.select_ids(sel)
        self.set_dirty()

    def undo(self):
        if self.undo_stack:
            self.redo_stack.append(self.snapshot())
            self._restore(self.undo_stack.pop())
            self.status("Undo")

    def redo(self):
        if self.redo_stack:
            self.undo_stack.append(self.snapshot())
            self._restore(self.redo_stack.pop())
            self.status("Redo")

    def refresh(self, keep_cables=False):
        if not self.project.pages:
            self.project.pages.append(Page(title="New page"))
        if not self.project.page(self.page_id):
            self.page_id = self.project.pages[0].id
        self.scene.project = self.project
        self.scene.page_id = self.page_id
        self.scene.build()
        self.view.refresh_ghost()
        self.pages_nav.refresh()
        self.dev_nav.refresh()
        self.on_selection()
        self.checks.refresh()
        self.a_auto.setChecked(bool(self.project.settings.get("autoconnect", True)))
        self._sync_page_tabs(cables=self.tabs.currentIndex() == 1)
        self.d_pages.setWindowTitle(f"Pages - {self.project.info.get('hull') or self.project.info.get('name', '')}")
        a = self.wc_actions.get(self.project.settings.get("wire_colour_mode", "red"))
        if a:
            a.setChecked(True)
        if not keep_cables:
            self.cables.refresh()
        self.set_dirty(self.dirty)

    def cables_changed(self, rebuild_table=True, rebuild_scene=False):
        self.set_dirty()
        self.checks.refresh()
        if rebuild_scene:
            self.scene.build()
        self.on_selection()

    def on_checks(self, n):
        t = "Messages"
        if n["error"] or n["warning"]:
            t += f"  —  {n['error']} errors, {n['warning']} warnings"
        self.d_checks.setWindowTitle(t)

    def on_selection(self):
        try:
            items = self.scene.selectedItems()
        except RuntimeError:
            return
        objs = []
        for it in items:
            if isinstance(it, DeviceItem):
                objs.append(("device", it.dev))
            elif isinstance(it, WireItem):
                objs.append(("wire", it.wire))
            elif isinstance(it, TextItem):
                objs.append(("text", it.t))
            elif isinstance(it, ImageItem):
                objs.append(("image", it.img))
        self.props.show_selection(objs)

    def focus_properties(self):
        self.d_props.raise_()
        self.d_props.show()

    def on_mode_changed(self, mode):
        self.mode_lbl.setText({"select": "Select", "wire": "Wire", "text": "Text", "place": "Place symbol"}[mode])
        {"select": self.a_select, "wire": self.a_wire, "text": self.a_text}.get(mode, self.a_select).setChecked(True)
        if mode == "wire":
            self.status("Wire: click a pin (green) to start, click empty space for bends, click a pin or wire to finish")

    def set_mode(self, mode):
        self.tabs.setCurrentIndex(0)
        self.view.set_mode(mode)
        self.view.setFocus()

    def arm_symbol(self, key):
        if key == "custom_box":
            self.insert_box()
            return
        self.tabs.setCurrentIndex(0)
        self.view.set_mode("place", key)
        self.view.setFocus()

    def _tab_changed(self, i):
        # give the cable schedule the full width; bring the drawing tools back for the schematic
        for d in (self.d_lib, self.d_props):
            d.setVisible(i == 0)
        self._sync_page_tabs(cables=(i == 1))
        if i == 1:
            self.view.set_mode("select")
            self.cables.refresh()
        else:
            self.view.setFocus()

    # ------------------------------------------------------------ editing
    def place_at(self, key, x, y, rot, preset=None):
        self.checkpoint()
        d = engine.create_device(self.project, key, self.page_id, x, y, rot, **(preset or {}))
        msg = f"Placed {self.project.full_tag(d) or d.sym.name}"
        if d.sym.role == "aux" and not (preset or {}).get("tag"):
            msg += "  — linked to coil " + d.tag + " (change the tag in Properties to link another coil)"
        msg += self._autoconnect([d.id])
        self.refresh()
        self.status(msg)
        return d

    def _autoconnect(self, ids):
        if not self.project.settings.get("autoconnect", True):
            return ""
        new = engine.autoconnect(self.project, ids)
        return f"  · auto-connected {len(new)} pin(s)" if new else ""

    def arm_existing(self, did):
        d = self.project.device(did)
        if not d:
            return
        self.tabs.setCurrentIndex(0)
        self.view.set_mode("place", d.symbol, existing=did)
        self.view.setFocus()

    def place_existing(self, did, x, y, rot):
        d = self.project.device(did)
        if not d:
            return
        self.checkpoint()
        d = self.project.device(did)
        d.page, d.x, d.y, d.rot = self.page_id, x, y, rot
        msg = f"Placed {self.project.full_tag(d)} {d.sym.name}" + self._autoconnect([d.id])
        self.refresh()
        self.status(msg)

    def leave_unplaced(self, rest, tag):
        if not rest:
            return
        self.checkpoint()
        for key, pre in rest:
            pre = dict(pre or {})
            pre.pop("part", None)
            pre["tag"] = tag
            engine.create_device(self.project, key, "", 0, 0, 0, **pre)
        self.refresh()
        self.status(f"{len(rest)} function(s) of {tag} left unplaced — drag them from the Device navigator when needed")
        self.d_devs.raise_()

    def on_unplaced_count(self, n):
        self.d_devs.setWindowTitle(f"Devices ({n} unplaced)" if n else "Devices")

    # ------------------------------------------------------------ devices from parts
    def insert_device_dialog(self):
        dlg = PartsManager(self, self, pick_prefix="")
        dlg.only.setVisible(False)
        if dlg.exec() and dlg.chosen:
            self.insert_device(dlg.chosen)

    def _functions(self, rec):
        funcs = engine.functions_from_part(rec)
        if not funcs:
            t = partsdb.default_template(rec.get("product_group", ""), (rec.get("description") or "").lower())
            funcs = engine.functions_from_part({"function_template": t})
        mains = [f for f in funcs if symbols.get(f[0]).role == "main"]
        if mains and funcs[0] not in mains:
            funcs.remove(mains[0])
            funcs.insert(0, mains[0])
        return funcs, bool(mains)

    def insert_device(self, rec):
        if not rec:
            return
        funcs, has_main = self._functions(rec)
        if not funcs:
            QMessageBox.information(self, "Insert device", f"{rec['part_no']} has no function template.\n"
                                    "Add one in Parts management → Function template.")
            return
        self.view.set_mode("select")
        tag = None
        if not has_main and symbols.get(funcs[0][0]).role == "aux":
            tags = engine.main_tags_with_contacts(self.project)
            tag, ok = QInputDialog.getItem(self, "Insert accessory", f"{rec['part_no']} — attach to device:",
                                           tags or ["-K1"], 0, True)
            if not ok or not tag:
                return
            tag = engine.norm_tag(tag)
            main = next((d for d in self.project.devices if d.tag == tag and d.sym.has_contacts), None)
            if main is not None:
                self.checkpoint()
                main.extra_parts.append({"part_no": rec["part_no"], "qty": "1",
                                         "manufacturer": rec.get("manufacturer", "")})
        first_key, first_conn = funcs[0]
        preset = {"conn": first_conn or None}
        if has_main:
            preset["part"] = rec
        if tag:
            preset["tag"] = tag
        self.view.queue = [(k, {"conn": c or None, **({"tag": tag} if tag else {})}) for k, c in funcs[1:]]
        self.view.chain_tag = tag
        self.tabs.setCurrentIndex(0)
        self.view.set_mode("place", first_key, preset=preset, keep_queue=True)
        self.view.setFocus()

    def new_device_dialog(self):
        from PySide6.QtWidgets import QFormLayout, QDialogButtonBox, QLineEdit, QComboBox, QRadioButton
        dlg = QDialog(self)
        dlg.setWindowTitle("New device (unplaced)")
        f = QFormLayout(dlg)
        rb_part = QRadioButton("From part (all functions of its template)")
        rb_sym = QRadioButton("From symbol")
        rb_part.setChecked(True)
        part = QLineEdit()
        part.setCompleter(make_completer(self.parts.all_part_numbers(), part))
        b = QPushButton("…")
        b.clicked.connect(lambda: (lambda d: (d.exec() and d.chosen and part.setText(d.chosen["part_no"])))(
            PartsManager(self, dlg, pick_prefix="")))
        row = QHBoxLayout()
        row.addWidget(part, 1)
        row.addWidget(b)
        sym = QComboBox()
        for sd in symbols.LIB.values():
            if sd.role in ("main", "terminal"):
                sym.addItem(symbol_icon(sd.key, 16), sd.name, sd.key)
        tag = QLineEdit()
        tag.setPlaceholderText("automatic")
        desc = QLineEdit()
        func = QLineEdit()
        loc = QLineEdit()
        f.addRow(rb_part)
        f.addRow("Part number", row)
        f.addRow(rb_sym)
        f.addRow("Symbol", sym)
        f.addRow("Tag (−)", tag)
        f.addRow("Function text", desc)
        f.addRow("Function (=)", func)
        f.addRow("Location (+)", loc)
        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.accepted.connect(dlg.accept)
        bb.rejected.connect(dlg.reject)
        f.addRow(bb)
        dlg.resize(480, 320)
        if not dlg.exec():
            return
        self.checkpoint()
        if rb_part.isChecked():
            rec = self.parts.get(part.text().strip())
            if not rec:
                QMessageBox.warning(self, "New device", "Part not found in the parts database.")
                return
            n = self._create_unplaced(rec, tag.text().strip(), desc.text(), func.text(), loc.text())
        else:
            d = engine.create_device(self.project, sym.currentData(), "", 0, 0, 0, tag=tag.text().strip() or None)
            d.description, d.func, d.loc = desc.text(), func.text().lstrip("="), loc.text().lstrip("+")
            n = 1
        self.refresh()
        self.d_devs.raise_()
        self.status(f"{n} unplaced function(s) created — drag them from the Device navigator onto a page")

    def _create_unplaced(self, rec, tag="", desc="", func="", loc=""):
        funcs, has_main = self._functions(rec)
        tag = engine.norm_tag(tag) if tag else None
        first = None
        for i, (k, conn) in enumerate(funcs):
            d = engine.create_device(self.project, k, "", 0, 0, 0, tag=tag or (first.tag if first else None),
                                     conn=conn or None, part=rec if i == 0 else None)
            if i == 0:
                first = d
                d.description = desc or d.description
            d.func, d.loc = func.lstrip("="), loc.lstrip("+")
        return len(funcs)

    def import_device_list(self, path=None):
        if path is None:
            path, _ = QFileDialog.getOpenFileName(self, "Import device list", "", "Excel or CSV (*.xlsx *.csv)")
        if not path:
            return
        from openpyxl import load_workbook
        import csv as _csv
        if path.lower().endswith(".csv"):
            with open(path, newline="", encoding="utf-8-sig") as fh:
                data = list(_csv.reader(fh, _csv.Sniffer().sniff(fh.read(2048), ",;\t")))
        else:
            ws = load_workbook(path, data_only=True, read_only=True).active
            data = [["" if c is None else str(c) for c in r] for r in ws.iter_rows(values_only=True)]
        if not data:
            return
        hdr = [h.strip().lower() for h in data[0]]

        def col(*names):
            for n in names:
                if n in hdr:
                    return hdr.index(n)
            return None
        ci = {k: col(*v) for k, v in {"tag": ("tag", "device tag", "bmk", "device"), "part": ("part number", "part no",
              "part_no", "article", "artikelnummer"), "desc": ("description", "function text", "designation"),
              "func": ("function", "=", "function (=)"), "loc": ("location", "+", "location (+)"),
              "symbol": ("symbol",)}.items()}
        self.checkpoint()
        n_dev = n_fun = 0
        missing = []
        for r in data[1:]:
            def g(k):
                i = ci[k]
                return r[i].strip() if i is not None and i < len(r) and r[i] else ""
            if not any(r):
                continue
            rec = self.parts.get(g("part")) if g("part") else None
            if rec:
                n_fun += self._create_unplaced(rec, g("tag"), g("desc"), g("func"), g("loc"))
            else:
                key = g("symbol") if g("symbol") in symbols.LIB else None
                if not key:
                    t = g("tag").lstrip("-")
                    letter = next((ch for ch in t if ch.isalpha()), "")
                    key = next((s.key for s in symbols.LIB.values() if s.prefix == letter and s.role == "main"),
                               "blackbox")
                d = engine.create_device(self.project, key, "", 0, 0, 0, tag=g("tag") or None)
                d.description, d.func, d.loc = g("desc"), g("func").lstrip("="), g("loc").lstrip("+")
                d.part_no = g("part")
                if g("part"):
                    missing.append(g("part"))
                n_fun += 1
            n_dev += 1
        self.refresh()
        self.d_devs.raise_()
        msg = f"Imported {n_dev} devices ({n_fun} unplaced functions)."
        if missing:
            msg += f"\n\n{len(missing)} part numbers were not found in the parts database: " + ", ".join(missing[:10])
        QMessageBox.information(self, "Import device list", msg)

    def delete_devices(self, ids):
        self.checkpoint()
        for i in ids:
            self.project.remove_device(i)
        self.refresh()

    def add_unplaced_function(self, dev, key):
        self.checkpoint()
        engine.create_device(self.project, key, "", 0, 0, 0, tag=dev.tag)
        self.refresh()
        self.d_devs.raise_()
        self.status(f"New {symbols.get(key).name} for {dev.tag} created unplaced — drag it onto the page")

    def device_dialog(self, dev):
        dev = self.project.device(dev.id) or dev
        DeviceDialog(self, dev, self).exec()

    def apply_device_dialog(self, dev, data):
        self.checkpoint()
        p = self.project
        d = p.device(dev.id)
        if d is None:
            return
        old_full = p.full_tag(d)
        old_tag = d.tag
        if data["symbol"] != d.symbol:
            d.symbol = data["symbol"]
        d.func, d.loc, d.description, d.rot = data["func"], data["loc"], data["description"], data["rot"]
        d.props = data["props"]
        if "conn" in data:
            if data["conn"] != [p.pin_label(d, pid) for pid, *_ in d.sym.pins]:
                d.conn = data["conn"]
                if d.sym.role == "aux":
                    d.props["_fixed_conn"] = "1"
        if "parts" in data:
            rows = data["parts"]
            if rows:
                d.part_no, d.manufacturer = rows[0]["part_no"], rows[0].get("manufacturer", "")
                d.extra_parts = [{"part_no": r["part_no"], "qty": r.get("qty", "1"),
                                  "manufacturer": r.get("manufacturer", "")} for r in rows[1:]]
            else:
                d.part_no, d.manufacturer, d.extra_parts = "", "", []
        d.tag = old_tag
        engine.rename_device(p, d, data["tag"])
        sel = self.scene.selected_ids()
        self.refresh()
        self.scene.select_ids(sel)

    def insert_box(self):
        import json as _json
        dlg = BoxDialog(parent=self)
        dlg.example.setCurrentIndex(1)
        dlg._load_example(1)
        if not dlg.exec():
            return
        spec = dlg.spec()
        preset = {"props": {"_box": _json.dumps(spec)}}
        if dlg.tag.text().strip():
            preset["tag"] = dlg.tag.text().strip()
        self.tabs.setCurrentIndex(0)
        self.view.set_mode("place", "custom_box", preset=preset)
        self.view.setFocus()

    def edit_box(self, dev):
        import json as _json
        dev = self.project.device(dev.id) or dev
        try:
            spec = _json.loads(dev.props.get("_box") or "{}")
        except ValueError:
            spec = {}
        dlg = BoxDialog(spec, dev.tag, self)
        if not dlg.exec():
            return
        self.checkpoint()
        d = self.project.device(dev.id)
        engine.update_box(self.project, d, dlg.spec())
        if dlg.tag.text().strip():
            engine.rename_device(self.project, d, dlg.tag.text().strip())
        sel = self.scene.selected_ids()
        self.refresh()
        self.scene.select_ids(sel)

    def rename_selected(self):
        devs = [it.dev for it in self.scene.selectedItems() if isinstance(it, DeviceItem)]
        if devs:
            self.rename_tag(devs[0])

    def rename_tag(self, dev):
        dev = self.project.device(dev.id) or dev
        sug = engine.next_tag(self.project, dev.sym.prefix, dev.page, dev.id) if dev.sym.prefix else ""
        tag, ok = QInputDialog.getText(self, "Device tag (DT)",
                                       f"New tag for {self.project.full_tag(dev)}  ({dev.sym.name})\n"
                                       f"Any name is allowed, e.g. -73FCU3, -73W4.3, -BILGE_PUMP\n"
                                       f"Contacts / PLC channels of this device follow automatically.",
                                       text=dev.tag or sug)
        if not ok or not tag.strip() or engine.norm_tag(tag) == dev.tag:
            return
        self.checkpoint()
        engine.rename_device(self.project, self.project.device(dev.id), tag.strip())
        sel = self.scene.selected_ids()
        self.refresh()
        self.scene.select_ids(sel)
        self.status(f"Renamed to {engine.norm_tag(tag)}")

    # ------------------------------------------------------------ macros
    def save_macro(self):
        from PySide6.QtWidgets import QFormLayout, QDialogButtonBox, QLineEdit, QComboBox
        ids = self.scene.selected_ids()
        p = self.project
        whole = False
        if not ids:
            if QMessageBox.question(self, "Save macro", "Nothing is selected. Save the whole page as a page "
                                                        "template macro?") != QMessageBox.Yes:
                return
            devs, wires, texts = p.on_page(self.page_id)
            ids = [x.id for x in devs + wires + texts]
            whole = True
        dlg = QDialog(self)
        dlg.setWindowTitle("Save macro")
        f = QFormLayout(dlg)
        name = QLineEdit(p.page(self.page_id).title if whole else "")
        cat = QComboBox()
        cat.setEditable(True)
        cat.addItems(sorted({m.get("category", "General") for m in macros.list_macros()} | {"Page templates"}))
        cat.setCurrentText("Page templates" if whole else "General")
        desc = QLineEdit()
        f.addRow("Name", name)
        f.addRow("Category", cat)
        f.addRow("Description", desc)
        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.accepted.connect(dlg.accept)
        bb.rejected.connect(dlg.reject)
        f.addRow(bb)
        dlg.resize(420, 160)
        if not dlg.exec() or not name.text().strip():
            return
        data = engine.copy_selection(p, [i for i in ids if p.device(i)], [i for i in ids if p.wire(i)],
                                     [i for i in ids if p.text(i)])
        macros.save_macro(name.text().strip(), cat.currentText(), desc.text(), data)
        self.macro_panel.refresh()
        self.lib_tabs.setCurrentWidget(self.macro_panel)
        self.status(f"Macro '{name.text().strip()}' saved")

    def _load_macro(self, path):
        import json as _json
        with open(path, encoding="utf-8") as fh:
            return _json.load(fh)

    def arm_macro_path(self, path):
        m = self._load_macro(path)
        self.tabs.setCurrentIndex(0)
        self.view.set_mode("macro", macro=m["data"])
        self.view.setFocus()

    def place_macro(self, data, x, y):
        self.checkpoint()
        ids = engine.paste(self.project, data, self.page_id, x, y)
        self.refresh()
        self.scene.clearSelection()
        self.scene.select_ids(ids)
        self.status(f"Macro inserted — {len(ids)} objects, devices re-tagged")

    def place_macro_path(self, path, x, y):
        self.place_macro(self._load_macro(path)["data"], x, y)

    def new_page_from_macro(self, path):
        m = self._load_macro(path)
        self.checkpoint()
        cur = self.project.page(self.page_id)
        pg = Page(title=m["name"], func=cur.func if cur else "", loc=cur.loc if cur else "")
        self.project.pages.insert(self.project.page_no(self.page_id), pg)
        self.page_id = pg.id
        engine.paste(self.project, m["data"], pg.id, 30, 30)
        self.refresh()
        self.status(f"New page from template '{m['name']}'")

    def open_macro_folder(self):
        from PySide6.QtGui import QDesktopServices
        from PySide6.QtCore import QUrl
        QDesktopServices.openUrl(QUrl.fromLocalFile(macros.macro_dir()))

    # ------------------------------------------------------------ context menu
    def context_menu(self, item, gpos, spt):
        from PySide6.QtWidgets import QMenu
        m = QMenu(self)
        if isinstance(item, DeviceItem):
            d = item.dev
            m.addAction("Device properties…", lambda: self.device_dialog(d))
            if d.sym.role != "link":
                m.addAction("Rename tag (DT)…   F2", lambda: self.rename_tag(d))
            if d.symbol == "custom_box":
                m.addAction("Edit pins / black box…", lambda: self.edit_box(d))
            fun = [f for f in self.project.functions_of(d) if f.id != d.id]
            if fun:
                sub = m.addMenu(f"Go to function of {d.tag}")
                for f in fun:
                    lbl = f"{f.sym.name}  {'-'.join(f.conn[:2])}  /{self.project.location(f)}"
                    if f.page:
                        sub.addAction(lbl, lambda f=f: self.goto_device(f.id))
                    else:
                        sub.addAction(lbl + "  → place", lambda f=f: self.arm_existing(f.id))
            if d.sym.has_contacts:
                m.addAction("Add NO contact (unplaced)", lambda: self.add_unplaced_function(d, "contact_no"))
                m.addAction("Add NC contact (unplaced)", lambda: self.add_unplaced_function(d, "contact_nc"))
            if d.sym.bom:
                m.addAction("Select part…", lambda: self.pick_part(d))
            m.addSeparator()
            m.addAction(self.a_rot)
            m.addAction(self.a_dup)
            m.addAction(self.a_copy)
            m.addAction(self.a_macro)
            m.addSeparator()
            m.addAction("Unplace (keep device in navigator)", lambda: self.unplace(self.scene.selected_ids()))
            m.addAction(self.a_del)
        elif isinstance(item, WireItem):
            m.addAction("Wire properties", self.focus_properties)
            m.addAction("Straighten", lambda: self.edit_wires([item.wire], "pts", []))
            m.addAction("New cable for selected wires…",
                        lambda: self.new_cable_for_wires([it.wire for it in self.scene.selectedItems()
                                                          if isinstance(it, WireItem)]))
            m.addSeparator()
            m.addAction(self.a_del)
        else:
            m.addAction(self.a_paste)
            m.addAction(self.a_device)
            m.addAction("Insert text here", lambda: self.add_text(*self._snap(spt)))
            m.addAction("Insert picture…", lambda: self.insert_picture())
            m.addAction("Insert custom device (black box)…", self.insert_box)
            m.addSeparator()
            m.addAction("Auto-connect all symbols on this page", self.autoconnect_page)
            m.addAction(self.a_macro)
            m.addAction("Page properties…", self.edit_page)
        m.exec(gpos)

    def _snap(self, pt):
        s = self.view.snap(pt)
        return s.x(), s.y()

    def unplace(self, ids):
        devs = [i for i in ids if self.project.device(i)]
        if not devs:
            return
        self.checkpoint()
        for i in devs:
            d = self.project.device(i)
            for w in list(self.project.wires):
                if any(e.get("dev") == i for e in (w.a, w.b)):
                    self.project.wires.remove(w)
            d.page = ""
        self.refresh()
        self.status(f"{len(devs)} function(s) moved to the Device navigator (unplaced)")

    def autoconnect_page(self):
        self.checkpoint()
        devs, _, _ = self.project.on_page(self.page_id)
        new = engine.autoconnect(self.project, [d.id for d in devs])
        self.refresh()
        self.status(f"Auto-connected {len(new)} pin(s)")

    def _toggle_autoconnect(self, v):
        self.project.settings["autoconnect"] = bool(v)
        self.status("Auto-connect " + ("on" if v else "off"))

    def _toggle_unconnected(self, v):
        self.scene.show_unconnected = v
        self.scene.update()

    def add_wire(self, a, b, pts):
        self.checkpoint()
        ign = [e["dev"] for e in (a, b) if "dev" in e]
        pts = engine.route_points(self.project, self.page_id, self.project.end_pos(a), pts,
                                  self.project.end_pos(b), ignore=())
        w = Wire(page=self.page_id, a=a, b=b, pts=pts)
        self.project.wires.append(w)
        self.refresh()
        nl = engine.Netlist(self.project)
        net = nl.net_of_wire(w.id)
        self.status(f"Wire added — potential {net['name'] if net else ''}")
        return w

    def _text_dialog(self, t=None):
        from PySide6.QtWidgets import QFormLayout, QDialogButtonBox, QPlainTextEdit, QDoubleSpinBox, QComboBox
        dlg = QDialog(self)
        dlg.setWindowTitle("Text")
        f = QFormLayout(dlg)
        e = QPlainTextEdit(t.text if t else "")
        e.setMinimumHeight(90)
        size = QDoubleSpinBox()
        size.setRange(1.5, 30)
        size.setSingleStep(0.5)
        size.setSuffix(" mm")
        size.setValue(t.size if t else 3.5)
        bold = QCheckBox("Bold")
        bold.setChecked(bool(t and t.bold))
        und = QCheckBox("Underline")
        und.setChecked(bool(t and t.underline))
        col = QComboBox()
        for name, val in (("Black", ""), ("Blue (headings)", "#1565C0"), ("Navy", "#0B2545"), ("Red", "#D32F2F"),
                          ("Green", "#2E7D32"), ("Grey", "#757575")):
            col.addItem(name, val)
        if t and t.colour:
            i = col.findData(t.colour)
            col.setCurrentIndex(i if i >= 0 else 0)
        row = QHBoxLayout()
        row.addWidget(bold)
        row.addWidget(und)
        row.addStretch()
        f.addRow("Text", e)
        f.addRow("Height", size)
        f.addRow("Style", row)
        f.addRow("Colour", col)
        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.accepted.connect(dlg.accept)
        bb.rejected.connect(dlg.reject)
        f.addRow(bb)
        dlg.resize(420, 300)
        if not dlg.exec() or not e.toPlainText().strip():
            return None
        return {"text": e.toPlainText(), "size": size.value(), "bold": bold.isChecked(),
                "underline": und.isChecked(), "colour": col.currentData() or ""}

    def add_text(self, x, y):
        v = self._text_dialog()
        if v:
            self.checkpoint()
            self.project.texts.append(Text(page=self.page_id, x=x, y=y, **v))
            self.refresh()

    def edit_text(self, t):
        v = self._text_dialog(t)
        if v:
            self.checkpoint()
            tt = self.project.text(t.id) or t
            for k, val in v.items():
                setattr(tt, k, val)
            self.refresh()

    def edit_text_obj(self, t, s, size, **fmt):
        self.checkpoint()
        t = self.project.text(t.id) or t
        t.text, t.size = s, size
        for k, v in fmt.items():
            setattr(t, k, v)
        self.refresh()

    def insert_picture(self, path=None):
        import base64
        from PySide6.QtGui import QImage
        from PySide6.QtCore import QBuffer, QByteArray, QIODevice
        if path is None:
            path, _ = QFileDialog.getOpenFileName(self, "Insert picture", "", "Images (*.png *.jpg *.jpeg *.bmp)")
        if not path:
            return
        img = QImage(path)
        if img.isNull():
            QMessageBox.warning(self, "Insert picture", "Could not read the image.")
            return
        if max(img.width(), img.height()) > 1400:
            img = img.scaled(1400, 1400, Qt.KeepAspectRatio, Qt.SmoothTransformation)
        ba = QByteArray()
        buf = QBuffer(ba)
        buf.open(QIODevice.WriteOnly)
        img.save(buf, "PNG")
        from ..model import Image as ImgModel
        self.checkpoint()
        self.project.images.append(ImgModel(page=self.page_id, x=60, y=60, w=60,
                                            data=base64.b64encode(bytes(ba)).decode()))
        self.refresh()
        self.status("Picture inserted — drag to move, set its width in Properties")

    def edit_image(self, img, w):
        self.checkpoint()
        i = self.project.image(img.id) or img
        i.w = w
        sel = self.scene.selected_ids()
        self.refresh()
        self.scene.select_ids(sel)

    def set_wire_colour_mode(self, mode):
        self.project.settings["wire_colour_mode"] = mode
        self.scene.build()
        self.set_dirty()

    def delete_selected(self):
        if self.tabs.currentIndex() == 1:
            self.cables.delete()
            return
        ids = self.scene.selected_ids()
        if not ids:
            return
        self.checkpoint()
        p = self.project
        for i in ids:
            if p.device(i):
                p.remove_device(i)
        p.wires = [w for w in p.wires if w.id not in ids]
        p.texts = [t for t in p.texts if t.id not in ids]
        p.images = [i for i in p.images if i.id not in ids]
        self.refresh()
        self.status(f"Deleted {len(ids)} object(s)")

    def rotate_selected(self):
        if self.view.rotate_ghost():
            return
        devs = [it.dev for it in self.scene.selectedItems() if isinstance(it, DeviceItem)]
        if not devs:
            return
        self.checkpoint()
        for d in devs:
            d.rot = (d.rot + 90) % 360
        self.refresh()

    def commit_move(self, snap, moved_ids, dx, dy):
        self.undo_stack.append(snap)
        self.redo_stack.clear()
        self.set_dirty()
        moved = set(moved_ids)
        sel = set(self.scene.selected_ids())
        for w in self.project.wires:
            if w.page != self.page_id:
                continue
            ends_moved = [("dev" in e and e["dev"] in moved) for e in (w.a, w.b)]
            if all(ends_moved) or (w.id in sel and (dx or dy)):
                w.pts = [[x + dx, y + dy] for x, y in w.pts]
                if w.id in sel:
                    for e in (w.a, w.b):
                        if "dev" not in e:
                            e["x"] += dx
                            e["y"] += dy
        msg = self._autoconnect(moved_ids) if moved_ids else ""
        self.refresh()
        if msg:
            self.status(msg.strip(" ·"))

    def edit_device(self, d, field, value):
        d = self.project.device(d.id) or d
        old = getattr(d, field, None)
        if field == "conn":
            value = [v.strip() for v in str(value).split(",")]
        if old == value:
            return
        self.checkpoint()
        if field == "tag":
            d.tag = value
            engine.on_tag_changed(self.project, d)
        elif field == "props":
            d.props = dict(value)
        elif field == "part_no":
            d.part_no = value.strip()
            rec = self.parts.get(d.part_no) if d.part_no else None
            if rec:
                d.manufacturer = rec.get("manufacturer") or d.manufacturer
                if not d.description:
                    d.description = rec.get("description", "")
        else:
            setattr(d, field, value)
        sel = self.scene.selected_ids()
        self.refresh()
        self.scene.select_ids(sel)

    def edit_wires(self, wires, attr, value):
        self.checkpoint()
        for w in wires:
            w = self.project.wire(w.id) or w
            setattr(w, attr, value)
        if attr == "cable" and value and not self.project.cable(value):
            self.project.cables.append(model.new_cable(value))
        sel = self.scene.selected_ids()
        self.refresh()
        self.scene.select_ids(sel)

    def new_cable_for_wires(self, wires):
        tag, ok = QInputDialog.getText(self, "New cable", "Cable tag:",
                                       text=engine.next_cable_tag(self.project, self.page_id))
        if not ok or not tag.strip():
            self.on_selection()
            return
        self.checkpoint()
        tag = tag.strip()
        c = self.project.cable(tag) or model.new_cable(tag)
        if c not in self.project.cables:
            c["cores"] = str(max(2, len(wires)))
            self.project.cables.append(c)
        for i, w in enumerate(self._sorted_wires(wires), 1):
            w = self.project.wire(w.id)
            w.cable, w.core = tag, w.core or str(i)
        sel = self.scene.selected_ids()
        self.refresh()
        self.scene.select_ids(sel)
        self.status(f"Cable {tag} created and assigned to {len(wires)} wire(s) — complete it in the Cable schedule tab")

    def _sorted_wires(self, wires):
        p = self.project
        return sorted(wires, key=lambda w: (p.end_pos(w.a)[0], p.end_pos(w.a)[1]))

    def auto_cores(self, wires):
        self.checkpoint()
        for i, w in enumerate(self._sorted_wires(wires), 1):
            (self.project.wire(w.id) or w).core = str(i)
        sel = self.scene.selected_ids()
        self.refresh()
        self.scene.select_ids(sel)

    def pick_part(self, d):
        dlg = PartsManager(self, self, pick_prefix=d.sym.prefix)
        if dlg.exec() and dlg.chosen:
            r = dlg.chosen
            self.checkpoint()
            d = self.project.device(d.id)
            d.part_no = r["part_no"]
            d.manufacturer = r.get("manufacturer", "")
            if not d.description:
                d.description = r.get("description", "")
            sel = self.scene.selected_ids()
            self.refresh()
            self.scene.select_ids(sel)

    # ------------------------------------------------------------ clipboard
    def copy(self):
        ids = self.scene.selected_ids()
        p = self.project
        self._clip = engine.copy_selection(p, [i for i in ids if p.device(i)], [i for i in ids if p.wire(i)],
                                           [i for i in ids if p.text(i)])
        self._paste_n = 0
        QGuiApplication.clipboard().setText(json.dumps({"secad_clip": self._clip}))
        self.status(f"Copied {len(ids)} object(s)")

    def cut(self):
        self.copy()
        self.delete_selected()

    def paste(self):
        clip = self._clip
        try:
            d = json.loads(QGuiApplication.clipboard().text())
            clip = d.get("secad_clip", clip)
        except Exception:
            pass
        if not clip or not any(clip.get(k) for k in ("devices", "wires", "texts")):
            return
        self._paste_n += 1
        self.checkpoint()
        off = 10 * self._paste_n
        ids = engine.paste(self.project, clip, self.page_id, off, off)
        self.refresh()
        self.scene.clearSelection()
        self.scene.select_ids(ids)
        self.status(f"Pasted {len(ids)} object(s) — devices re-tagged automatically")

    def duplicate(self):
        self.copy()
        self.paste()

    # ------------------------------------------------------------ pages
    def open_page(self, pid):
        if not pid or pid == self.page_id and self.scene.page_id == pid:
            self.tabs.setCurrentIndex(0)
            self._sync_page_tabs()
            return
        self.page_id = pid
        self.scene.page_id = pid
        self.scene.build()
        self.view.refresh_ghost()
        self.pages_nav.refresh()
        self.tabs.setCurrentIndex(0)
        self._sync_page_tabs()
        self.on_selection()

    def step_page(self, d):
        n = self.project.page_no(self.page_id) - 1 + d
        if 0 <= n < len(self.project.pages):
            self.open_page(self.project.pages[n].id)

    def add_page(self):
        cur = self.project.page(self.page_id)
        pg = Page(title=f"Page {len(self.project.pages) + 1}", func=cur.func if cur else "", loc=cur.loc if cur else "")
        dlg = PageDialog(pg, self)
        if dlg.exec():
            self.checkpoint()
            pg.title, pg.func, pg.loc = dlg.title.text(), dlg.func.text().lstrip("="), dlg.loc.text().lstrip("+")
            pg.number = dlg.number.text().strip()
            idx = self.project.page_no(self.page_id)
            self.project.pages.insert(idx, pg)
            self.page_id = pg.id
            self.refresh()

    def edit_page(self):
        pg = self.project.page(self.page_id)
        if not pg:
            return
        dlg = PageDialog(pg, self)
        if dlg.exec():
            self.checkpoint()
            pg = self.project.page(self.page_id)
            pg.title, pg.func, pg.loc = dlg.title.text(), dlg.func.text().lstrip("="), dlg.loc.text().lstrip("+")
            pg.number = dlg.number.text().strip()
            self.refresh()

    def delete_page(self):
        pg = self.project.page(self.page_id)
        if not pg or len(self.project.pages) <= 1:
            return
        if QMessageBox.question(self, "Delete page", f"Delete page '{pg.title}' and everything on it?") != QMessageBox.Yes:
            return
        self.checkpoint()
        n = self.project.page_no(pg.id)
        self.project.remove_page(pg.id)
        self.page_id = self.project.pages[max(0, n - 2)].id
        self.refresh()

    def move_page(self, d):
        i = self.project.page_no(self.page_id) - 1
        j = i + d
        if 0 <= j < len(self.project.pages):
            self.checkpoint()
            ps = self.project.pages
            ps[i], ps[j] = ps[j], ps[i]
            self.refresh()

    def duplicate_page(self):
        src = self.project.page(self.page_id)
        if not src:
            return
        self.checkpoint()
        p = self.project
        pg = Page(title=src.title + " (copy)", func=src.func, loc=src.loc)
        p.pages.insert(p.page_no(src.id), pg)
        devs, wires, texts = p.on_page(src.id)
        clip = engine.copy_selection(p, [d.id for d in devs], [w.id for w in wires], [t.id for t in texts])
        engine.paste(p, clip, pg.id, 0, 0)
        self.page_id = pg.id
        self.refresh()
        self.status("Page duplicated — devices received new tags")

    # ------------------------------------------------------------ navigation
    def goto_device(self, did):
        d = self.project.device(did)
        if not d:
            return
        self.open_page(d.page)
        self.scene.clearSelection()
        it = self.scene.dev_items.get(did)
        if it:
            it.setSelected(True)
            self.view.centerOn(it)
            if self.view.transform().m11() < 4:
                self.view.resetTransform()
                self.view.scale(5, 5)
                self.view.centerOn(it)

    def goto_wire(self, wid):
        w = self.project.wire(wid)
        if not w:
            return
        self.open_page(w.page)
        self.scene.clearSelection()
        it = self.scene.wire_items.get(wid)
        if it:
            it.setSelected(True)
            self.view.centerOn(it)

    # ------------------------------------------------------------ project-level
    def edit_project(self):
        dlg = ProjectDialog(self.project, self)
        if dlg.exec():
            self.checkpoint()
            dlg.apply(self.project)
            self.refresh()

    def renumber(self):
        if QMessageBox.question(self, "Renumber devices",
                                "Re-tag all devices in reading order (page → column → top-down)?\n"
                                "Contacts follow their coils. This can be undone.") != QMessageBox.Yes:
            return
        self.checkpoint()
        res = engine.renumber_all(self.project)
        changed = sum(1 for a, b in res.values() if a != b)
        self.refresh()
        self.status(f"Renumbered — {changed} tag(s) changed")

    def run_check(self):
        self.checks.refresh()
        self.d_checks.show()
        self.d_checks.raise_()

    def show_reports(self, start=None):
        ReportsDialog(self, self, start=start if isinstance(start, str) else None).exec()

    def show_parts(self):
        PartsManager(self, self).exec()
        self.cables.refresh()

    def default_name(self, suffix):
        base = os.path.splitext(self.path)[0] if self.path else re.sub(r"[^\w\-]+", "_", self.project.info.get("name", "project"))
        return base + suffix

    def export_pdf(self):
        path, _ = QFileDialog.getSaveFileName(self, "Export PDF", self.default_name(".pdf"), "PDF (*.pdf)")
        if not path:
            return
        from ..pdfexport import export_pdf
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            export_pdf(self.project, path, self.parts)
        finally:
            QApplication.restoreOverrideCursor()
        self.status(f"PDF exported: {path}")
        QMessageBox.information(self, "Export PDF", f"Saved:\n{path}")

    def export_excel(self):
        path, _ = QFileDialog.getSaveFileName(self, "Export Excel", self.default_name("_reports.xlsx"), "Excel (*.xlsx)")
        if not path:
            return
        reports.export_xlsx(self.project, path, self.parts)
        self.status(f"Excel exported: {path}")
        QMessageBox.information(self, "Export Excel", f"Saved:\n{path}")

    # ------------------------------------------------------------ files
    def _maybe_save(self):
        if not self.dirty:
            return True
        r = QMessageBox.question(self, APP, "Save changes to the current project?",
                                 QMessageBox.Save | QMessageBox.Discard | QMessageBox.Cancel)
        if r == QMessageBox.Save:
            return self.save()
        return r == QMessageBox.Discard

    def _set_project(self, p, path=None):
        self.project = p
        self.path = path
        self.page_id = p.pages[0].id if p.pages else None
        self.undo_stack.clear()
        self.redo_stack.clear()
        self.dirty = False
        self.refresh()
        self.set_dirty(False)
        self.view.fit_page()

    def new_project(self):
        if not self._maybe_save():
            return
        p = Project()
        dlg = ProjectDialog(p, self, new=True)
        if not dlg.exec():
            return
        if dlg.demo is not None and dlg.demo.isChecked():
            p = samples.build_demo()
        else:
            p.pages.append(Page(title="Main distribution"))
        dlg.apply(p)
        self._set_project(p)

    def open_example_fancoil(self):
        from .. import example_fancoil
        if self._maybe_save():
            p = example_fancoil.build()
            self._set_project(p)
            self.open_page(p.pages[3].id if len(p.pages) > 3 else p.pages[0].id)

    def open_example(self):
        if self._maybe_save():
            self._set_project(samples.build_demo())

    def open_file(self, path=None):
        if path is None:
            if not self._maybe_save():
                return
            path, _ = QFileDialog.getOpenFileName(self, "Open project", "", f"Sunreef ECAD (*{model.FILE_EXT})")
            if not path:
                return
        try:
            p = Project.load(path)
        except Exception as ex:
            QMessageBox.warning(self, "Open", f"Could not open {path}:\n{ex}")
            return
        self._set_project(p, path)
        self._add_recent(path)

    def save(self):
        if not self.path:
            return self.save_as()
        self.project.save(self.path)
        self.set_dirty(False)
        self.status(f"Saved {self.path}")
        return True

    def save_as(self):
        path, _ = QFileDialog.getSaveFileName(self, "Save project", self.default_name(model.FILE_EXT),
                                              f"Sunreef ECAD (*{model.FILE_EXT})")
        if not path:
            return False
        if not path.endswith(model.FILE_EXT):
            path += model.FILE_EXT
        self.path = path
        self._add_recent(path)
        return self.save()

    def _add_recent(self, path):
        rec = [r for r in (self.settings.value("recent", []) or []) if r != path]
        rec.insert(0, path)
        self.settings.setValue("recent", rec[:8])
        self._update_recent()

    def _update_recent(self):
        self.recent_menu.clear()
        for r in self.settings.value("recent", []) or []:
            self.recent_menu.addAction(r, lambda r=r: (self._maybe_save() and self.open_file(r)))
        self.recent_menu.setEnabled(not self.recent_menu.isEmpty())

    def _autosave(self):
        if self.dirty:
            d = os.path.join(os.path.expanduser("~"), ".sunreef_ecad")
            os.makedirs(d, exist_ok=True)
            self.project.save(os.path.join(d, "autosave" + model.FILE_EXT))

    def closeEvent(self, e):
        if self._maybe_save():
            e.accept()
        else:
            e.ignore()

    # ------------------------------------------------------------ view toggles / help
    def _toggle_grid(self, v):
        self.scene.show_grid = v
        self.scene.update()

    def _toggle_wn(self, v):
        self.scene.show_wire_numbers = v
        self.scene.update()

    def show_welcome(self):
        dlg = QDialog(self)
        dlg.setWindowTitle(f"Welcome to {APP}")
        lay = QVBoxLayout(dlg)
        lay.addWidget(QLabel(f"<h2 style='color:#0B2545'>SUNREEF YACHTS · Electrical CAD</h2>"
                             "<p>Design schematics, generate cable schedules, terminal plans, BOMs and PDFs.</p>"))
        row = QHBoxLayout()
        for text, fn in (("New project…", self.new_project), ("Open example project", self.open_example),
                         ("Example: Fancoil Port (EPLAN style)", self.open_example_fancoil),
                         ("Open file…", lambda: self.open_file())):
            b = QPushButton(text)
            b.setMinimumHeight(40)
            b.clicked.connect(lambda _=False, fn=fn: (dlg.accept(), fn()))
            row.addWidget(b)
        lay.addLayout(row)
        cb = QCheckBox("Don't show this again")
        cb.toggled.connect(lambda v: self.settings.setValue("skip_welcome", v))
        lay.addWidget(cb)
        dlg.exec()

    def show_shortcuts(self):
        QMessageBox.information(self, "Keyboard shortcuts", """
<table cellpadding=3>
<tr><td><b>S</b> / Esc</td><td>Select mode</td></tr>
<tr><td><b>W</b></td><td>Wire mode (or just click any pin)</td></tr>
<tr><td><b>T</b></td><td>Text</td></tr>
<tr><td><b>R</b></td><td>Rotate selection / symbol being placed</td></tr>
<tr><td><b>Del</b></td><td>Delete</td></tr>
<tr><td><b>Ctrl+C / X / V / D</b></td><td>Copy / cut / paste / duplicate (auto re-tag)</td></tr>
<tr><td><b>Ctrl+Z / Ctrl+Y</b></td><td>Undo / redo</td></tr>
<tr><td><b>F</b></td><td>Zoom to page &nbsp; · &nbsp; wheel = zoom, middle button = pan</td></tr>
<tr><td><b>PgUp / PgDn</b></td><td>Previous / next page</td></tr>
<tr><td><b>Ctrl+I</b></td><td>Insert device from parts database (places coil, contacts… in sequence)</td></tr>
<tr><td><b>Ctrl+M</b></td><td>Save selection as macro</td></tr>
<tr><td><b>Ctrl+Shift+M</b></td><td>Parts management</td></tr>
<tr><td><b>Ctrl+F</b></td><td>Find symbol</td></tr>
<tr><td><b>Ctrl+L</b></td><td>Cable schedule</td></tr>
<tr><td><b>Ctrl+R</b></td><td>Reports</td></tr>
<tr><td><b>F5</b></td><td>Project check</td></tr>
<tr><td><b>Ctrl+P / Ctrl+E</b></td><td>Export PDF / Excel</td></tr>
</table>""")

    def about(self):
        QMessageBox.about(self, APP, f"<b>{APP}</b> 1.0<br>Electrical CAD for Sunreef Yachts.<br><br>"
                                     "Schematics · auto tagging · cross references · cable schedule · "
                                     "terminal diagrams · BOM · PLC I/O · PDF / Excel export.")
''')

# ====================================================================================================
# MODULE secad.ui.panels
# ====================================================================================================
_SOURCES['secad.ui.panels'] = (False, r'''"""Dock panels: symbol library, page navigator, device navigator, properties, project check."""
from PySide6.QtCore import Qt, QMimeData, QSize, QRectF, QByteArray
from PySide6.QtGui import QPixmap, QPainter, QIcon, QDrag, QColor, QTransform
from PySide6.QtWidgets import (QCompleter, QWidget, QVBoxLayout, QHBoxLayout, QLineEdit, QTreeWidget, QTreeWidgetItem,
                               QToolButton, QLabel, QFormLayout, QComboBox, QPushButton, QTableWidget,
                               QTableWidgetItem, QHeaderView, QPlainTextEdit, QDoubleSpinBox, QAbstractItemView,
                               QStyle, QMenu, QFrame, QSizePolicy, QScrollArea, QMessageBox)

from .. import symbols, engine
from ..engine import _natural
from . import draw
from .canvas import MIME_SYMBOL, MIME_DEVICE, MIME_MACRO

CSA_LIST = ["0.5", "0.75", "1.0", "1.5", "2.5", "4", "6", "10", "16", "25", "35", "50", "70", "95", "120", "150"]
COLOURS = ["", "BK", "BN", "RD", "OG", "YE", "GN", "BU", "VT", "GY", "WH", "PK", "GNYE", "DBU", "BK/WH"]
_icon_cache = {}


def symbol_icon(key, size=40):
    k = (key, size)
    if k in _icon_cache:
        return _icon_cache[k]
    sym = symbols.get(key)
    pm = QPixmap(size * 2, size * 2)
    pm.fill(Qt.transparent)
    p = QPainter(pm)
    p.setRenderHint(QPainter.Antialiasing)
    p.setPen(Qt.NoPen)
    p.setBrush(QColor("#FFFFFF"))
    p.drawRoundedRect(QRectF(1, 1, size * 2 - 2, size * 2 - 2), 6, 6)
    b = draw.prims_bounds(sym.prims, sym.pins).adjusted(-1, -1, 1, 1)
    s = min(size * 2 / b.width(), size * 2 / b.height()) * 0.9
    p.translate(size, size)
    p.scale(s, s)
    p.translate(-b.center().x(), -b.center().y())
    draw.draw_prims(p, sym.prims, QColor("#1b2733"), width=max(0.35, 1.6 / s))
    p.end()
    pm.setDevicePixelRatio(2)
    ic = QIcon(pm)
    _icon_cache[k] = ic
    return ic


def _rbn():
    from . import ribbon
    return ribbon


def make_completer(words, parent=None):
    """Case-insensitive 'contains' autocompletion."""
    c = QCompleter(sorted({w for w in words if w}), parent)
    c.setCaseSensitivity(Qt.CaseInsensitive)
    c.setFilterMode(Qt.MatchContains)
    c.setMaxVisibleItems(12)
    return c


def _tb(text, tip, slot, icon=None):
    b = QToolButton()
    b.setText(text)
    b.setToolTip(tip)
    if icon is not None:
        b.setIcon(icon)
    b.setAutoRaise(True)
    b.clicked.connect(slot)
    return b


# ============================================================================ symbol library
class _SymTree(QTreeWidget):
    def startDrag(self, actions):
        it = self.currentItem()
        key = it.data(0, Qt.UserRole) if it else None
        if not key:
            return
        md = QMimeData()
        md.setData(MIME_SYMBOL, QByteArray(key.encode()))
        dr = QDrag(self)
        dr.setMimeData(md)
        dr.setPixmap(symbol_icon(key, 32).pixmap(48, 48))
        dr.exec(Qt.CopyAction)


class SymbolLibrary(QWidget):
    def __init__(self, ctrl):
        super().__init__()
        self.ctrl = ctrl
        lay = QVBoxLayout(self)
        lay.setContentsMargins(4, 4, 4, 4)
        self.search = QLineEdit()
        self.search.setPlaceholderText("Search symbols… (e.g. breaker, bilge, relay)")
        self.search.setClearButtonEnabled(True)
        self.search.textChanged.connect(self.populate)
        lay.addWidget(self.search)
        self.tree = _SymTree()
        self.tree.setHeaderHidden(True)
        self.tree.setIconSize(QSize(34, 34))
        self.tree.setDragEnabled(True)
        self.tree.setIndentation(10)
        self.tree.itemClicked.connect(self._clicked)
        lay.addWidget(self.tree)
        hint = QLabel("Click a symbol, then click on the page to place it (stays active until Esc). "
                      "Or drag it onto the page.")
        hint.setWordWrap(True)
        hint.setStyleSheet("color:#8A94A3; font-size:11px;")
        lay.addWidget(hint)
        self.populate()

    def populate(self, text=""):
        self.tree.clear()
        found = {s.key for s in symbols.search(text)}
        for cat, syms in symbols.by_category().items():
            items = [s for s in syms if s.key in found]
            if not items:
                continue
            top = QTreeWidgetItem([f"{cat}  ({len(items)})"])
            top.setFlags(Qt.ItemIsEnabled)
            f = top.font(0)
            f.setBold(True)
            top.setFont(0, f)
            self.tree.addTopLevelItem(top)
            for s in items:
                label = f"{s.name}" + (f"   −{s.prefix}" if s.prefix else "")
                it = QTreeWidgetItem([label])
                it.setIcon(0, symbol_icon(s.key))
                it.setData(0, Qt.UserRole, s.key)
                it.setToolTip(0, f"{s.name}\nLetter code: {s.prefix or '—'}\nCategory: {s.category}")
                top.addChild(it)
            top.setExpanded(bool(text) or cat in ("Power distribution", "Control", "Marine power"))

    def _clicked(self, it, col):
        key = it.data(0, Qt.UserRole)
        if key:
            self.ctrl.arm_symbol(key)
        else:
            it.setExpanded(not it.isExpanded())


# ============================================================================ page navigator
class PageNavigator(QWidget):
    def __init__(self, ctrl):
        super().__init__()
        self.ctrl = ctrl
        lay = QVBoxLayout(self)
        lay.setContentsMargins(4, 4, 4, 4)
        bar = QHBoxLayout()
        st = self.style()
        bar.addWidget(_tb("New", "Add page (Ctrl+Shift+N)", ctrl.add_page, st.standardIcon(QStyle.SP_FileIcon)))
        bar.addWidget(_tb("Edit", "Page properties", lambda: ctrl.edit_page(), st.standardIcon(QStyle.SP_FileDialogDetailedView)))
        bar.addWidget(_tb("Up", "Move page up", lambda: ctrl.move_page(-1), st.standardIcon(QStyle.SP_ArrowUp)))
        bar.addWidget(_tb("Down", "Move page down", lambda: ctrl.move_page(1), st.standardIcon(QStyle.SP_ArrowDown)))
        bar.addWidget(_tb("Copy", "Duplicate page", ctrl.duplicate_page, st.standardIcon(QStyle.SP_FileDialogNewFolder)))
        bar.addWidget(_tb("Delete", "Delete page", ctrl.delete_page, st.standardIcon(QStyle.SP_TrashIcon)))
        bar.addStretch()
        lay.addLayout(bar)
        self.tree = QTreeWidget()
        self.filter = QComboBox()
        self.filter.addItems(["- Not activated -"])
        self.filter.activated.connect(lambda *_: self.refresh())
        lay.addWidget(QLabel("Filter:"))
        lay.addWidget(self.filter)
        self.tree.setHeaderLabels(["Page", "Title", "+Loc"])
        self.tree.header().setSectionResizeMode(1, QHeaderView.Stretch)
        self.tree.header().setStretchLastSection(False)
        self.tree.setColumnWidth(0, 92)
        self.tree.setColumnWidth(2, 45)
        self.tree.itemClicked.connect(self._clicked)
        self.tree.itemDoubleClicked.connect(lambda it, c: it.data(0, Qt.UserRole) and ctrl.edit_page())
        lay.addWidget(self.tree)

    def _clicked(self, it, c):
        pid = it.data(0, Qt.UserRole)
        rep = it.data(1, Qt.UserRole)
        if pid:
            self.ctrl.open_page(pid)
        elif rep == "__cables__":
            self.ctrl.show_cables()
        elif rep:
            self.ctrl.show_reports(rep)
        else:
            it.setExpanded(not it.isExpanded())

    def refresh(self):
        p = self.ctrl.project
        self.tree.blockSignals(True)
        self.tree.clear()
        groups = {}
        desc = p.settings.get("structure", {})
        grouped = any(pg.func for pg in p.pages)
        cur = self.filter.currentText()
        self.filter.blockSignals(True)
        self.filter.clear()
        funcs = sorted({pg.func for pg in p.pages if pg.func})
        self.filter.addItems(["- Not activated -"] + [f"={f}" for f in funcs])
        if self.filter.findText(cur) >= 0:
            self.filter.setCurrentText(cur)
        self.filter.blockSignals(False)
        flt = self.filter.currentText()
        for pg in p.pages:
            if flt.startswith("=") and pg.func != flt[1:]:
                continue
            parent = None
            if grouped:
                key = pg.func or ""
                if key not in groups:
                    label = (f"={key}" if key else "(no function)")
                    d = desc.get("=" + key, "")
                    g = QTreeWidgetItem([label + (f"  ({d})" if d else ""), "", ""])
                    g.setIcon(0, _rbn().icon("folder"))
                    f = g.font(0)
                    f.setBold(True)
                    g.setFont(0, f)
                    self.tree.addTopLevelItem(g)
                    g.setFirstColumnSpanned(True)
                    g.setExpanded(True)
                    groups[key] = g
                parent = groups[key]
            it = QTreeWidgetItem([p.page_label(pg.id), pg.title, pg.loc])
            it.setIcon(0, _rbn().icon("schem_page"))
            it.setData(0, Qt.UserRole, pg.id)
            it.setToolTip(1, f"{p.page_name(pg.id)}  {pg.title}")
            if parent is not None:
                parent.addChild(it)
            else:
                self.tree.addTopLevelItem(it)
            if pg.id == self.ctrl.page_id:
                self.tree.setCurrentItem(it)
                f = it.font(1)
                f.setBold(True)
                it.setFont(1, f)
        # generated report "pages" (like EPLAN: cable schedule, list of articles …)
        from .. import reports as _rep
        r = QTreeWidgetItem(["Reports", "", ""])
        r.setIcon(0, _rbn().icon("folder"))
        f = r.font(0)
        f.setBold(True)
        r.setFont(0, f)
        self.tree.addTopLevelItem(r)
        r.setFirstColumnSpanned(True)
        cs = QTreeWidgetItem(["", "Cable schedule (editor)", ""])
        cs.setIcon(0, _rbn().icon("report_page"))
        cs.setData(1, Qt.UserRole, "__cables__")
        r.addChild(cs)
        for name in _rep.REPORTS:
            ri = QTreeWidgetItem(["", name, ""])
            ri.setIcon(0, _rbn().icon("report_page"))
            ri.setData(1, Qt.UserRole, name)
            r.addChild(ri)
        self.tree.blockSignals(False)


# ============================================================================ device navigator
class _DevTree(QTreeWidget):
    def startDrag(self, actions):
        it = self.currentItem()
        did = it.data(0, Qt.UserRole) if it else None
        if not did or not it.data(1, Qt.UserRole):
            return
        md = QMimeData()
        md.setData(MIME_DEVICE, QByteArray(did.encode()))
        dr = QDrag(self)
        dr.setMimeData(md)
        dr.setPixmap(it.icon(0).pixmap(40, 40))
        dr.exec(Qt.CopyAction)


class DeviceNavigator(QWidget):
    def __init__(self, ctrl):
        super().__init__()
        self.ctrl = ctrl
        lay = QVBoxLayout(self)
        lay.setContentsMargins(4, 4, 4, 4)
        bar = QHBoxLayout()
        st = self.style()
        bar.addWidget(_tb("New", "New device (pre-planning) from a part or symbol — it is created unplaced",
                          ctrl.new_device_dialog, st.standardIcon(QStyle.SP_FileIcon)))
        bar.addWidget(_tb("Import", "Import a device list (Excel / CSV: Tag, Part number, Description, "
                                    "Function, Location) as unplaced devices", ctrl.import_device_list,
                          st.standardIcon(QStyle.SP_DialogOpenButton)))
        bar.addWidget(_tb("Place", "Place the selected unplaced function on the current page", self._place,
                          st.standardIcon(QStyle.SP_ArrowRight)))
        bar.addWidget(_tb("Props", "Device properties", self._props, st.standardIcon(QStyle.SP_FileDialogDetailedView)))
        bar.addWidget(_tb("Delete", "Delete the selected unplaced function(s)", self._delete,
                          st.standardIcon(QStyle.SP_TrashIcon)))
        bar.addStretch()
        lay.addLayout(bar)
        self.filter = QLineEdit()
        self.filter.setPlaceholderText("Filter devices by tag, description or part no.")
        self.filter.setClearButtonEnabled(True)
        self.filter.textChanged.connect(self.refresh)
        lay.addWidget(self.filter)
        self.tree = _DevTree()
        self.tree.setHeaderLabels(["Device", "Description", "Page"])
        self.tree.header().setSectionResizeMode(1, QHeaderView.Stretch)
        self.tree.header().setStretchLastSection(False)
        self.tree.setColumnWidth(0, 165)
        self.tree.setColumnWidth(2, 60)
        self.tree.setDragEnabled(True)
        self.tree.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.tree.itemDoubleClicked.connect(self._go)
        lay.addWidget(self.tree)
        hint = QLabel("Unplaced functions (orange) can be dragged onto the page.")
        hint.setStyleSheet("color:#8A94A3; font-size:11px;")
        lay.addWidget(hint)

    def _cur(self):
        it = self.tree.currentItem()
        return (it.data(0, Qt.UserRole), it.data(1, Qt.UserRole)) if it else (None, None)

    def _go(self, it, col):
        did, unplaced = it.data(0, Qt.UserRole), it.data(1, Qt.UserRole)
        if not did:
            return
        if unplaced:
            self.ctrl.arm_existing(did)
        else:
            self.ctrl.goto_device(did)

    def _place(self):
        did, un = self._cur()
        if did and un:
            self.ctrl.arm_existing(did)

    def _props(self):
        did, _ = self._cur()
        d = self.ctrl.project.device(did) if did else None
        if d:
            self.ctrl.device_dialog(d)

    def _delete(self):
        ids = [it.data(0, Qt.UserRole) for it in self.tree.selectedItems()
               if it.data(0, Qt.UserRole) and it.data(1, Qt.UserRole)]
        if ids:
            self.ctrl.delete_devices(ids)

    def refresh(self):
        p = self.ctrl.project
        flt = self.filter.text().lower().strip()
        self.tree.clear()
        groups = {}
        names = {"A": "A — Assemblies / PLC", "B": "B — Sensors", "E": "E — Lighting / heating",
                 "F": "F — Protection", "G": "G — Sources / batteries", "K": "K — Relays / contactors",
                 "M": "M — Motors / pumps", "P": "P — Indication / meters", "Q": "Q — Switching power",
                 "R": "R — Resistors / diodes", "S": "S — Manual control", "T": "T — Transformers / PSU",
                 "U": "U — Converters", "X": "X — Terminals / connectors"}
        n_un = 0
        for d in sorted(p.devices, key=lambda d: (_natural(p.full_tag(d)), not d.page)):
            if d.sym.role == "link":
                continue
            ft = p.full_tag(d)
            label = ft + (f":{d.props.get('Terminal', '')}" if d.sym.role == "terminal" else "")
            if d.sym.role == "aux":
                label += "  (" + "-".join(d.conn[:2]) + ")"
            if d.sym.role == "channel":
                label += "  " + d.props.get("Address", "")
            if flt and flt not in (label + d.description + d.part_no + d.sym.name).lower():
                continue
            pre = d.sym.prefix or "?"
            if pre not in groups:
                g = QTreeWidgetItem([names.get(pre, pre)])
                f = g.font(0)
                f.setBold(True)
                g.setFont(0, f)
                g.setFirstColumnSpanned(True)
                self.tree.addTopLevelItem(g)
                groups[pre] = g
            it = QTreeWidgetItem([label, d.description or d.sym.name, "/" + p.location(d) if d.page else "unplaced"])
            it.setData(0, Qt.UserRole, d.id)
            it.setData(1, Qt.UserRole, not d.page)
            it.setIcon(0, symbol_icon(d.symbol, 20))
            if not d.page:
                n_un += 1
                for c in range(3):
                    it.setForeground(c, QColor("#C26A00"))
                it.setToolTip(0, "Unplaced — drag onto the page or double-click to place")
            elif d.sym.role in ("aux", "channel", "terminal"):
                it.setForeground(0, QColor("#556"))
            if d.part_no:
                it.setToolTip(1, f"{d.manufacturer} {d.part_no}")
            groups[pre].addChild(it)
        self.tree.sortItems(0, Qt.AscendingOrder)
        self.tree.expandAll()
        self.ctrl.on_unplaced_count(n_un)


# ============================================================================ macros
class _MacroList(QTreeWidget):
    def startDrag(self, actions):
        it = self.currentItem()
        path = it.data(0, Qt.UserRole) if it else None
        if not path:
            return
        md = QMimeData()
        md.setData(MIME_MACRO, QByteArray(path.encode()))
        dr = QDrag(self)
        dr.setMimeData(md)
        dr.exec(Qt.CopyAction)


class MacroPanel(QWidget):
    def __init__(self, ctrl):
        super().__init__()
        self.ctrl = ctrl
        lay = QVBoxLayout(self)
        lay.setContentsMargins(4, 4, 4, 4)
        bar = QHBoxLayout()
        st = self.style()
        bar.addWidget(_tb("Save", "Save the current selection as a macro (Ctrl+M)", ctrl.save_macro,
                          st.standardIcon(QStyle.SP_DialogSaveButton)))
        bar.addWidget(_tb("Page", "New page from the selected macro (page template)", self._new_page,
                          st.standardIcon(QStyle.SP_FileIcon)))
        bar.addWidget(_tb("Delete", "Delete macro", self._delete, st.standardIcon(QStyle.SP_TrashIcon)))
        bar.addWidget(_tb("Folder", "Open macro folder", ctrl.open_macro_folder,
                          st.standardIcon(QStyle.SP_DirOpenIcon)))
        bar.addStretch()
        lay.addLayout(bar)
        self.tree = _MacroList()
        self.tree.setHeaderHidden(True)
        self.tree.setDragEnabled(True)
        self.tree.itemClicked.connect(self._clicked)
        lay.addWidget(self.tree)
        hint = QLabel("Click a macro, then click on the page. Devices get new tags automatically; "
                      "contacts follow their coils.")
        hint.setWordWrap(True)
        hint.setStyleSheet("color:#8A94A3; font-size:11px;")
        lay.addWidget(hint)

    def refresh(self):
        from .. import macros
        self.tree.clear()
        cats = {}
        for m in macros.list_macros():
            c = m.get("category") or "General"
            if c not in cats:
                ci = QTreeWidgetItem([c])
                f = ci.font(0)
                f.setBold(True)
                ci.setFont(0, f)
                self.tree.addTopLevelItem(ci)
                cats[c] = ci
            n = len(m["data"].get("devices", []))
            it = QTreeWidgetItem([f"{m['name']}   ({n} symbols)"])
            it.setData(0, Qt.UserRole, m["path"])
            it.setToolTip(0, m.get("description", ""))
            cats[c].addChild(it)
        self.tree.expandAll()

    def _clicked(self, it, col):
        path = it.data(0, Qt.UserRole)
        if path:
            self.ctrl.arm_macro_path(path)

    def _sel(self):
        it = self.tree.currentItem()
        return it.data(0, Qt.UserRole) if it else None

    def _delete(self):
        from .. import macros
        path = self._sel()
        if path and QMessageBox.question(self, "Delete macro", "Delete the selected macro?") == QMessageBox.Yes:
            macros.delete_macro(path)
            self.refresh()

    def _new_page(self):
        path = self._sel()
        if path:
            self.ctrl.new_page_from_macro(path)


# ============================================================================ properties
class PropertiesPanel(QScrollArea):
    def __init__(self, ctrl):
        super().__init__()
        self.ctrl = ctrl
        self.setWidgetResizable(True)
        self.setFrameShape(QFrame.NoFrame)
        self._sel = []
        self._building = False
        self.show_selection([])

    def _new_body(self):
        w = QWidget()
        lay = QVBoxLayout(w)
        lay.setContentsMargins(8, 8, 8, 8)
        lay.setSizeConstraint(QVBoxLayout.SetMinimumSize)
        self.setWidget(w)
        return lay

    def show_selection(self, objs):
        self._sel = objs
        self._building = True
        lay = self._new_body()
        if not objs:
            lbl = QLabel("<b>Nothing selected</b><br><br>Select a device, wire or text on the page to edit it here."
                         "<br><br><b>Tips</b><ul style='margin-left:-20px'>"
                         "<li>Click a pin to start drawing a wire</li>"
                         "<li>R rotates, Del deletes, Ctrl+D duplicates</li>"
                         "<li>Select several wires to set cable / CSA / colour at once</li>"
                         "<li>Mouse wheel zooms, middle button pans</li></ul>")
            lbl.setWordWrap(True)
            lbl.setStyleSheet("color:#8A94A3;")
            lay.addWidget(lbl)
            lay.addStretch()
        else:
            kinds = {o[0] for o in objs}
            if kinds == {"device"} and len(objs) == 1:
                self._device_form(lay, objs[0][1])
            elif kinds == {"wire"}:
                self._wire_form(lay, [o[1] for o in objs])
            elif kinds == {"text"} and len(objs) == 1:
                self._text_form(lay, objs[0][1])
            elif kinds == {"image"} and len(objs) == 1:
                self._image_form(lay, objs[0][1])
            else:
                lay.addWidget(QLabel(f"<b>{len(objs)} objects selected</b><br>Select a single device or only wires "
                                     f"to edit properties."))
                lay.addStretch()
        self._building = False

    # ------------------------------------------------------------ device
    def _device_form(self, lay, d):
        p = self.ctrl.project
        sym = d.sym
        head = QHBoxLayout()
        ic = QLabel()
        ic.setPixmap(symbol_icon(d.symbol, 28).pixmap(44, 44))
        head.addWidget(ic)
        head.addWidget(QLabel(f"<b style='font-size:14px'>{p.full_tag(d) or sym.name}</b><br>"
                              f"<span style='color:#8A94A3'>{sym.name} · /{p.location(d)}</span>"))
        head.addStretch()
        b = QPushButton("Device…")
        b.setToolTip("Open the full device properties dialog (parts, functions, connection points, display)")
        b.clicked.connect(lambda: self.ctrl.device_dialog(d))
        head.addWidget(b)
        if d.symbol == "custom_box":
            b2 = QPushButton("Edit pins…")
            b2.setToolTip("Change the named connection points / groups of this custom device")
            b2.clicked.connect(lambda: self.ctrl.edit_box(d))
            head.addWidget(b2)
        lay.addLayout(head)
        form = QFormLayout()
        form.setLabelAlignment(Qt.AlignRight)
        pg = p.page(d.page)

        def commit(field):
            return lambda *a: (not self._building) and self.ctrl.edit_device(d, field, self._val(field))

        self.w = {}
        if sym.role != "link":
            tag = QComboBox()
            tag.setEditable(True)
            if sym.role == "aux":
                tag.addItems(engine.main_tags_with_contacts(p))
                tag.setToolTip("Contacts take the tag of their coil — pick the coil here")
            elif sym.role == "terminal":
                tag.addItems(sorted({x.tag for x in p.devices if x.sym.role == "terminal"}, key=_natural))
            elif sym.role == "channel":
                tag.addItems(sorted({x.tag for x in p.devices if x.symbol == "plc_module" or x.sym.role == "channel"},
                                    key=_natural))
            tag.setCurrentText(d.tag)
            tag.setCompleter(make_completer([x.tag for x in p.devices], tag))
            tag.lineEdit().editingFinished.connect(commit("tag"))
            tag.activated.connect(commit("tag"))
            self.w["tag"] = tag
            row = QHBoxLayout()
            row.addWidget(tag, 1)
            if sym.role == "main":
                b = QToolButton()
                b.setText("Auto")
                b.setToolTip("Assign next free tag")
                b.clicked.connect(lambda: self.ctrl.edit_device(d, "tag", engine.next_tag(p, sym.prefix, d.page, d.id)))
                row.addWidget(b)
            form.addRow("Tag (−)", row)
            for f, lbl, ph in (("func", "Function (=)", pg.func if pg else ""), ("loc", "Location (+)", pg.loc if pg else "")):
                e = QLineEdit(getattr(d, f))
                e.setPlaceholderText(f"from page: {ph}" if ph else "")
                e.editingFinished.connect(commit(f))
                self.w[f] = e
                form.addRow(lbl, e)
        if sym.role in ("main", "terminal", "channel"):
            e = QLineEdit(d.description.replace("\n", " | "))
            e.setToolTip("Function text. Use  |  for a new line, e.g.  MOTHERBOARD | FAN COIL UNIT")
            e.setCompleter(make_completer([x.description for x in p.devices], e))
            e.editingFinished.connect(lambda: (not self._building) and self.ctrl.edit_device(
                d, "description", "\n".join(s.strip() for s in e.text().split("|"))))
            self.w["description"] = e
            form.addRow("Description", e)
        if sym.bom:
            row = QHBoxLayout()
            e = QLineEdit(d.part_no)
            e.setCompleter(make_completer(self.ctrl.parts.all_part_numbers(), e))
            e.setPlaceholderText("type to search the parts database")
            e.editingFinished.connect(commit("part_no"))
            self.w["part_no"] = e
            row.addWidget(e, 1)
            b = QToolButton()
            b.setText("…")
            b.setToolTip("Pick from parts database")
            b.clicked.connect(lambda: self.ctrl.pick_part(d))
            row.addWidget(b)
            form.addRow("Part number", row)
            e = QLineEdit(d.manufacturer)
            e.editingFinished.connect(commit("manufacturer"))
            self.w["manufacturer"] = e
            form.addRow("Manufacturer", e)
        if sym.role not in ("link", "terminal", "channel") and sym.pins and d.symbol != "custom_box":
            e = QLineEdit(", ".join(p.pin_label(d, pid) for pid, *_ in sym.pins))
            e.setToolTip("Connection point designations, in pin order")
            e.editingFinished.connect(commit("conn"))
            self.w["conn"] = e
            form.addRow("Connection pts", e)
        rot = QComboBox()
        rot.addItems(["0°", "90°", "180°", "270°"])
        rot.setCurrentIndex(d.rot // 90)
        rot.currentIndexChanged.connect(lambda i: (not self._building) and self.ctrl.edit_device(d, "rot", i * 90))
        form.addRow("Rotation", rot)
        lay.addLayout(form)
        if d.extra_parts:
            lay.addWidget(QLabel(f"<span style='color:#8A94A3'>+ {len(d.extra_parts)} additional part(s) — "
                                 f"see Device…</span>"))
        if sym.role == "link":
            pe = QComboBox()
            pe.setEditable(True)
            pe.addItems(sorted({x.props.get("Potential", "") for x in p.devices if x.sym.role == "link"}))
            pe.setCurrentText(d.props.get("Potential", ""))
            pe.activated.connect(lambda *_: self.ctrl.edit_device(d, "props", {**d.props, "Potential": pe.currentText()}))
            pe.lineEdit().editingFinished.connect(
                lambda: self.ctrl.edit_device(d, "props", {**d.props, "Potential": pe.currentText()}))
            form.addRow("Potential", pe)
        # technical properties
        lay.addWidget(QLabel("<b>Properties</b>"))
        t = QTableWidget(0, 2)
        t.setHorizontalHeaderLabels(["Property", "Value"])
        t.horizontalHeader().setSectionResizeMode(1, QHeaderView.Stretch)
        t.verticalHeader().hide()
        for k, v in d.props.items():
            if k.startswith("_"):
                continue
            r = t.rowCount()
            t.insertRow(r)
            t.setItem(r, 0, QTableWidgetItem(k))
            t.setItem(r, 1, QTableWidgetItem(str(v)))
        t.setMinimumHeight(110)
        t.setMaximumHeight(170)
        t.itemChanged.connect(lambda *_: (not self._building) and self.ctrl.edit_device(d, "props", self._props(t)))
        self.w["props"] = t
        lay.addWidget(t)
        row = QHBoxLayout()
        b = QPushButton("+ Property")
        b.clicked.connect(lambda: (t.insertRow(t.rowCount()), t.setItem(t.rowCount() - 1, 0, QTableWidgetItem("New")),
                                   t.setItem(t.rowCount() - 1, 1, QTableWidgetItem(""))))
        row.addWidget(b)
        b = QPushButton("− Remove")
        b.clicked.connect(lambda: (t.removeRow(t.currentRow()) if t.currentRow() >= 0 else None,
                                   self.ctrl.edit_device(d, "props", self._props(t))))
        row.addWidget(b)
        row.addStretch()
        lay.addLayout(row)
        lay.addStretch()

    def _props(self, t):
        out = {k: v for k, v in self._sel[0][1].props.items() if k.startswith("_")} if self._sel else {}
        for r in range(t.rowCount()):
            k = t.item(r, 0)
            v = t.item(r, 1)
            if k and k.text().strip():
                out[k.text().strip()] = v.text() if v else ""
        return out

    def _val(self, field):
        w = self.w[field]
        if isinstance(w, QComboBox):
            return w.currentText()
        if isinstance(w, QLineEdit):
            return w.text()
        return None

    # ------------------------------------------------------------ wires
    def _wire_form(self, lay, wires):
        p = self.ctrl.project
        nl = engine.Netlist(p)
        one = wires[0]
        if len(wires) == 1:
            net = nl.net_of_wire(one.id)
            ends = []
            for e in (one.a, one.b):
                dv = p.device(e["dev"]) if "dev" in e else None
                ends.append(p.endpoint_name(dv, e["pin"]) if dv else "junction / free end")
            lay.addWidget(QLabel(f"<b style='font-size:14px'>Wire {net['name'] if net else ''}</b><br>"
                                 f"<span style='color:#8A94A3'>{ends[0]}  →  {ends[1]}</span>"))
        else:
            lay.addWidget(QLabel(f"<b style='font-size:14px'>{len(wires)} wires selected</b><br>"
                                 f"<span style='color:#8A94A3'>Changes apply to all selected wires</span>"))
        form = QFormLayout()

        def common(attr):
            vals = {getattr(w, attr) for w in wires}
            return vals.pop() if len(vals) == 1 else ""

        def commit(attr, widget):
            def f(*a):
                if self._building:
                    return
                v = widget.currentText() if isinstance(widget, QComboBox) else widget.text()
                if v == "<New cable…>":
                    self.ctrl.new_cable_for_wires(wires)
                    return
                self.ctrl.edit_wires(wires, attr, v)
            return f

        if len(wires) == 1:
            e = QLineEdit(one.number)
            e.setPlaceholderText("auto")
            e.setToolTip("Manual wire number — overrides automatic numbering for the whole potential")
            e.editingFinished.connect(commit("number", e))
            form.addRow("Wire number", e)
        csa = QComboBox()
        csa.setEditable(True)
        csa.addItems([""] + CSA_LIST)
        csa.setCurrentText(common("csa"))
        csa.lineEdit().setPlaceholderText(f"default {p.settings.get('default_csa', '')}")
        csa.activated.connect(commit("csa", csa))
        csa.lineEdit().editingFinished.connect(commit("csa", csa))
        form.addRow("CSA mm²", csa)
        col = QComboBox()
        col.setEditable(True)
        col.addItems(COLOURS)
        col.setCurrentText(common("colour"))
        col.activated.connect(commit("colour", col))
        col.lineEdit().editingFinished.connect(commit("colour", col))
        form.addRow("Colour", col)
        cab = QComboBox()
        cab.addItems([""] + [c["tag"] for c in sorted(p.cables, key=lambda c: _natural(c["tag"]))] + ["<New cable…>"])
        cab.setCurrentText(common("cable"))
        cab.activated.connect(commit("cable", cab))
        form.addRow("Cable", cab)
        core = QLineEdit(common("core"))
        core.setPlaceholderText("1, 2, BN, BU…")
        core.editingFinished.connect(commit("core", core))
        form.addRow("Core", core)
        lay.addLayout(form)
        if len(wires) > 1:
            b = QPushButton("Number cores 1, 2, 3… in selection order")
            b.clicked.connect(lambda: self.ctrl.auto_cores(wires))
            lay.addWidget(b)
        if len(wires) == 1 and one.pts:
            b = QPushButton("Straighten (remove bend points)")
            b.clicked.connect(lambda: self.ctrl.edit_wires(wires, "pts", []))
            lay.addWidget(b)
        lay.addStretch()

    # ------------------------------------------------------------ text
    def _text_form(self, lay, t):
        lay.addWidget(QLabel("<b style='font-size:14px'>Text</b>"))
        e = QPlainTextEdit(t.text)
        e.setMaximumHeight(100)
        lay.addWidget(e)
        sz = QDoubleSpinBox()
        sz.setRange(1.5, 30)
        sz.setSingleStep(0.5)
        sz.setValue(t.size)
        sz.setSuffix(" mm")
        form = QFormLayout()
        form.addRow("Height", sz)
        from PySide6.QtWidgets import QCheckBox
        bold = QCheckBox("Bold")
        bold.setChecked(bool(t.bold))
        und = QCheckBox("Underline")
        und.setChecked(bool(t.underline))
        row = QHBoxLayout()
        row.addWidget(bold)
        row.addWidget(und)
        form.addRow("Style", row)
        col = QComboBox()
        for name, val in (("Black", ""), ("Blue (headings)", "#1565C0"), ("Navy", "#0B2545"), ("Red", "#D32F2F"),
                          ("Green", "#2E7D32"), ("Grey", "#757575")):
            col.addItem(name, val)
        i = col.findData(t.colour or "")
        col.setCurrentIndex(max(0, i))
        form.addRow("Colour", col)
        lay.addLayout(form)
        b = QPushButton("Apply")
        b.clicked.connect(lambda: self.ctrl.edit_text_obj(t, e.toPlainText(), sz.value(), bold=bold.isChecked(),
                                                          underline=und.isChecked(), colour=col.currentData() or ""))
        lay.addWidget(b)
        lay.addStretch()

    def _image_form(self, lay, img):
        lay.addWidget(QLabel("<b style='font-size:14px'>Picture</b>"))
        w = QDoubleSpinBox()
        w.setRange(5, 400)
        w.setSingleStep(5)
        w.setSuffix(" mm")
        w.setValue(img.w)
        form = QFormLayout()
        form.addRow("Width", w)
        lay.addLayout(form)
        b = QPushButton("Apply")
        b.clicked.connect(lambda: self.ctrl.edit_image(img, w.value()))
        lay.addWidget(b)
        lay.addWidget(QLabel("<span style='color:#8A94A3'>Drag the picture to move it. Height follows the "
                             "aspect ratio.</span>"))
        lay.addStretch()


# ============================================================================ project check
class ChecksPanel(QWidget):
    def __init__(self, ctrl):
        super().__init__()
        self.ctrl = ctrl
        lay = QVBoxLayout(self)
        lay.setContentsMargins(4, 4, 4, 4)
        bar = QHBoxLayout()
        self.summary = QLabel()
        bar.addWidget(self.summary)
        bar.addStretch()
        self.show_info = QComboBox()
        self.show_info.addItems(["Errors & warnings", "All messages"])
        self.show_info.currentIndexChanged.connect(self.refresh)
        bar.addWidget(self.show_info)
        b = QPushButton("Re-check")
        b.clicked.connect(self.refresh)
        bar.addWidget(b)
        lay.addLayout(bar)
        self.tree = QTreeWidget()
        self.tree.setHeaderLabels(["", "Message"])
        self.tree.setRootIsDecorated(False)
        self.tree.setColumnWidth(0, 28)
        self.tree.itemDoubleClicked.connect(self._go)
        self.tree.itemClicked.connect(self._go)
        lay.addWidget(self.tree)

    def _go(self, it, col):
        did, pid = it.data(0, Qt.UserRole), it.data(1, Qt.UserRole)
        if did:
            self.ctrl.goto_device(did)
        elif pid:
            self.ctrl.open_page(pid)

    def refresh(self):
        res = engine.run_checks(self.ctrl.project)
        st = self.style()
        icons = {"error": st.standardIcon(QStyle.SP_MessageBoxCritical),
                 "warning": st.standardIcon(QStyle.SP_MessageBoxWarning),
                 "info": st.standardIcon(QStyle.SP_MessageBoxInformation)}
        self.tree.clear()
        n = {"error": 0, "warning": 0, "info": 0}
        for sev, msg, did, pid in res:
            n[sev] += 1
            if sev == "info" and self.show_info.currentIndex() == 0:
                continue
            it = QTreeWidgetItem(["", msg])
            it.setIcon(0, icons[sev])
            it.setData(0, Qt.UserRole, did)
            it.setData(1, Qt.UserRole, pid)
            self.tree.addTopLevelItem(it)
        self.summary.setText(f"<b style='color:#C0392B'>{n['error']} errors</b> · "
                             f"<b style='color:#B7791F'>{n['warning']} warnings</b> · {n['info']} notes")
        self.ctrl.on_checks(n)
''')

# ====================================================================================================
# MODULE secad.ui.parts_manager
# ====================================================================================================
_SOURCES['secad.ui.parts_manager'] = (False, r'''"""Parts management — EPLAN-style: product-group tree, part list, tabbed part editor,
function templates, accessories, import (CSV / Excel / EPLAN XML / EDZ) and export."""
from PySide6.QtCore import Qt
from PySide6.QtGui import QColor
from PySide6.QtWidgets import (QDialog, QVBoxLayout, QHBoxLayout, QSplitter, QTreeWidget, QTreeWidgetItem,
                               QTableWidget, QTableWidgetItem, QLineEdit, QPushButton, QLabel, QTabWidget, QWidget,
                               QFormLayout, QComboBox, QPlainTextEdit, QHeaderView, QAbstractItemView, QFileDialog,
                               QMessageBox, QCheckBox, QListWidget, QListWidgetItem)

from .. import partsdb, symbols
from ..partsdb import FIELDS, KEYS, LIST_COLS, PRODUCT_GROUPS, TOP_GROUPS, parse_template
from .panels import symbol_icon, make_completer

LABEL = {k: l for k, l, _ in FIELDS}
TEMPLATE_HELP = ("One function per line:  symbol | connection points\n"
                 "e.g.  coil | A1,A2     contact_no | 13,14     contactor_main3 | 1,2,3,4,5,6\n"
                 "PLC channels may carry an address:  plc_di | %I0.0")


class PartsManager(QDialog):
    def __init__(self, ctrl, parent=None, pick_prefix=None, pick_group=None):
        super().__init__(parent)
        self.ctrl = ctrl
        self.db = ctrl.parts
        self.pick = pick_prefix is not None or pick_group is not None
        self.chosen = None
        self.cur = None
        self._loading = False
        self.setWindowTitle("Select part" if self.pick else "Parts management")
        self.resize(1350, 780)
        lay = QVBoxLayout(self)

        top = QHBoxLayout()
        self.search = QLineEdit()
        self.search.setPlaceholderText("Search part no., type, manufacturer, designation, technical data… "
                                       "(several words = AND)")
        self.search.setClearButtonEnabled(True)
        self.search.textChanged.connect(self.load)
        top.addWidget(self.search, 1)
        self.only = QCheckBox(f"Only identifying letter '{pick_prefix}'" if pick_prefix else "")
        self.only.setVisible(bool(pick_prefix))
        self.only.setChecked(bool(pick_prefix))
        self.only.toggled.connect(self.load)
        self.prefix = pick_prefix or ""
        self.pick_group = pick_group or ""
        top.addWidget(self.only)
        lay.addLayout(top)

        split = QSplitter(Qt.Horizontal)
        self.tree = QTreeWidget()
        self.tree.setHeaderLabels(["Product groups"])
        self.tree.itemSelectionChanged.connect(self.load)
        split.addWidget(self.tree)

        mid = QSplitter(Qt.Vertical)
        self.table = QTableWidget(0, len(LIST_COLS))
        self.table.setHorizontalHeaderLabels([LABEL[k] for k in LIST_COLS])
        self.table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.table.setAlternatingRowColors(True)
        self.table.verticalHeader().hide()
        self.table.setSortingEnabled(True)
        self.table.itemSelectionChanged.connect(self._show_current)
        self.table.itemDoubleClicked.connect(lambda *_: self._choose() if self.pick else None)
        mid.addWidget(self.table)

        # ---------------- editor
        ed = QWidget()
        el = QVBoxLayout(ed)
        el.setContentsMargins(0, 0, 0, 0)
        self.title = QLabel("<b>Select a part</b>")
        el.addWidget(self.title)
        self.etabs = QTabWidget()
        self.w = {}
        tabs = {}
        for k, lbl, tab in FIELDS:
            if tab in ("Function template", "Accessories"):
                continue
            if tab not in tabs:
                page = QWidget()
                tabs[tab] = QFormLayout(page)
                self.etabs.addTab(page, tab)
            if k == "top_group":
                e = QComboBox()
                e.setEditable(True)
                e.addItems(TOP_GROUPS)
            elif k == "product_group":
                e = QComboBox()
                e.setEditable(True)
                e.addItems([""] + PRODUCT_GROUPS)
                e.currentTextChanged.connect(self._group_changed)
            elif k == "unit":
                e = QComboBox()
                e.setEditable(True)
                e.addItems(["pcs", "m", "set", "kg"])
            else:
                e = QLineEdit()
            self.w[k] = e
            tabs[tab].addRow(lbl, e)
        # function template tab
        ft = QWidget()
        fl = QHBoxLayout(ft)
        left = QVBoxLayout()
        left.addWidget(QLabel(TEMPLATE_HELP))
        self.tpl = QPlainTextEdit()
        self.tpl.textChanged.connect(self._preview_template)
        left.addWidget(self.tpl)
        fl.addLayout(left, 3)
        right = QVBoxLayout()
        right.addWidget(QLabel("Preview / insert symbol:"))
        self.tpl_prev = QListWidget()
        right.addWidget(self.tpl_prev)
        self.sym_combo = QComboBox()
        for s in symbols.LIB.values():
            self.sym_combo.addItem(symbol_icon(s.key, 16), f"{s.name}  [{s.key}]", s.key)
        right.addWidget(self.sym_combo)
        b = QPushButton("Add function line")
        b.clicked.connect(lambda: self.tpl.appendPlainText(
            f"{self.sym_combo.currentData()} | " + ",".join(p[3] for p in symbols.get(self.sym_combo.currentData()).pins)))
        right.addWidget(b)
        b = QPushButton("Default for product group")
        b.clicked.connect(lambda: self.tpl.setPlainText(partsdb.default_template(
            self.w["product_group"].currentText(), self.w["description"].text().lower())))
        right.addWidget(b)
        fl.addLayout(right, 2)
        self.etabs.addTab(ft, "Function template")
        # accessories
        at = QWidget()
        al = QVBoxLayout(at)
        al.addWidget(QLabel("Accessory part numbers (comma separated). They can be added to a device with one "
                            "click in Device properties → Parts."))
        self.acc = QLineEdit()
        self.acc.setCompleter(make_completer(self.db.all_part_numbers(), self.acc))
        al.addWidget(self.acc)
        al.addStretch()
        self.etabs.addTab(at, "Accessories")
        el.addWidget(self.etabs)
        row = QHBoxLayout()
        self.save_btn = QPushButton("Save part")
        self.save_btn.clicked.connect(self.save_current)
        row.addWidget(self.save_btn)
        row.addStretch()
        el.addLayout(row)
        mid.addWidget(ed)
        mid.setSizes([380, 380])
        split.addWidget(mid)
        split.setSizes([260, 1090])
        lay.addWidget(split)

        bar = QHBoxLayout()
        for t, fn in (("New part", self._new), ("Copy part", self._copy), ("Delete", self._delete),
                      ("Import… (CSV / Excel / EPLAN XML / EDZ)", self._import), ("Export…", self._export)):
            b = QPushButton(t)
            b.clicked.connect(fn)
            bar.addWidget(b)
        if not self.pick:
            b = QPushButton("Insert device on schematic")
            b.setToolTip("Place this part as a device: all functions of its function template are placed one "
                         "after another")
            b.clicked.connect(self._insert_device)
            bar.addWidget(b)
        bar.addStretch()
        self.count_lbl = QLabel()
        bar.addWidget(self.count_lbl)
        if self.pick:
            b = QPushButton("Select")
            b.setDefault(True)
            b.clicked.connect(self._choose)
            bar.addWidget(b)
        b = QPushButton("Cancel" if self.pick else "Close")
        b.clicked.connect(self.reject)
        bar.addWidget(b)
        lay.addLayout(bar)
        self.build_tree()
        self.load()

    # ------------------------------------------------------------------ tree / list
    def build_tree(self):
        self.tree.blockSignals(True)
        self.tree.clear()
        allit = QTreeWidgetItem([f"All parts ({self.db.count()})"])
        allit.setData(0, Qt.UserRole, ("", "", ""))
        self.tree.addTopLevelItem(allit)
        for top, groups in sorted(self.db.tree().items()):
            ti = QTreeWidgetItem([top])
            ti.setData(0, Qt.UserRole, (top, "", ""))
            f = ti.font(0)
            f.setBold(True)
            ti.setFont(0, f)
            self.tree.addTopLevelItem(ti)
            for g, mans in sorted(groups.items()):
                gi = QTreeWidgetItem([f"{g}  ({sum(mans.values())})"])
                gi.setData(0, Qt.UserRole, (top, g, ""))
                ti.addChild(gi)
                for m, n in sorted(mans.items()):
                    mi = QTreeWidgetItem([f"{m}  ({n})"])
                    mi.setData(0, Qt.UserRole, (top, g, m))
                    gi.addChild(mi)
            ti.setExpanded(True)
        self.tree.setCurrentItem(allit)
        if self.pick_group:
            for i in range(self.tree.topLevelItemCount()):
                ti = self.tree.topLevelItem(i)
                for j in range(ti.childCount()):
                    if ti.child(j).data(0, Qt.UserRole)[1] == self.pick_group:
                        self.tree.setCurrentItem(ti.child(j))
        self.tree.blockSignals(False)

    def load(self, *a):
        it = self.tree.currentItem()
        top, grp, man = it.data(0, Qt.UserRole) if it else ("", "", "")
        pre = self.prefix if (self.pick and self.only.isChecked()) else ""
        rows = self.db.search(self.search.text(), pre, grp, man, top)
        self.table.setSortingEnabled(False)
        self.table.setRowCount(0)
        for r in rows:
            i = self.table.rowCount()
            self.table.insertRow(i)
            for j, k in enumerate(LIST_COLS):
                x = QTableWidgetItem(r.get(k) or "")
                if j == 0:
                    x.setData(Qt.UserRole, r["part_no"])
                    if "verify" in (r.get("notes") or "").lower():
                        x.setToolTip("Starter catalogue entry — verify order data")
                self.table.setItem(i, j, x)
        self.table.setSortingEnabled(True)
        self.table.resizeColumnsToContents()
        for j in range(len(LIST_COLS)):
            self.table.setColumnWidth(j, min(self.table.columnWidth(j), 320))
        self.count_lbl.setText(f"{len(rows)} parts shown · database: {self.db.path}")
        if rows:
            self.table.selectRow(0)

    def _selected_pn(self):
        r = self.table.currentRow()
        it = self.table.item(r, 0) if r >= 0 else None
        return it.data(Qt.UserRole) if it else None

    def _show_current(self):
        pn = self._selected_pn()
        rec = self.db.get(pn) if pn else None
        self.cur = pn
        self._loading = True
        for k, e in self.w.items():
            v = (rec or {}).get(k) or ""
            if isinstance(e, QComboBox):
                e.setCurrentText(v)
            else:
                e.setText(v)
        self.tpl.setPlainText((rec or {}).get("function_template") or "")
        self.acc.setText((rec or {}).get("accessories") or "")
        self._loading = False
        self.title.setText(f"<b>{pn}</b> — {(rec or {}).get('description', '')}" if rec else "<b>Select a part</b>")

    def _group_changed(self, g):
        if self._loading:
            return
        if not self.w["prefix"].text():
            self.w["prefix"].setText(partsdb.GROUP_PREFIX.get(g, ""))

    def _preview_template(self):
        self.tpl_prev.clear()
        for k, conn in parse_template(self.tpl.toPlainText()):
            if k in symbols.LIB:
                it = QListWidgetItem(symbol_icon(k, 16), f"{symbols.get(k).name}   {'-'.join(conn)}")
            else:
                it = QListWidgetItem(f"⚠ unknown symbol '{k}'")
                it.setForeground(QColor("#C0392B"))
            self.tpl_prev.addItem(it)

    # ------------------------------------------------------------------ editing
    def _record(self):
        rec = {}
        for k, e in self.w.items():
            rec[k] = e.currentText() if isinstance(e, QComboBox) else e.text()
        rec["function_template"] = self.tpl.toPlainText()
        rec["accessories"] = self.acc.text()
        return rec

    def save_current(self):
        rec = self._record()
        if not rec["part_no"].strip():
            QMessageBox.warning(self, "Parts", "Part number is required.")
            return
        rec["part_no"] = rec["part_no"].strip()
        if self.cur and self.cur != rec["part_no"]:
            if QMessageBox.question(self, "Rename part", f"Rename {self.cur} to {rec['part_no']}?") != QMessageBox.Yes:
                return
            self.db.delete(self.cur)
        self.db.upsert(rec)
        self.cur = rec["part_no"]
        self.build_tree()
        self.load()
        self._select(rec["part_no"])

    def _select(self, pn):
        for i in range(self.table.rowCount()):
            if self.table.item(i, 0).data(Qt.UserRole) == pn:
                self.table.selectRow(i)
                self.table.scrollToItem(self.table.item(i, 0))
                return

    def _new(self):
        n = 1
        while self.db.get(f"NEW-{n}"):
            n += 1
        it = self.tree.currentItem()
        top, grp, man = it.data(0, Qt.UserRole) if it else ("", "", "")
        self.db.upsert({"part_no": f"NEW-{n}", "top_group": top or "Electrical engineering", "product_group": grp,
                        "manufacturer": man, "function_template": partsdb.default_template(grp)})
        self.search.setText("")
        self.build_tree()
        self.load()
        self._select(f"NEW-{n}")
        self.w["part_no"].setFocus()
        self.w["part_no"].selectAll()

    def _copy(self):
        pn = self._selected_pn()
        rec = self.db.get(pn)
        if not rec:
            return
        n = 1
        while self.db.get(f"{pn}-COPY{n}"):
            n += 1
        rec["part_no"] = f"{pn}-COPY{n}"
        self.db.upsert(rec)
        self.load()
        self._select(rec["part_no"])

    def _delete(self):
        rows = sorted({i.row() for i in self.table.selectedIndexes()})
        pns = [self.table.item(r, 0).data(Qt.UserRole) for r in rows]
        if pns and QMessageBox.question(self, "Delete", f"Delete {len(pns)} part(s) from the database?") == QMessageBox.Yes:
            for pn in pns:
                self.db.delete(pn)
            self.build_tree()
            self.load()

    def _import(self):
        path, _ = QFileDialog.getOpenFileName(self, "Import parts", "",
                                              "Parts files (*.csv *.xlsx *.xml *.edz *.zip);;All files (*)")
        if not path:
            return
        try:
            a, u = self.db.import_file(path)
        except Exception as ex:
            QMessageBox.warning(self, "Import", f"Could not import:\n{ex}")
            return
        self.build_tree()
        self.load()
        QMessageBox.information(self, "Import", f"{a} parts added, {u} updated.\n\nProduct group, identifying "
                                                f"letter and function template were filled automatically where "
                                                f"the file had none — please review.")

    def _export(self):
        path, flt = QFileDialog.getSaveFileName(self, "Export parts", "parts.xlsx", "Excel (*.xlsx);;CSV (*.csv)")
        if not path:
            return
        n = self.db.export_csv(path) if path.lower().endswith(".csv") else self.db.export_xlsx(path)
        QMessageBox.information(self, "Export", f"{n} parts exported.")

    def _choose(self):
        pn = self._selected_pn()
        if not pn:
            return
        self.chosen = self.db.get(pn)
        self.accept()

    def _insert_device(self):
        pn = self._selected_pn()
        if pn:
            self.accept()
            self.ctrl.insert_device(self.db.get(pn))
''')

# ====================================================================================================
# MODULE secad.ui.ribbon
# ====================================================================================================
_SOURCES['secad.ui.ribbon'] = (False, r'''"""EPLAN-style ribbon (File button, tabs, groups with large / small buttons, Find command)
and a consistent programmatic icon set for dark and light themes."""
import math

from PySide6.QtCore import Qt, QPointF, QRectF, Signal, QSize
from PySide6.QtGui import QIcon, QPixmap, QPainter, QPen, QColor, QPolygonF, QFont, QPainterPath, QBrush
from PySide6.QtWidgets import (QWidget, QHBoxLayout, QVBoxLayout, QToolButton, QLabel, QFrame, QStackedWidget,
                               QTabBar, QLineEdit, QCompleter, QSizePolicy, QMenu)

ORANGE = "#F39C12"
BLUE = "#3FA9F5"
GREEN = "#4CAF50"
RED = "#E53935"
YELLOW = "#F4C430"

THEME = {"dark": True}


def fg():
    return QColor("#E3E6EA") if THEME["dark"] else QColor("#2B3A4A")


_cache = {}


def icon(name):
    key = (name, THEME["dark"])
    if key in _cache:
        return _cache[key]
    pm = QPixmap(64, 64)
    pm.fill(Qt.transparent)
    p = QPainter(pm)
    p.setRenderHint(QPainter.Antialiasing)
    _draw(p, name)
    p.end()
    ic = QIcon(pm)
    _cache[key] = ic
    return ic


def _pen(p, col=None, w=4.0, style=Qt.SolidLine):
    pen = QPen(QColor(col) if isinstance(col, str) else (col or fg()), w, style, Qt.RoundCap, Qt.RoundJoin)
    p.setPen(pen)
    p.setBrush(Qt.NoBrush)


def _txt(p, s, rect, col=None, size=18, bold=True):
    f = QFont("Arial")
    f.setPixelSize(size)
    f.setBold(bold)
    p.setFont(f)
    p.setPen(QColor(col) if col else fg())
    p.drawText(rect, Qt.AlignCenter, s)


def _page(p, col=None):
    _pen(p, col, 3.5)
    path = QPainterPath()
    path.moveTo(14, 6)
    path.lineTo(40, 6)
    path.lineTo(52, 18)
    path.lineTo(52, 58)
    path.lineTo(14, 58)
    path.closeSubpath()
    p.drawPath(path)
    p.drawPolyline([QPointF(40, 6), QPointF(40, 18), QPointF(52, 18)])


def _draw(p, n):
    F = fg()
    if n == "new":
        _page(p)
        _pen(p, GREEN, 5)
        p.drawLine(QPointF(48, 36), QPointF(48, 56))
        p.drawLine(QPointF(38, 46), QPointF(58, 46))
    elif n == "open":
        _pen(p, YELLOW, 4)
        p.setBrush(QColor(YELLOW).darker(130))
        p.drawPolygon(QPolygonF([QPointF(6, 18), QPointF(24, 18), QPointF(30, 24), QPointF(56, 24), QPointF(56, 52),
                                 QPointF(6, 52)]))
        p.setBrush(QColor(YELLOW))
        p.drawPolygon(QPolygonF([QPointF(6, 52), QPointF(14, 32), QPointF(62, 32), QPointF(56, 52)]))
    elif n == "save":
        _pen(p, BLUE, 4)
        p.drawRoundedRect(8, 8, 48, 48, 5, 5)
        p.drawRect(18, 8, 26, 16)
        p.setBrush(QColor(BLUE))
        p.drawRect(18, 36, 28, 20)
    elif n == "saveas":
        _draw(p, "save")
        _pen(p, ORANGE, 4)
        p.drawLine(QPointF(40, 58), QPointF(60, 38))
    elif n in ("undo", "redo"):
        _pen(p, F, 5)
        if n == "redo":
            p.translate(64, 0)
            p.scale(-1, 1)
        p.drawArc(QRectF(14, 16, 40, 36), 90 * 16, -200 * 16)
        p.drawLine(QPointF(34, 16), QPointF(20, 16))
        p.setBrush(F)
        p.drawPolygon(QPolygonF([QPointF(8, 16), QPointF(22, 6), QPointF(22, 26)]))
    elif n == "select":
        p.setPen(QPen(F, 3))
        p.setBrush(F)
        p.drawPolygon(QPolygonF([QPointF(16, 6), QPointF(16, 50), QPointF(27, 39), QPointF(35, 56),
                                 QPointF(42, 52), QPointF(34, 36), QPointF(49, 35)]))
    elif n == "wire":
        _pen(p, RED, 4.5)
        p.drawPolyline([QPointF(8, 14), QPointF(32, 14), QPointF(32, 50), QPointF(56, 50)])
        p.setBrush(QColor(GREEN))
        p.setPen(Qt.NoPen)
        p.drawEllipse(QPointF(8, 14), 6, 6)
        p.drawEllipse(QPointF(56, 50), 6, 6)
    elif n == "device":
        _pen(p, F, 4)
        p.drawRect(14, 18, 36, 28)
        p.drawLine(QPointF(32, 4), QPointF(32, 18))
        p.drawLine(QPointF(32, 46), QPointF(32, 60))
        _pen(p, ORANGE, 5)
        p.drawLine(QPointF(52, 4), QPointF(52, 18))
        p.drawLine(QPointF(45, 11), QPointF(59, 11))
    elif n == "box":
        _pen(p, F, 3.5)
        p.drawRect(10, 18, 44, 28)
        for x in (18, 28, 38, 46):
            p.drawLine(QPointF(x, 8), QPointF(x, 18))
        for x in (18, 32, 46):
            p.drawLine(QPointF(x, 46), QPointF(x, 56))
        _pen(p, BLUE, 3)
        p.drawRect(14, 20, 18, 8)
        p.drawRect(36, 20, 14, 8)
    elif n == "text":
        _txt(p, "A", QRectF(4, 2, 40, 50), F, 44)
        _pen(p, BLUE, 4)
        p.drawLine(QPointF(40, 52), QPointF(60, 52))
        p.drawLine(QPointF(50, 30), QPointF(50, 58))
    elif n == "picture":
        _pen(p, F, 3.5)
        p.drawRoundedRect(6, 12, 52, 40, 4, 4)
        p.setBrush(QColor(GREEN))
        p.setPen(Qt.NoPen)
        p.drawPolygon(QPolygonF([QPointF(10, 48), QPointF(26, 28), QPointF(38, 42), QPointF(44, 36), QPointF(54, 48)]))
        p.setBrush(QColor(YELLOW))
        p.drawEllipse(QPointF(46, 22), 5, 5)
    elif n == "rotate":
        _pen(p, F, 5)
        p.drawArc(QRectF(12, 12, 40, 40), 30 * 16, 290 * 16)
        p.setBrush(F)
        p.drawPolygon(QPolygonF([QPointF(56, 8), QPointF(56, 28), QPointF(38, 22)]))
    elif n == "delete":
        _pen(p, RED, 6)
        p.drawLine(QPointF(14, 14), QPointF(50, 50))
        p.drawLine(QPointF(50, 14), QPointF(14, 50))
    elif n in ("copy", "duplicate"):
        _pen(p, F, 3.5)
        p.drawRoundedRect(8, 8, 32, 38, 3, 3)
        _pen(p, BLUE, 3.5)
        p.drawRoundedRect(24, 20, 32, 38, 3, 3)
    elif n == "cut":
        _pen(p, F, 4)
        p.drawEllipse(QPointF(18, 48), 8, 8)
        p.drawEllipse(QPointF(46, 48), 8, 8)
        p.drawLine(QPointF(24, 42), QPointF(46, 6))
        p.drawLine(QPointF(40, 42), QPointF(18, 6))
    elif n == "paste":
        _pen(p, ORANGE, 4)
        p.drawRoundedRect(10, 10, 36, 46, 4, 4)
        p.drawRect(20, 4, 16, 10)
        _pen(p, F, 3.5)
        p.drawRect(28, 26, 28, 32)
    elif n == "fit":
        _pen(p, F, 5)
        for a, b, c in (((8, 22), (8, 8), (22, 8)), ((42, 8), (56, 8), (56, 22)), ((56, 42), (56, 56), (42, 56)),
                        ((22, 56), (8, 56), (8, 42))):
            p.drawPolyline([QPointF(*a), QPointF(*b), QPointF(*c)])
        _pen(p, BLUE, 3)
        p.drawRect(20, 20, 24, 24)
    elif n in ("zoomin", "zoomout"):
        _pen(p, F, 5)
        p.drawEllipse(QPointF(27, 27), 17, 17)
        p.drawLine(QPointF(40, 40), QPointF(58, 58))
        p.drawLine(QPointF(19, 27), QPointF(35, 27))
        if n == "zoomin":
            p.drawLine(QPointF(27, 19), QPointF(27, 35))
    elif n == "page":
        _page(p)
        _pen(p, RED, 3)
        p.drawLine(QPointF(20, 30), QPointF(46, 30))
        p.drawLine(QPointF(33, 30), QPointF(33, 50))
    elif n == "page_new":
        _draw(p, "page")
        _pen(p, GREEN, 5)
        p.drawLine(QPointF(50, 40), QPointF(50, 62))
        p.drawLine(QPointF(39, 51), QPointF(61, 51))
    elif n == "page_props":
        _page(p)
        _pen(p, BLUE, 3.5)
        for y in (28, 38, 48):
            p.drawLine(QPointF(20, y), QPointF(46, y))
    elif n in ("prev", "next"):
        p.setBrush(F)
        p.setPen(Qt.NoPen)
        if n == "prev":
            p.drawPolygon(QPolygonF([QPointF(44, 10), QPointF(44, 54), QPointF(14, 32)]))
        else:
            p.drawPolygon(QPolygonF([QPointF(20, 10), QPointF(20, 54), QPointF(50, 32)]))
    elif n == "cable":
        for i, col in enumerate((RED, "#888888", BLUE)):
            _pen(p, col, 5)
            p.drawLine(QPointF(4, 18 + i * 14), QPointF(60, 18 + i * 14))
        _pen(p, F, 4)
        p.drawRoundedRect(22, 8, 20, 48, 7, 7)
    elif n == "cable_new":
        _draw(p, "cable")
        _pen(p, GREEN, 5)
        p.drawLine(QPointF(52, 2), QPointF(52, 20))
        p.drawLine(QPointF(43, 11), QPointF(61, 11))
    elif n == "reports":
        _page(p)
        _pen(p, F, 3)
        for y in (26, 34, 42, 50):
            p.drawLine(QPointF(20, y), QPointF(46, y))
        _pen(p, ORANGE, 3)
        p.drawLine(QPointF(30, 22), QPointF(30, 54))
    elif n == "generate":
        _draw(p, "reports")
        _pen(p, GREEN, 4)
        p.drawArc(QRectF(36, 36, 22, 22), 0, 270 * 16)
    elif n == "parts":
        p.setPen(QPen(F, 3))
        for x, y, col in ((8, 8, BLUE), (34, 8, ORANGE), (8, 34, GREEN), (34, 34, F)):
            p.setBrush(QColor(col) if isinstance(col, str) else col)
            p.drawRoundedRect(x, y, 22, 22, 4, 4)
    elif n == "import":
        _pen(p, F, 4)
        p.drawRoundedRect(8, 30, 48, 26, 4, 4)
        _pen(p, GREEN, 5)
        p.drawLine(QPointF(32, 4), QPointF(32, 38))
        p.drawPolyline([QPointF(22, 28), QPointF(32, 38), QPointF(42, 28)])
    elif n == "check":
        p.setBrush(QColor(ORANGE))
        p.setPen(Qt.NoPen)
        p.drawPolygon(QPolygonF([QPointF(26, 6), QPointF(48, 46), QPointF(4, 46)]))
        _txt(p, "!", QRectF(4, 14, 44, 34), "#202020", 26)
        _pen(p, GREEN, 6)
        p.drawPolyline([QPointF(34, 48), QPointF(44, 58), QPointF(60, 36)])
    elif n == "messages":
        p.setBrush(QColor(ORANGE))
        p.setPen(Qt.NoPen)
        p.drawPolygon(QPolygonF([QPointF(32, 6), QPointF(60, 56), QPointF(4, 56)]))
        _txt(p, "!", QRectF(4, 18, 56, 40), "#202020", 30)
    elif n == "pdf":
        _page(p)
        _txt(p, "PDF", QRectF(8, 26, 50, 26), RED, 16)
    elif n == "excel":
        _page(p)
        _txt(p, "XLS", QRectF(8, 26, 50, 26), GREEN, 16)
    elif n == "project":
        _pen(p, F, 3.5)
        p.drawRect(10, 14, 44, 40)
        _pen(p, BLUE, 3.5)
        p.drawLine(QPointF(10, 24), QPointF(54, 24))
        _pen(p, ORANGE, 4)
        p.drawEllipse(QPointF(32, 40), 7, 7)
    elif n == "renumber":
        _txt(p, "-K1", QRectF(0, 4, 64, 26), F, 20)
        _txt(p, "-K2", QRectF(0, 32, 64, 26), BLUE, 20)
    elif n == "rename":
        _txt(p, "DT", QRectF(0, 6, 64, 34), F, 28)
        _pen(p, ORANGE, 4)
        p.drawLine(QPointF(14, 50), QPointF(50, 50))
        p.drawLine(QPointF(44, 44), QPointF(56, 56))
    elif n == "macro":
        _pen(p, F, 3.5)
        p.drawRoundedRect(6, 10, 52, 44, 5, 5)
        _pen(p, BLUE, 3)
        p.drawLine(QPointF(14, 22), QPointF(50, 22))
        p.drawLine(QPointF(14, 32), QPointF(40, 32))
        p.drawLine(QPointF(14, 42), QPointF(46, 42))
    elif n == "macro_save":
        _draw(p, "macro")
        _pen(p, GREEN, 5)
        p.drawLine(QPointF(52, 34), QPointF(52, 60))
        p.drawLine(QPointF(40, 47), QPointF(62, 47))
    elif n == "auto":
        _pen(p, F, 4)
        p.drawLine(QPointF(32, 2), QPointF(32, 16))
        p.drawLine(QPointF(32, 48), QPointF(32, 62))
        p.drawLine(QPointF(20, 16), QPointF(44, 16))
        p.drawLine(QPointF(20, 48), QPointF(44, 48))
        _pen(p, GREEN, 4, Qt.DashLine)
        p.drawLine(QPointF(32, 18), QPointF(32, 46))
    elif n == "unconnected":
        _pen(p, RED, 5)
        p.drawLine(QPointF(20, 20), QPointF(44, 44))
        p.drawLine(QPointF(44, 20), QPointF(20, 44))
    elif n == "grid":
        p.setPen(Qt.NoPen)
        p.setBrush(F)
        for x in range(12, 60, 12):
            for y in range(12, 60, 12):
                p.drawEllipse(QPointF(x, y), 2.5, 2.5)
    elif n == "wirenum":
        _pen(p, RED, 4)
        p.drawLine(QPointF(4, 44), QPointF(60, 44))
        _txt(p, "101", QRectF(4, 8, 56, 30), F, 20)
    elif n == "theme":
        p.setBrush(F)
        p.setPen(Qt.NoPen)
        p.drawPie(QRectF(10, 10, 44, 44), 90 * 16, 180 * 16)
        _pen(p, F, 3.5)
        p.drawEllipse(QPointF(32, 32), 22, 22)
    elif n == "help":
        _pen(p, BLUE, 4)
        p.drawEllipse(QPointF(32, 32), 26, 26)
        _txt(p, "?", QRectF(6, 6, 52, 52), BLUE, 34)
    elif n == "navigator":
        _pen(p, F, 3.5)
        p.drawRect(8, 8, 48, 48)
        p.drawLine(QPointF(24, 8), QPointF(24, 56))
        _pen(p, BLUE, 3)
        for y in (18, 28, 38):
            p.drawLine(QPointF(30, y), QPointF(50, y))
    elif n == "devices":
        _pen(p, F, 3.5)
        for y in (12, 30, 48):
            p.drawRect(8, y - 5, 10, 10)
            p.drawLine(QPointF(24, y), QPointF(56, y))
    elif n == "symbols":
        _pen(p, F, 4)
        p.drawEllipse(QPointF(20, 20), 12, 12)
        p.drawRect(36, 8, 22, 24)
        _pen(p, ORANGE, 4)
        p.drawLine(QPointF(10, 50), QPointF(30, 50))
        p.drawLine(QPointF(40, 40), QPointF(56, 58))
    elif n == "properties":
        _pen(p, F, 3.5)
        p.drawRoundedRect(8, 8, 48, 48, 4, 4)
        _pen(p, BLUE, 3.5)
        for y in (20, 32, 44):
            p.drawLine(QPointF(16, y), QPointF(24, y))
            p.drawLine(QPointF(30, y), QPointF(48, y))
    elif n == "potential":
        _pen(p, F, 4)
        p.drawLine(QPointF(32, 4), QPointF(32, 34))
        p.setBrush(F)
        p.drawPolygon(QPolygonF([QPointF(20, 34), QPointF(44, 34), QPointF(32, 52)]))
        _txt(p, "+24V", QRectF(0, 50, 64, 14), RED, 12)
    elif n == "interruption":
        _pen(p, RED, 4)
        p.drawLine(QPointF(30, 32), QPointF(60, 32))
        p.setBrush(F)
        p.setPen(Qt.NoPen)
        p.drawPolygon(QPolygonF([QPointF(30, 22), QPointF(30, 42), QPointF(14, 32)]))
    elif n == "terminal":
        _pen(p, F, 4)
        p.drawLine(QPointF(32, 4), QPointF(32, 22))
        p.drawEllipse(QPointF(32, 30), 8, 8)
        p.drawLine(QPointF(32, 38), QPointF(32, 60))
    elif n == "plc":
        _pen(p, F, 3.5)
        p.drawRect(8, 12, 48, 40)
        _txt(p, "PLC", QRectF(8, 12, 48, 40), BLUE, 16)
    elif n == "preplan":
        _pen(p, F, 3.5)
        p.drawRect(8, 8, 30, 22)
        _pen(p, ORANGE, 3.5, Qt.DashLine)
        p.drawRect(26, 34, 30, 22)
        _pen(p, F, 3)
        p.drawLine(QPointF(23, 30), QPointF(32, 34))
    elif n == "structure":
        _pen(p, F, 3.5)
        p.drawRect(22, 4, 20, 14)
        p.drawRect(4, 44, 20, 14)
        p.drawRect(40, 44, 20, 14)
        p.drawPolyline([QPointF(32, 18), QPointF(32, 30), QPointF(14, 30), QPointF(14, 44)])
        p.drawPolyline([QPointF(32, 30), QPointF(50, 30), QPointF(50, 44)])
    elif n == "folder":
        p.setPen(QPen(QColor("#B8860B"), 2))
        p.setBrush(QColor(YELLOW))
        p.drawRect(6, 14, 52, 38)
        p.setBrush(QColor("#E0B020"))
        for x in range(10, 58, 9):
            p.drawLine(QPointF(x, 22), QPointF(x, 48))
    elif n == "schem_page":
        p.setPen(QPen(QColor("#C62828"), 3))
        p.setBrush(QColor("white"))
        p.drawRect(8, 10, 48, 44)
        p.setPen(QPen(QColor("#C62828"), 3))
        p.drawLine(QPointF(16, 24), QPointF(48, 24))
        p.drawLine(QPointF(24, 24), QPointF(24, 46))
        p.drawLine(QPointF(40, 30), QPointF(40, 46))
    elif n == "report_page":
        p.setPen(QPen(QColor("#B8860B"), 2.5))
        p.setBrush(QColor("#FFF3C4"))
        p.drawRect(8, 10, 48, 44)
        for y in (20, 28, 36, 44):
            p.drawLine(QPointF(8, y), QPointF(56, y))
        p.drawLine(QPointF(24, 10), QPointF(24, 54))
    elif n == "find":
        _pen(p, F, 5)
        p.drawEllipse(QPointF(26, 26), 15, 15)
        p.drawLine(QPointF(37, 37), QPointF(56, 56))
    elif n == "selectall":
        _pen(p, F, 3, Qt.DashLine)
        p.drawRect(6, 6, 52, 52)
        _pen(p, BLUE, 3.5)
        p.drawRect(16, 16, 32, 32)
    else:
        _pen(p, F, 4)
        p.drawEllipse(QPointF(32, 32), 20, 20)


# ============================================================================ ribbon widgets
class RibbonButton(QToolButton):
    def __init__(self, action, text=None, large=True, icon_name=None):
        super().__init__()
        self._text = text or action.text().replace("&", "").replace("…", "").strip()
        self._icon_name = icon_name
        self.setDefaultAction(action)
        self.setAutoRaise(True)
        if large:
            self.setToolButtonStyle(Qt.ToolButtonTextUnderIcon)
            self.setIconSize(QSize(32, 32))
            self.setMinimumWidth(58)
            self.setSizePolicy(QSizePolicy.Preferred, QSizePolicy.Expanding)
            self.setProperty("ribbonLarge", True)
        else:
            self.setToolButtonStyle(Qt.ToolButtonTextBesideIcon)
            self.setIconSize(QSize(18, 18))
            self.setProperty("ribbonSmall", True)
            self.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)
        action.changed.connect(self._fix)
        self._fix()

    def _fix(self):
        if self.text() != self._text:
            self.setText(self._text)
        if self._icon_name:
            self.setIcon(icon(self._icon_name))


class RibbonGroup(QFrame):
    def __init__(self, title):
        super().__init__()
        self.setObjectName("ribbonGroup")
        v = QVBoxLayout(self)
        v.setContentsMargins(4, 2, 4, 0)
        v.setSpacing(0)
        self.row = QHBoxLayout()
        self.row.setSpacing(2)
        v.addLayout(self.row, 1)
        lbl = QLabel(title)
        lbl.setObjectName("ribbonGroupTitle")
        lbl.setAlignment(Qt.AlignCenter)
        v.addWidget(lbl)
        self.buttons = []

    def large(self, action, text=None, icon_name=None):
        b = RibbonButton(action, text, True, icon_name)
        self.row.addWidget(b)
        self.buttons.append(b)
        return b

    def small(self, items):
        col = QVBoxLayout()
        col.setSpacing(0)
        for it in items:
            if isinstance(it, tuple):
                a, t, ic = (list(it) + [None, None])[:3]
            else:
                a, t, ic = it, None, None
            b = RibbonButton(a, t, False, ic)
            col.addWidget(b)
            self.buttons.append(b)
        col.addStretch()
        self.row.addLayout(col)

    def widget(self, w):
        self.row.addWidget(w)


class RibbonTab(QWidget):
    def __init__(self):
        super().__init__()
        self.h = QHBoxLayout(self)
        self.h.setContentsMargins(4, 2, 4, 2)
        self.h.setSpacing(0)
        self.h.addStretch()
        self.groups = []

    def group(self, title):
        g = RibbonGroup(title)
        self.h.insertWidget(self.h.count() - 1, g)
        sep = QFrame()
        sep.setObjectName("ribbonSep")
        sep.setFrameShape(QFrame.VLine)
        self.h.insertWidget(self.h.count() - 1, sep)
        self.groups.append(g)
        return g


class Ribbon(QWidget):
    commandChosen = Signal(str)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setObjectName("ribbon")
        v = QVBoxLayout(self)
        v.setContentsMargins(0, 0, 0, 0)
        v.setSpacing(0)
        top = QHBoxLayout()
        top.setContentsMargins(4, 2, 8, 0)
        top.setSpacing(2)
        self.quick = QHBoxLayout()
        self.quick.setSpacing(0)
        top.addLayout(self.quick)
        top.addSpacing(8)
        self.file_btn = QToolButton()
        self.file_btn.setObjectName("fileButton")
        self.file_btn.setText("File")
        self.file_btn.setPopupMode(QToolButton.InstantPopup)
        top.addWidget(self.file_btn)
        self.tabbar = QTabBar()
        self.tabbar.setObjectName("ribbonTabs")
        self.tabbar.setDrawBase(False)
        self.tabbar.setExpanding(False)
        self.tabbar.setUsesScrollButtons(False)
        top.addWidget(self.tabbar)
        top.addStretch()
        self.find = QLineEdit()
        self.find.setObjectName("findCommand")
        self.find.setPlaceholderText("🔍  Find command")
        self.find.setFixedWidth(280)
        self.find.setClearButtonEnabled(True)
        top.addWidget(self.find)
        self.user = QLabel()
        self.user.setObjectName("ribbonUser")
        top.addWidget(self.user)
        v.addLayout(top)
        self.stack = QStackedWidget()
        self.stack.setObjectName("ribbonBody")
        self.stack.setFixedHeight(96)
        v.addWidget(self.stack)
        self.tabbar.currentChanged.connect(self.stack.setCurrentIndex)
        self.tabs = {}
        self.commands = {}

    def add_tab(self, name):
        t = RibbonTab()
        self.stack.addWidget(t)
        self.tabbar.addTab(name)
        self.tabs[name] = t
        return t

    def add_quick(self, action, icon_name):
        b = QToolButton()
        b.setDefaultAction(action)
        b.setAutoRaise(True)
        b.setIconSize(QSize(16, 16))
        b.setObjectName("quickButton")
        b._icon_name = icon_name
        b.setIcon(icon(icon_name))
        action.changed.connect(lambda b=b: b.setIcon(icon(b._icon_name)))
        self.quick.addWidget(b)

    def set_commands(self, actions):
        """Find command: type part of a command name and press Enter."""
        self.commands = {}
        for a in actions:
            name = a.text().replace("&", "").replace("…", "").strip()
            if name:
                self.commands[name] = a
        c = QCompleter(sorted(self.commands), self.find)
        c.setCaseSensitivity(Qt.CaseInsensitive)
        c.setFilterMode(Qt.MatchContains)
        c.activated.connect(self._run)
        self.find.setCompleter(c)
        self.find.returnPressed.connect(lambda: self._run(self.find.text()))

    def _run(self, text):
        a = self.commands.get(text)
        if a is None:
            m = [k for k in self.commands if text.lower() in k.lower()]
            a = self.commands.get(m[0]) if m else None
        if a is not None:
            self.find.clear()
            a.trigger()

    def refresh_icons(self):
        for i in range(self.stack.count()):
            for g in self.stack.widget(i).groups:
                for b in g.buttons:
                    b._fix()
        for i in range(self.quick.count()):
            w = self.quick.itemAt(i).widget()
            if w is not None and hasattr(w, "_icon_name"):
                w.setIcon(icon(w._icon_name))


# ============================================================================ themes
DARK = """
QMainWindow, QDialog { background: #252526; color: #E3E6EA; }
QWidget { color: #E3E6EA; }
QToolTip { background: #FFFFE1; color: #111; border: 1px solid #888; }
#ribbon { background: #2D2D30; border-bottom: 1px solid #3F3F46; }
#ribbonBody { background: #2D2D30; }
#ribbonTabs::tab { background: transparent; color: #CFCFCF; padding: 6px 13px; border: none; font-size: 13px; }
#ribbonTabs::tab:selected { color: #FFFFFF; font-weight: 600; border-bottom: 3px solid #3FA9F5; }
#ribbonTabs::tab:hover { color: #FFFFFF; background: #3E3E42; }
#fileButton { background: #0E639C; color: white; padding: 5px 16px; border: none; font-weight: 600; }
#fileButton:hover { background: #1177BB; }
#fileButton::menu-indicator { image: none; }
#findCommand { background: #3C3C3C; border: 1px solid #555; border-radius: 3px; padding: 4px 8px; color: #E3E6EA; }
#ribbonUser { color: #CFCFCF; padding-left: 10px; }
#ribbonGroupTitle { color: #A0A4A8; font-size: 11px; padding: 1px 0 2px 0; }
#ribbonSep { color: #45454A; }
QToolButton[ribbonLarge="true"] { padding: 2px 4px; border-radius: 3px; font-size: 12px; }
QToolButton[ribbonSmall="true"] { padding: 1px 4px; border-radius: 3px; text-align: left; font-size: 12px; }
QToolButton:hover { background: #3E3E42; }
QToolButton:checked { background: #094771; }
#quickButton { padding: 2px; }
QDockWidget { color: #E3E6EA; titlebar-close-icon: none; }
QDockWidget::title { background: #2D2D30; color: #E3E6EA; padding: 5px 8px; text-align: left; }
QTabWidget::pane { border: 1px solid #3F3F46; background: #252526; }
QTabBar::tab { background: #2D2D30; color: #CFCFCF; padding: 5px 12px; border: 1px solid #3F3F46;
               border-bottom: none; margin-right: 1px; }
QTabBar::tab:selected { background: #1E1E1E; color: #3FA9F5; font-weight: 600; }
#pageTabs::tab { background: #2D2D30; color: #CFCFCF; padding: 5px 12px; border: none; margin-right: 1px; }
#pageTabs::tab:selected { background: #1E1E1E; color: #3FA9F5; border-bottom: 2px solid #3FA9F5; font-weight: 600; }
QPushButton { padding: 5px 10px; border-radius: 3px; border: 1px solid #555; background: #3C3C3C; color: #E3E6EA; }
QPushButton:hover { background: #4A4A4F; border-color: #3FA9F5; }
QLineEdit, QComboBox, QPlainTextEdit, QDoubleSpinBox, QSpinBox { padding: 3px 5px; border: 1px solid #555;
               border-radius: 3px; background: #333337; color: #E3E6EA; selection-background-color: #094771; }
QComboBox QAbstractItemView { background: #333337; color: #E3E6EA; selection-background-color: #094771; }
QTreeWidget, QTableWidget, QListWidget { background: #1E1E1E; alternate-background-color: #262628; color: #E3E6EA;
               border: 1px solid #3F3F46; selection-background-color: #094771; selection-color: #FFFFFF;
               gridline-color: #3F3F46; }
QHeaderView::section { background: #2D2D30; color: #E3E6EA; padding: 4px; border: none;
               border-right: 1px solid #3F3F46; border-bottom: 1px solid #3F3F46; }
QTableCornerButton::section { background: #2D2D30; border: none; }
QScrollBar:vertical, QScrollBar:horizontal { background: #252526; }
QScrollArea { background: #252526; border: none; }
QStatusBar { background: #007ACC; color: white; }
QStatusBar QLabel { color: white; padding: 0 8px; }
QMenu { background: #2D2D30; color: #E3E6EA; border: 1px solid #3F3F46; }
QMenu::item:selected { background: #094771; }
QCheckBox, QRadioButton, QLabel { color: #E3E6EA; }
QSplitter::handle { background: #3F3F46; }
"""

LIGHT = """
QMainWindow, QDialog { background: #F3F4F6; }
#ribbon { background: #FFFFFF; border-bottom: 1px solid #D5DAE1; }
#ribbonBody { background: #FFFFFF; }
#ribbonTabs::tab { background: transparent; color: #333; padding: 6px 13px; border: none; font-size: 13px; }
#ribbonTabs::tab:selected { color: #0B2545; font-weight: 600; border-bottom: 3px solid #1F6FEB; }
#ribbonTabs::tab:hover { background: #E8EEF7; }
#fileButton { background: #0B2545; color: white; padding: 5px 16px; border: none; font-weight: 600; }
#fileButton::menu-indicator { image: none; }
#findCommand { background: #F3F4F6; border: 1px solid #C4CCD7; border-radius: 3px; padding: 4px 8px; }
#ribbonGroupTitle { color: #6B7280; font-size: 11px; padding: 1px 0 2px 0; }
#ribbonSep { color: #E0E3E8; }
QToolButton[ribbonLarge="true"] { padding: 2px 4px; border-radius: 3px; font-size: 12px; }
QToolButton[ribbonSmall="true"] { padding: 1px 4px; border-radius: 3px; text-align: left; font-size: 12px; }
QToolButton:hover { background: #E8EEF7; }
QToolButton:checked { background: #D6E4FA; }
QDockWidget::title { background: #E9EDF3; color: #1b2733; padding: 5px 8px; }
QTabBar::tab { padding: 5px 12px; background: #E9EDF3; border: 1px solid #D5DAE1; border-bottom: none; margin-right: 1px; }
QTabBar::tab:selected { background: white; color: #0B2545; font-weight: 600; }
#pageTabs::tab { background: #E9EDF3; color: #333; padding: 5px 12px; border: none; margin-right: 1px; }
#pageTabs::tab:selected { background: white; color: #1F6FEB; border-bottom: 2px solid #1F6FEB; font-weight: 600; }
QPushButton { padding: 5px 10px; border-radius: 3px; border: 1px solid #C4CCD7; background: white; }
QPushButton:hover { background: #EEF3FA; border-color: #1F6FEB; }
QLineEdit, QComboBox, QPlainTextEdit, QDoubleSpinBox, QSpinBox { padding: 3px 5px; border: 1px solid #C4CCD7;
               border-radius: 3px; background: white; }
QTreeWidget, QTableWidget, QListWidget { background: white; alternate-background-color: #F6F8FB;
               border: 1px solid #D5DAE1; selection-background-color: #D6E4FA; selection-color: #0B2545; }
QHeaderView::section { background: #EEF1F5; padding: 4px; border: none; border-right: 1px solid #D5DAE1;
               border-bottom: 1px solid #D5DAE1; font-weight: 600; }
QStatusBar { background: #0B2545; color: white; }
QStatusBar QLabel { color: white; padding: 0 8px; }
"""
''')


class _EmbeddedImporter(importlib.abc.MetaPathFinder, importlib.abc.Loader):
    def find_spec(self, fullname, path=None, target=None):
        if fullname in _SOURCES:
            is_pkg = _SOURCES[fullname][0]
            return importlib.util.spec_from_loader(fullname, self, origin=f"<embedded {fullname}>", is_package=is_pkg)
        return None

    def create_module(self, spec):
        return None

    def exec_module(self, module):
        is_pkg, src = _SOURCES[module.__name__]
        if is_pkg:
            module.__path__ = []
        module.__file__ = f"<embedded {module.__name__}>"
        exec(compile(src, module.__file__, "exec"), module.__dict__)


sys.meta_path.insert(0, _EmbeddedImporter())


def main():
    _ensure_deps()
    from PySide6.QtWidgets import QApplication
    from PySide6.QtGui import QFont
    from secad.ui.mainwindow import MainWindow
    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    app.setApplicationName("Sunreef ECAD")
    app.setOrganizationName("Sunreef")
    app.setFont(QFont("Segoe UI", 9))
    w = MainWindow(sys.argv[1] if len(sys.argv) > 1 else None)
    w.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
