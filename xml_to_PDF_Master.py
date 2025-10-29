# =========================
# Imports & Helfer
# =========================
import customtkinter as ctk
from tkinter import ttk
import tkinter as tk
from tkinter import messagebox
import locale
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from tkcalendar import DateEntry
from datetime import datetime, date, timedelta
from dateutil.relativedelta import relativedelta
import pandas as pd
import json
import os
import sys
import tempfile
from pathlib import Path
import shutil
import re

""" Hinweis: Die Excel-Vorlage (Projekte_und_Daten_Unbekannt.xlsx) kann mit der EXE gebündelt werden. Liegt zusätzlich eine gleichnamige Datei neben der EXE, wird **diese** bevorzugt benutzt. Die benutzer_config.json darf nicht

vorhanden sein, diese wird erstellt wenn der Benutzer seinen Namen eingegeben hat. """

# --- Hilfsfunktionen zur robusten Spaltenerkennung/Umbenennung ---
import unicodedata

def _normalize_ascii(s: str) -> str:
    try:
        return unicodedata.normalize("NFKD", str(s)).encode("ascii", "ignore").decode("ascii").strip().lower()
    except Exception:
        return str(s).strip().lower()

def _find_taet_col(df) -> str | None:
    # direkte Kandidaten
    for name in ["Tätigkeit", "Tätigkeit", "Taetigkeit"]:
        if name in df.columns:
            return name
    # heuristik: ascii-normalisiert gleich "tatigkeit"
    for c in df.columns:
        if _normalize_ascii(c) == "tatigkeit":
            return c
    return None

def _canonize_columns(df):
    """Benennt bekannte Varianten auf kanonische Namen um (z.B. Tätigkeit)."""
    taet = _find_taet_col(df)
    if taet is not None and taet != "Tätigkeit":
        df = df.rename(columns={taet: "Tätigkeit"})
    return df
    
# === Master-Workbook & aktive Benutzer-Tabelle ===
EXCEL_MASTER_PATH = None           # Pfad zur "Projekte_und_Daten_Unbekannt.xlsx"
CURRENT_USER_SHEET = None          # Name des aktiven Benutzer-Blatts
SHEET_DQ = "Datenquellen"          # Stammdaten für Dropdowns
SHEET_HEADER = ["Tag","Datum","KW","Projekt","Tätigkeit","Bemerkung","Dauer"]

# Basisverzeichnisse / Platzhalter
BASE_DIR = Path(__file__).resolve().parent
user_config_path = BASE_DIR / "benutzer_config.json"
benutzername = "Unbekannt"
excel_path = str((Path(get_template_path())).resolve())

# === PyInstaller-kompatible Ressourcenpfade ===
TEMPLATE_NAME = "Projekte_und_Daten_Unbekannt.xlsx"

def _external_base_dir():
    """Schreibbarer Ordner neben der EXE (oder Scriptordner im Dev-Betrieb)."""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return BASE_DIR

def resource_path(rel_path: str) -> str:
    """Pfad zu mitgebündelten Dateien (PyInstaller) oder normal relativ zum Skript."""
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        return str(Path(sys._MEIPASS) / rel_path)
    return str((BASE_DIR / rel_path).resolve())

def get_template_path() -> str:
    """
    1) Bevorzugt eine neben der EXE liegende Vorlage (austauschbar ohne Neubuild),
    2) sonst die in die EXE eingebundene Ressource.
    """
    ext_path = _external_base_dir() / TEMPLATE_NAME
    if ext_path.exists():
        return str(ext_path)
    internal = Path(resource_path(TEMPLATE_NAME))
    if internal.exists():
        return str(internal)
    # Fallback: lege eine minimale Vorlage im externen Ordner an
    try:
        _create_initial_workbook(ext_path)
        return str(ext_path)
    except Exception:
        return str(ext_path)  # liefert trotzdem einen beschreibbaren Pfad zurück


def _create_initial_workbook(path: Path):
    """
    Legt eine minimale Arbeitsmappe an, damit die App lauffähig ist:
    - Blatt 'Erfassung' mit den erwarteten Spalten
    - Blatt 'Datenquellen' mit Überschriften (leer)
    """
    from openpyxl import Workbook
    wb = Workbook()

    # Erfassung
    ws = wb.active
    ws.title = "Erfassung"
    ws.append(["Tag", "Datum", "KW", "Projekt", "Tätigkeit", "Bemerkung", "Dauer"])

    # Datenquellen
    ws2 = wb.create_sheet("Datenquellen")
    ws2.append(["Projekt", "Tätigkeit"])

    wb.save(str(path))

def _ensure_user_file_from_unbekannt(user_name: str) -> str:
    """
    Erstellt (falls nötig) eine Kopie der Vorlage 'Projekte_und_Daten_Unbekannt.xlsx'
    als 'Projekte_und_Daten_{user}.xlsx' im **externen Ordner** (neben EXE/Script)
    und stellt die Blätter 'Datenquellen' und 'Erfassung' sicher.
    Gibt den Pfad (str) zur Benutzerdatei zurück.
    """
    from openpyxl import load_workbook
    import re, shutil

    external_dir = _external_base_dir()
    # Quelle: externe Vorlage bevorzugen, sonst interne mitgelieferte, sonst Fallback-Neuanlage extern
    template_src = Path(get_template_path())

    safe_user = re.sub(r'[\/:?*\[\]]', '_', user_name).strip() or "Unbekannt"
    dst = external_dir / f"Projekte_und_Daten_{safe_user}.xlsx"

    if not dst.exists():
        try:
            shutil.copyfile(str(template_src), str(dst))
        except Exception:
            # letzter Fallback: leere Arbeitsmappe erstellen
            _create_initial_workbook(dst)

    wb = load_workbook(str(dst))
    if "Datenquellen" not in wb.sheetnames:
        ws_dq = wb.create_sheet("Datenquellen")
        ws_dq.append(["Projekt", "Tätigkeit"])
    if "Erfassung" not in wb.sheetnames:
        ws_erf = wb.create_sheet("Erfassung")
        ws_erf.append(["Tag","Datum","KW","Projekt","Tätigkeit","Bemerkung","Dauer"])
    wb.save(str(dst)); wb.close()
    return str(dst)



# =========================
# App / UI Grundgerüst
# =========================
ctk.set_appearance_mode("Dark")
ctk.set_default_color_theme("blue")

root = ctk.CTk()
root.title("Projektstunden Erfassung")
root.geometry("1550x850")

# Frames
left = ctk.CTkFrame(root, width=420)
left.pack(side="left", fill="y", padx=12, pady=12)
left.pack_propagate(False)

right = ctk.CTkFrame(root)
right.pack(fill="both", expand=True, padx=10, pady=10)

# Treeview-Style Grundfunktion
def update_treeview_style():
    style = ttk.Style()
    try:
        style.theme_use("clam")
    except tk.TclError:
        pass
    current_mode = ctk.get_appearance_mode()
    if current_mode == "Dark":
        bg = "#1f2326"; row_bg = "#272b2e"; fg = "white"; sel = "#3a3d3f"
        header_bg = "#111314"; header_fg = "white"
    else:
        bg = "white"; row_bg = "white"; fg = "black"; sel = "#d9e1f2"
        header_bg = "#f0f0f0"; header_fg = "black"
    style.configure("Treeview", background=row_bg, fieldbackground=bg, foreground=fg, rowheight=26)
    style.map("Treeview", background=[("selected", sel)])
    style.configure("Treeview.Heading", background=header_bg, foreground=header_fg, font=("Segoe UI", 10, "bold"))

def _toggle_theme():
    ctk.set_appearance_mode("Light" if ctk.get_appearance_mode() == "Dark" else "Dark")
    update_treeview_style()
    _apply_treeview_theme()

theme_toggle = ctk.CTkSwitch(left, text="Dark Mode", command=_toggle_theme)
theme_toggle.select()
theme_toggle.pack(pady=(0, 14))

# Benutzerlabel 
benutzername_label = ctk.CTkLabel(left, text=f"Benutzer: {benutzername}")
benutzername_label.pack(pady=(0, 16))
# =========================
# Ansicht (vorbelegen) + Container für Eingaben
# =========================
ansicht_var = tk.StringVar(value="Monatsansicht")

ctk.CTkLabel(left, text="Ansicht:").pack(anchor="w")
ansicht_combo = ctk.CTkComboBox(
    left,
    variable=ansicht_var,
    values=["Tagesansicht", "Wochenansicht", "Monatsansicht", "Jahresansicht"],
    width=240,
    state="readonly",
)
ansicht_combo.pack(pady=6)

# Scrollbarer Bereich für alle Eingabe-Widgets (Elternframe = left!)
eingabe_frame = ctk.CTkScrollableFrame(left, corner_radius=8, width=420, height=800)
eingabe_frame.pack(fill="both", expand=True, padx=10, pady=10)


# =========================
# Benutzer & Excel jetzt initialisieren
# =========================
def init_user_and_excel():
    global benutzername

    def _apply_user_and_excel(raw_name: str):
        """
        Setzt die Benutzerdatei (Kopie von 'Unbekannt') und lädt Datenquellen + Tagesliste.
        """
        global EXCEL_MASTER_PATH, CURRENT_USER_SHEET, benutzername, excel_path

        benutzername = (raw_name or "Unbekannt").strip()
        user_file = _ensure_user_file_from_unbekannt(benutzername)

        # Ab jetzt NUR diese Datei verwenden
        excel_path = user_file                 # für Funktionen, die excel_path nutzen
        EXCEL_MASTER_PATH = user_file          # für ältere Stellen, die noch EXCEL_MASTER_PATH lesen
        CURRENT_USER_SHEET = "Erfassung"       # wir lesen/schreiben immer in 'Erfassung'

        # UI
        benutzername_label.configure(text=f"Benutzer: {benutzername}")

        # Dropdowns laden (aus 'Datenquellen' der Benutzerdatei)
        try:
            load_data_sources(show_msg=True)
        except Exception:
            pass

        # Tages-/Listenansicht aktualisieren
        try:
            load_day_entries()
        except Exception:
            pass


    def _reload_dropdowns_from_master():
        """
        Liest Projekte/Tätigkeiten aus SHEET_DQ.
        ReadOnlyWorksheet-kompatibel (iter_rows + values_only).
        """
        from openpyxl import load_workbook

        projs, acts = [], []

        # → NIMM HIER DEN VARIABLENAME, DEN DU VERWENDEST:
        # wenn du 'excel_path' nutzt: wb = load_workbook(excel_path, read_only=True, data_only=True)
        # wenn du 'EXCEL_MASTER_PATH' nutzt: wb = load_workbook(EXCEL_MASTER_PATH, read_only=True, data_only=True)
        try:
            wb = load_workbook(excel_path, read_only=True, data_only=True)
        except NameError:
            wb = load_workbook(EXCEL_MASTER_PATH, read_only=True, data_only=True)

        try:
            if SHEET_DQ in wb.sheetnames:
                ws = wb[SHEET_DQ]
                mode = None
                # WICHTIG: KEIN ws['A']! → iter_rows + values_only
                for (val,) in ws.iter_rows(min_row=1, max_col=1, values_only=True):
                    s = (val or "")
                    s = s.strip() if isinstance(s, str) else str(s).strip()
                    if not s:
                        continue
                    low = s.lower()
                    if low == "projekt":
                        mode = "p"; continue
                    if low in ("tätigkeit", "taetigkeit"):
                        mode = "t"; continue
                    if mode == "p":
                        projs.append(s)
                    elif mode == "t":
                        acts.append(s)
        finally:
            try:
                wb.close()
            except Exception:
                pass

        projs = sorted(set(projs)) or ["--"]
        acts  = sorted(set(acts))  or ["01","02","03","04","05","06","07","08"]
        return projs, acts

    def _refresh_dropdown_widgets(projs, acts):
        try:  projekt_combo.configure(values=projs)
        except: pass
        try:  taetigkeit_combo.configure(values=acts)
        except: pass

    # Erststart -> Popup
    if not user_config_path.exists():
        root.withdraw()
        popup = ctk.CTkToplevel(root)
        popup.title("Benutzername eingeben")
        popup.geometry("320x160")
        ctk.CTkLabel(popup, text="Bitte Benutzernamen eingeben:").pack(pady=10)
        name_entry = ctk.CTkEntry(popup, width=220); name_entry.pack(pady=5)
        def save_user_and_reload():
            name = name_entry.get().strip() or "Unbekannt"
            with open(user_config_path, "w", encoding="utf-8") as f:
                json.dump({"benutzer": name}, f, ensure_ascii=False)
            _apply_user_and_excel(name)
            popup.destroy(); root.deiconify()
            root.after(150, lambda: load_data_sources(show_msg=True))
            if 'load_day_entries' in globals():
                load_day_entries()
        name_entry.bind("<Return>", lambda e: save_user_and_reload())
        ctk.CTkButton(popup, text="Speichern", command=save_user_and_reload).pack(pady=10)
        popup.protocol("WM_DELETE_WINDOW", lambda: root.destroy())
        popup.lift(); popup.focus_force(); popup.after(20, popup.lift)
    else:
        # Folge-Start
        with open(user_config_path, "r", encoding="utf-8") as f:
            name = json.load(f).get("benutzer", "Unbekannt")
        _apply_user_and_excel(name)

init_user_and_excel()



# ---------- Datenquellen laden ----------
projekte, taetigkeiten = [], []

def _apply_data_sources_to_widgets():
    """Schreibt geladene Werte in die Comboboxen, falls sie schon existieren."""
    try:
        projekt_combo.configure(values=projekte)
    except Exception:
        pass
    try:
        taetigkeit_combo.configure(values=taetigkeiten)
    except Exception:
        pass
    # Optional: erste Einträge vorauswhlen
    try:
        if projekte and not projekt_var.get():
            projekt_var.set(projekte[0])
    except Exception:
        pass
    try:
        if taetigkeiten and not taetigkeit_var.get():
            taetigkeit_var.set(taetigkeiten[0])
    except Exception:
        pass

def load_data_sources(show_msg=False):
    """Liest das Blatt 'Datenquellen' â€“ tolerant bzgl. Blatt-/Spaltennamen â€“ und setzt die Comboboxen."""
    global projekte, taetigkeiten
    try:
        from openpyxl import load_workbook
        # Prüfe Pfad
        if not os.path.exists(excel_path):
            raise FileNotFoundError(f"Excel-Datei nicht gefunden: {excel_path}")

        # Blätter einlesen
        xl = pd.ExcelFile(excel_path, engine="openpyxl")
        sheet_name = "Datenquellen" if "Datenquellen" in xl.sheet_names else xl.sheet_names[0]
        df = xl.parse(sheet_name, header=0)

        # Spalten normalisieren
        df.columns = [str(c).strip() for c in df.columns]

        # Spalten heuristisch finden
        proj_col = next((c for c in df.columns if "projekt" in c.lower()), None)
        taet_col = next((c for c in df.columns if "tätig" in c.lower() or "taetig" in c.lower()), None)

        if proj_col is None:
            proj_col = df.columns[0]       # Fallback: 1. Spalte
        if taet_col is None:
            taet_col = df.columns[-1]      # Fallback: letzte Spalte

        # Wertelisten bauen
        projekte = sorted(
            df[proj_col].dropna().astype(str).str.strip().replace({"": None}).dropna().unique().tolist()
        )
        taetigkeiten = sorted(
            df[taet_col].dropna().astype(str).str.strip().replace({"": None}).dropna().unique().tolist()
        )

        _apply_data_sources_to_widgets()
        if show_msg:
            messagebox.showinfo("Datenquellen", f"Geladen aus: {os.path.basename(excel_path)}\nBlatt: {sheet_name}\n"
                                                f"{len(projekte)} Projekte, {len(taetigkeiten)} Tätigkeiten")
    except Exception as e:
        projekte, taetigkeiten = [], []
        _apply_data_sources_to_widgets()
        if show_msg:
            messagebox.showwarning("Datenquellen",
                                   f"Konnte Datenquellen nicht laden:\n{e}\n\nPfad:\n{excel_path}")
    try:
        projekt_combo.configure(values=projekte)
    except Exception:
        pass
    try:
        taetigkeit_combo.configure(values=taetigkeiten)
    except Exception:
        pass

def _resize_scroll(_event=None):
    try:
        h = max(600, int(root.winfo_height() * 0.9))
        eingabe_frame.configure(height=h)
    except Exception:
        pass

root.bind("<Configure>", _resize_scroll)

def _label(parent, text):
    w = ctk.CTkLabel(parent, text=text)
    w.pack(anchor="w")
    return w

# Start-/Enddatum
_label(eingabe_frame, "Startdatum:")
date_entry = DateEntry(eingabe_frame, date_pattern='dd.MM.yyyy', locale='de_DE')
date_entry.set_date(datetime.today())
date_entry.pack(pady=4)

# Projekt / Tätigkeit / Bemerkung / Dauer
_label(eingabe_frame, "Projekt:")
projekt_var = tk.StringVar()
projekt_combo = ctk.CTkComboBox(eingabe_frame, variable=projekt_var, values=[], width=360)
projekt_combo.pack(pady=4)

_label(eingabe_frame, "Tätigkeit:")
taetigkeit_var = tk.StringVar()
taetigkeit_combo = ctk.CTkComboBox(eingabe_frame, variable=taetigkeit_var, values=[], width=360)
taetigkeit_combo.pack(pady=4)

# Sobald die Widgets existieren, vorhandene (ggf. schon geladene) Daten anwenden
try:
    _apply_data_sources_to_widgets()
except NameError:
    pass

_label(eingabe_frame, "Bemerkung:")
bemerkung_entry = ctk.CTkEntry(eingabe_frame, width=360, placeholder_text="optional")
bemerkung_entry.pack(pady=4)

_label(eingabe_frame, "Dauer:")

# Breiter Container wie bei den anderen Eingaben (z. B. 360px)
dauer_row = ctk.CTkFrame(eingabe_frame, width=360)
dauer_row.pack(pady=4, fill="x")  # fill='x' sorgt für gleiche Einrückung/Breite

# Innerer Row-Container für die Spinner; linksbündig platzieren
# gleicher linker Start wie CTkEntry/CTkComboBox
FIELD_LEFT_PAD = 30  # bei Bedarf auf 14/16 feinjustieren
dauer_inner = ctk.CTkFrame(dauer_row)
dauer_inner.pack(anchor="w", padx=(FIELD_LEFT_PAD, 0))

hour_var = tk.IntVar(value=0)
minute_var = tk.IntVar(value=0)

def _enforce_minute_steps(*_):
    try:
        m = int(minute_var.get())
        if m not in (0, 15, 30, 45):
            minute_var.set(min((0, 15, 30, 45), key=lambda x: abs(x - m)))
    except Exception:
        minute_var.set(0)

def _enforce_24h(*_):
    try:
        h = int(hour_var.get())
    except Exception:
        h = 0
    if h >= 24:
        hour_var.set(24)
        minute_var.set(0)

# Größere, bequeme Klickfläche: über die Schriftgröße wächst auch die Widget-Höhe
_spin_font = ("Segoe UI", 12)  # gerne anpassen (z. B. 18) für noch größere Buttons

hour_spin = tk.Spinbox(
    dauer_inner, from_=0, to=24, increment=1, wrap=True,
    width=4, textvariable=hour_var, state="readonly", justify="right",
    font=_spin_font, borderwidth=2, relief="ridge"
)
hour_spin.pack(side="left")

ctk.CTkLabel(dauer_inner, text=" : ", font=("Segoe UI", 16)).pack(side="left", padx=6)

minute_spin = tk.Spinbox(
    dauer_inner, values=(0, 15, 30, 45), wrap=True,
    width=4, textvariable=minute_var, state="readonly", justify="right",
    font=_spin_font, borderwidth=2, relief="ridge"
)
minute_spin.pack(side="left")

hour_var.trace_add("write", lambda *_: _enforce_24h())
minute_var.trace_add("write", lambda *_: _enforce_minute_steps())

# --- Serientermin ---
serien_var = tk.BooleanVar(value=False)
serie_frame = ctk.CTkFrame(eingabe_frame)

def _toggle_serie():
    if serien_var.get():
        serie_frame.pack(fill="x", pady=(6, 0))
        # Standard: Serien-Ende an (aktuelles) Startdatum koppeln
        global serie_end_user_changed
        serie_end_user_changed = False
        try:
            serie_end_date.set_date(date_entry.get_date())
        except Exception:
            pass
    else:
        serie_frame.forget()

ctk.CTkCheckBox(
    eingabe_frame,
    text="Serientermin",
    variable=serien_var,
    command=_toggle_serie
).pack(pady=(6, 0), anchor="w")

# Frequenz + Intervall
row1 = ctk.CTkFrame(serie_frame)
freq_var = tk.StringVar(value="Wöchentlich")
freq_combo = ctk.CTkComboBox(
    row1,
    variable=freq_var,
    values=["Wöchentlich"],
    width=160,
    state="readonly"  # Nutzer kann nicht wechseln
)
freq_combo.pack(side="left", padx=6)

ctk.CTkLabel(row1, text="Intervall:").pack(side="left", padx=(12, 0))
interval_entry = ctk.CTkEntry(row1, width=60)
interval_entry.insert(0, "1")
interval_entry.configure(state="disabled")  # fixiert auf 1
interval_entry.pack(side="left", padx=6)

# Wochentage
weekdays_frame = ctk.CTkFrame(serie_frame)
weekdays_frame.pack(fill="x", pady=(6, 0))

weekday_vars = []
_names = ["Mo", "Di", "Mi", "Do", "Fr", "Sa", "So"]
for i, name in enumerate(_names):
    var = tk.BooleanVar(value=False)
    chk = ctk.CTkCheckBox(weekdays_frame, text=name, variable=var)
    # 4 Spalten in der ersten Reihe (0..3), danach zweite Reihe
    chk.grid(row=i // 4, column=i % 4, padx=4, pady=2, sticky="w")
    weekday_vars.append(var)

def _sync_default_weekday():
    """Wähle standardmäßig den Wochentag des Startdatums vor."""
    wd = date_entry.get_date().weekday()  # 0=Mo
    for i, v in enumerate(weekday_vars):
        v.set(i == wd)

def _on_freq_change(*_):
    pass

freq_var.trace_add("write", _on_freq_change)
_on_freq_change()

# Serienende: Enddatum ODER Anzahl
row2 = ctk.CTkFrame(serie_frame)
row2.pack(fill="x", pady=(6, 0))

end_mode_var = tk.StringVar(value="bis_datum")
def _on_end_mode_change(*_):
    global serie_end_user_changed
    if end_mode_var.get() == "bis_datum" and not serie_end_user_changed:
        try:
            serie_end_date.set_date(date_entry.get_date())
        except Exception:
            pass

end_mode_var.trace_add("write", _on_end_mode_change)
ctk.CTkRadioButton(row2, text="Ende am", variable=end_mode_var, value="bis_datum").pack(side="left")
serie_end_date = DateEntry(row2, date_pattern='dd.MM.yyyy', locale='de_DE', width=12)
serie_end_date.set_date(date_entry.get_date())
serie_end_date.pack(side="left", padx=6)

def _on_serie_end_date_selected(_event=None):
    global serie_end_user_changed
    serie_end_user_changed = True

serie_end_date.bind("<<DateEntrySelected>>", _on_serie_end_date_selected)

ctk.CTkRadioButton(row2, text="Anzahl", variable=end_mode_var, value="anzahl").pack(side="left", padx=(12, 0))
serie_count_entry = ctk.CTkEntry(row2, width=60)
serie_count_entry.insert(0, "10")
serie_count_entry.pack(side="left", padx=6)

# Initialzustand: Panel verstecken, Wochentag setzen
_toggle_serie()
_sync_default_weekday()


# ---------- Aktionen ----------
aktionen = ctk.CTkFrame(eingabe_frame)
aktionen.pack(fill="x", pady=(10, 0))

# ===== FINAL OVERRIDE: robust exporters with guaranteed overview =====
def _export_excel_grouped_by_kw_with_summary(filepath: str, df: pd.DataFrame):
    """Blatt 'Export_KW' + Blatt 'Export_Übersicht' (Projekt×Tätigkeit 01..08) mit zweizeiligem Header."""
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

    # Wochenblatt
    df_kw = _insert_kw_separators_and_sums(df)

    # Übersicht mit kompletter Projektliste (falls global 'projekte' existiert)
    all_projects = projekte if 'projekte' in globals() and projekte else None
    df_summary = _build_project_activity_summary_manual(df.copy(), all_projects=all_projects)

    with pd.ExcelWriter(filepath, engine="openpyxl") as writer:
        # Blatt 1: Wochenliste
        df_kw.to_excel(writer, index=False, sheet_name="Export_KW")
        ws1 = writer.book["Export_KW"]
        try:
            _style_header(ws1); _style_body(ws1); _style_sum_and_blank_rows(ws1); _auto_set_column_widths(ws1)
        except Exception:
            pass

        # Dauer-Spalte als [h]:mm (Excel erwartet Tageinheit -> Stunden/24)
        try:
            dauer_col = None
            for c in range(1, ws1.max_column + 1):
                if str(ws1.cell(row=1, column=c).value).strip() == "Dauer":
                    dauer_col = c
                    break
            if dauer_col:
                for r in range(2, ws1.max_row + 1):
                    val = ws1.cell(row=r, column=dauer_col).value
                    if isinstance(val, (int, float)):
                        ws1.cell(row=r, column=dauer_col).value = float(val) / 24.0
                        ws1.cell(row=r, column=dauer_col).number_format = "[h]:mm"
        except Exception:
            pass

        # Blatt 2: Übersicht (mit 2-zeiligem Header)
        sheet_name = "Export_Übersicht"
        df_summary.to_excel(writer, index=False, sheet_name=sheet_name)
        ws2 = writer.book[sheet_name]
        try:
            _style_header(ws2); _style_body(ws2); _auto_set_column_widths(ws2)
        except Exception:
            pass

        # Zweizeiliger Header bauen:
        #  1. Zeile: A1 leer, B1..last: "Tätigkeiten" (Merge)
        #  2. Zeile: A2 "Projekte", B2..last Codes/∑ (schreibt Pandas bereits)
        last_col = ws2.max_column
        ws2.insert_rows(1, amount=1)
        ws2.cell(row=1, column=2, value="Tätigkeiten")
        ws2.merge_cells(start_row=1, start_column=2, end_row=1, end_column=last_col)

        # --- Nur "Tätigkeiten" (B1..merged) und "Projekte" (A2) blau, Rest NICHT blau ---
        blue = PatternFill("solid", fgColor="4F81BD")
        white_font = Font(color="FFFFFF", bold=True)

        # "Tätigkeiten" (Merged-Header B1..last) – Fill und weiße Schrift am Startcell setzen
        ws2.cell(row=1, column=2).fill = blue
        ws2.cell(row=1, column=2).font = white_font

        # "Projekte" (A2) – Fill und weiße Schrift
        ws2.cell(row=2, column=1).fill = blue
        ws2.cell(row=2, column=1).font = white_font

        # --- Summe-Spalte (letzte Spalte): Linie bis ganz oben, Einträge fett, Kopf NICHT gelb ---
        last_col = ws2.max_column
        last_row = ws2.max_row
        thick_left = Side(border_style="medium", color="000000")
        for r in range(1, last_row + 1):
            cell = ws2.cell(row=r, column=last_col)
            # durchgezogene Linie links an der Summe-Spalte
            cell.border = Border(left=thick_left)

        # Einträge in der Summe-Spalte fett (ab Datenzeile = 3; Kopfzeile A2.. ist 2)
        bold = Font(bold=True)
        for r in range(2, last_row + 1):
            ws2.cell(row=r, column=last_col).font = bold

        # Gelb-Schattierung der Summe-Spalte NUR für Daten- und Summenzeilen (ab Zeile 3),
        # NICHT in der "Tätigkeiten"-Zeile (1) und NICHT in der Kopfzeile (2)
        shaded = PatternFill("solid", fgColor="FFF2CC")
        for r in range(3, last_row + 1):
            ws2.cell(row=r, column=last_col).fill = shaded

        right = Alignment(horizontal="right", vertical="center")
        left  = Alignment(horizontal="left",  vertical="center")
        center = Alignment(horizontal="center", vertical="center")
        bold = Font(bold=True)
        shaded = PatternFill("solid", fgColor="FFF2CC")

        ws2.cell(row=2, column=1, value="Projekte").font = bold
        ws2.cell(row=2, column=1).alignment = left
        ws2.cell(row=1, column=2).alignment = center

        # Rechtsbündige Spaltenüberschriften (Codes + ∑)
        for c in range(2, last_col + 1):
            ws2.cell(row=2, column=c).alignment = right
            ws2.cell(row=2, column=c).font = bold

        # Ausrichtung der Werte
        for r in range(3, ws2.max_row + 1):
            ws2.cell(row=r, column=1).alignment = left
            for c in range(2, last_col + 1):
                ws2.cell(row=r, column=c).alignment = right

        # Werte in Übersicht als [h]:mm (ab Zeile 3, Spalten 2..last)
        try:
            for r in range(3, ws2.max_row + 1):
                for c in range(2, ws2.max_column + 1):
                    val = ws2.cell(row=r, column=c).value
                    if isinstance(val, (int, float)):
                        ws2.cell(row=r, column=c).value = float(val) / 24.0
                        ws2.cell(row=r, column=c).number_format = "[h]:mm"
        except Exception:
            pass
        

        # Letzte Zeile + letzte Spalte hervorheben
        last_row = ws2.max_row
        for c in range(1, last_col + 1):
            cell = ws2.cell(row=last_row, column=c)
            cell.font = bold
            cell.fill = shaded

        for r in range(1, last_row + 1):
            cell = ws2.cell(row=r, column=last_col)
            if r > 1:
                cell.fill = shaded
            if r in (1, last_row):
                cell.font = bold
            cell.alignment = right

def _export_pdf_grouped_by_kw_with_summary(filepath: str, df: pd.DataFrame, title=None, subtitle=None):
    """Seite 1–n: Wochenliste; danach PageBreak + Übersicht (Projekt×Tätigkeit 01..08) mit zweizeiligem Header."""
    from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, PageBreak
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib import colors
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    import os

    base_font = "Helvetica"; bold_font = "Helvetica-Bold"
    try:
        for pth, name in [
            ("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", "DejaVu"),
            ("/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf", "DejaVu-Bold"),
        ]:
            if os.path.exists(pth):
                pdfmetrics.registerFont(TTFont(name, pth))
        pdfmetrics.getFont("DejaVu"); base_font = "DejaVu"
        pdfmetrics.getFont("DejaVu-Bold"); bold_font = "DejaVu-Bold"
    except Exception:
        pass

    # Seite 1: Wochenliste
    _taet_col = _find_taet_col(df)
    if _taet_col is None:
        raise KeyError("Spalte für Tätigkeit nicht gefunden (Tätigkeit/Taetigkeit)")
    header_cols = ["Tag", "Datum", "KW", "Projekt", "Tätigkeit", "Bemerkung", "Dauer"]
    df = df[["Tag", "Datum", "KW", "Projekt", _taet_col, "Bemerkung", "Dauer"]].copy()
    df_kw = _insert_kw_separators_and_sums(df)

    styles = getSampleStyleSheet()
    body = ParagraphStyle("body", parent=styles["Normal"], fontName=base_font, fontSize=8, leading=10)
    head = ParagraphStyle("head", parent=styles["Normal"], fontName=bold_font, fontSize=11, leading=14)
    sub  = ParagraphStyle("sub", parent=styles["Normal"], fontName=base_font, fontSize=9, textColor=colors.grey)

    def wrap(x):
        s = "" if (x is None) else str(x)
        return Paragraph(s.replace("\n", "<br/>"), body)

    data_page1 = [header_cols]
    taet_idx = df_kw.columns.get_loc(df_kw.columns[4])
    for _, r in df_kw.iterrows():
        is_sum = isinstance(r["Projekt"], str) and "Summe KW" in r["Projekt"]
        data_page1.append([
            r["Tag"] if not is_sum else "",
            r["Datum"] if not is_sum else "",
            r["KW"],
            r["Projekt"],
            "" if is_sum else wrap(r.iloc[taet_idx]),
            "" if is_sum else wrap(r["Bemerkung"]),
            _fmt_hm(r["Dauer"]),
        ])

    col_widths_page1 = [60, 60, 30, 170, 220, 220, 50]
    table1 = Table(data_page1, colWidths=col_widths_page1, repeatRows=1)
    style_cmds1 = [
        ("FONTNAME", (0, 0), (-1, 0), bold_font),
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#4F81BD")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTSIZE", (0, 0), (-1, 0), 9),
        ("FONTSIZE", (0, 1), (-1, -1), 8),
        ("ALIGN", (2, 1), (2, -1), "CENTER"),
        ("ALIGN", (6, 1), (6, -1), "RIGHT"),
        ("VALIGN", (0, 1), (-1, -1), "TOP"),
        ("GRID", (0, 0), (-1, -1), 0.25, colors.black),
        ("TOPPADDING", (0, 0), (-1, -1), 3),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
    ]
    sum_bg = colors.HexColor("#FFF2CC")
    for i, row in enumerate(data_page1[1:], start=1):
        if isinstance(row[3], str) and "Summe KW" in row[3]:
            style_cmds1 += [
                ("BACKGROUND", (0, i), (-1, i), sum_bg),
                ("FONTNAME", (0, i), (-1, i), bold_font),
            ]
    table1.setStyle(TableStyle(style_cmds1))

    # Seite 2: Übersicht (Nullraster + manuelles Aufsummieren)
    all_projects = projekte if 'projekte' in globals() and projekte else None
    df_summary = _build_project_activity_summary_manual(df.rename(columns={df.columns[4]: "Tätigkeit"}), all_projects=all_projects)

    # Zweizeiliger Header
    header2 = list(df_summary.columns)            # ["Projekt", "01".."08", "∑"]
    data_page2 = []
    data_page2.append([""] + ["Tätigkeiten"] + [""] * (len(header2) - 2))  # Zeile 1
    data_page2.append(["Projekte"] + header2[1:])                           # Zeile 2

    for _, row in df_summary.iterrows():
        row_out = [row.iloc[0]]
        for v in row.iloc[1:]:
            try:
                row_out.append(_fmt_hm(v))
            except Exception:
                row_out.append(str(v))
        data_page2.append(row_out)

    first_w = 210
    other_w = 42
    col_widths_page2 = [first_w] + [other_w] * (len(header2) - 1)

    table2 = Table(data_page2, colWidths=col_widths_page2, repeatRows=2)
    style_cmds2 = [
        # "Tätigkeiten" – zusammengefasst über Codes+∑ (Zeile 0, Spalten 1..-1)
        ("SPAN", (1, 0), (-1, 0)),
        ("BACKGROUND", (1, 0), (-1, 0), colors.HexColor("#4F81BD")),
        ("TEXTCOLOR", (1, 0), (-1, 0), colors.white),
        ("ALIGN", (1, 0), (-1, 0), "CENTER"),

        # "Projekte" – nur Zelle (0,1) blau/weiß/fett
        ("BACKGROUND", (0, 1), (0, 1), colors.HexColor("#4F81BD")),
        ("TEXTCOLOR", (0, 1), (0, 1), colors.white),
        ("FONTNAME", (0, 1), (0, 1), bold_font),

        # Kopfzeile (Zeile 1) Schriftgrad, Codes/∑ rechtsbündig, aber NICHT blau
        ("FONTNAME", (1, 1), (-1, 1), bold_font),
        ("FONTSIZE", (0, 1), (-1, 1), 9),
        ("ALIGN", (1, 1), (-1, 1), "RIGHT"),

        # Werte: erste Spalte links, Rest rechts
        ("ALIGN", (0, 0), (0, -1), "LEFT"),
        ("ALIGN", (1, 2), (-1, -1), "RIGHT"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),

        # Gitter
        ("GRID", (0, 0), (-1, -1), 0.25, colors.black),

        # Kompaktes Padding für Einseiten-Druck
        ("TOPPADDING", (0, 0), (-1, -1), 2),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 2),

        # Summe-Spalte: gelb AB Zeile 2 (keine Färbung in Tätigkeiten-Zeile (0) und Kopfzeile (1))
        ("BACKGROUND", (-1, 2), (-1, -1), colors.HexColor("#FFF2CC")),
        # Summe-Spalte: fett inkl. Kopf-∑ (Zeile 1)
        ("FONTNAME", (-1, 1), (-1, -1), bold_font),

        # Durchgezogene Linie links der Summe-Spalte – bis ganz nach oben
        ("LINEBEFORE", (-1, 0), (-1, -1), 1, colors.black),

        ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#FFF2CC")),  # Summenzeile (ganz unten) gelb
        ("FONTNAME",   (0, -1), (-1, -1), bold_font),  
    ]
    table2.setStyle(TableStyle(style_cmds2))


    # Dokument aufbauen
    doc = SimpleDocTemplate(
        filepath, pagesize=landscape(A4),
        leftMargin=12, rightMargin=12, topMargin=16, bottomMargin=16
    )
    def _footer(canvas, _doc):
        canvas.setFont(base_font, 8)
        canvas.drawRightString(_doc.pagesize[0] - 18, 12, f"Seite {_doc.page}")

    story = []
    if title: story.append(Paragraph(title, head))
    if subtitle: story.append(Paragraph(subtitle, sub))
    if title or subtitle: story.append(Spacer(0, 6))
    story.append(table1)
    story.append(PageBreak())
    story.append(Paragraph("Übersicht: Projekt × Tätigkeit (01–08)", head))
    story.append(Spacer(0, 20))   # mehr Abstand vor der Tabelle
    story.append(table2)

    doc.build(story, onFirstPage=_footer, onLaterPages=_footer)

# Export-Dialog 
def export_dialog():
    export_window = ctk.CTkToplevel(root)
    export_window.title("Daten exportieren")
    export_window.geometry("320x240")
    export_window.lift(); export_window.focus_force()
    export_window.after(20, export_window.lift)

    ctk.CTkLabel(export_window, text="Format wählen:").pack(pady=(12, 0))
    format_var = tk.StringVar(value="Excel")
    ctk.CTkComboBox(export_window, variable=format_var, values=["Excel", "PDF"], width=220).pack(pady=6)

    ctk.CTkLabel(export_window, text="Bereich wählen:").pack(pady=(8, 0))
    bereich_var = tk.StringVar(value="Alle Daten")
    ctk.CTkComboBox(export_window, variable=bereich_var, values=["Aktueller Monat", "Alle Daten"], width=220).pack(pady=6)

    def do_export():
        try:
            df = _canonize_columns(df)
            df["Datum_dt"] = pd.to_datetime(df["Datum"], format="%d.%m.%Y", errors="coerce")
            df = df.dropna(subset=["Datum_dt"])
            if bereich_var.get() == "Aktueller Monat":
                month = datetime.now().strftime("%m.%Y")
                df = df[df["Datum"].str.endswith(month)]

            iso = df["Datum_dt"].dt.isocalendar()
            df["ISO_Jahr"] = iso["year"].astype(int)
            df["ISO_KW"] = iso["week"].astype(int)
            df = df.sort_values(["ISO_Jahr", "ISO_KW", "Datum_dt"])
            df = df.drop(columns=["Datum_dt"])

            file = os.path.join(
                os.getcwd(),
                f"Export_{datetime.now().strftime('%Y%m%d_%H%M%S')}{'.xlsx' if format_var.get() == 'Excel' else '.pdf'}"
            )

            if format_var.get() == "Excel":
                _export_excel_grouped_by_kw_with_summary(file, df)
            else:
                _export_pdf_grouped_by_kw_with_summary(file, df)

            export_window.destroy()
            messagebox.showinfo("Export", f"Datei erfolgreich gespeichert:\n{file}")
        except Exception as e:
            messagebox.showerror("Fehler beim Export", str(e))

    ctk.CTkButton(export_window, text="Exportieren", command=do_export).pack(pady=12)


def save_entry(clear_fields: bool = False):
    """Speichert Einträge (Mo-Fr) für den gewählten Zeitraum.
       clear_fields=True -> Eingabefelder nach dem Speichern leeren.
    """
    global eintrag_zum_ersetzen, end_date_user_changed
    try:
        start_date = date_entry.get_date()
        try:
            h = int(hour_var.get() or 0)
        except Exception:
            h = 0
        try:
            m = int(minute_var.get() or 0)
        except Exception:
            m = 0

        if h == 24 and m > 0:
            m = 0
            minute_var.set(0)

        if h == 0 and m == 0:
            messagebox.showwarning("Hinweis", "Bitte Dauer angeben.")
            return

        dauer = h + m / 60.0

        # Bearbeitungsmodus: genau eine Zeile (nur Startdatum)
        edit_mode = (eintrag_zum_ersetzen is not None)
        if edit_mode:
            end_date = start_date  # erzwinge 1 Tag beim Bearbeiten

        # --- Erzeugung der Tage (Serienmodus oder Standard) ---
        eintraege = []
        tage = []

        if serien_var.get() and not edit_mode:
            # Serientermin aktiv
            try:
                interval = max(1, int(interval_entry.get()))
            except Exception:
                interval = 1

            if end_mode_var.get() == "anzahl":
                try:
                    max_count = max(1, int(serie_count_entry.get()))
                except Exception:
                    max_count = 10
                end_by_date = None
            else:
                end_by_date = serie_end_date.get_date()
                max_count = None

            def add_if_workday(d):
                # Wochenenden gelten ebenfalls als Arbeitstage -> immer übernehmen
                tage.append(d)

            if freq_var.get() == "Täglich":
                cur = start_date
                c = 0
                while True:
                    if max_count is not None and c >= max_count: break
                    if end_by_date is not None and cur > end_by_date: break
                    add_if_workday(cur); c += 1
                    cur = cur + timedelta(days=interval)

            elif freq_var.get() == "Wöchentlich":
                selected_wd = [i for i, v in enumerate(weekday_vars) if v.get()]
                if not selected_wd:
                    selected_wd = [start_date.weekday()]
                # Robust: Tag-für-Tag durch den Zeitraum laufen (kein Abbruch am Monatsende)
                anchor_monday = start_date - timedelta(days=start_date.weekday())
                cur = start_date
                while True:
                    if end_by_date is not None and cur > end_by_date:
                        break
                    if cur.weekday() in selected_wd:
                        weeks_since_anchor = ((cur - anchor_monday).days) // 7
                        if (weeks_since_anchor % interval) == 0:
                            add_if_workday(cur)
                            if max_count is not None and len(tage) >= max_count:
                                break
                    cur = cur + timedelta(days=1)


            elif freq_var.get() == "Monatlich":
                cur = start_date
                c = 0
                while True:
                    if max_count is not None and c >= max_count: break
                    if end_by_date is not None and cur > end_by_date: break
                    add_if_workday(cur); c += 1
                    cur = cur + relativedelta(months=+interval)

            else:  # Jährlich
                cur = start_date
                c = 0
                while True:
                    if max_count is not None and c >= max_count: break
                    if end_by_date is not None and cur > end_by_date: break
                    add_if_workday(cur); c += 1
                    cur = cur + relativedelta(years=+interval)

        else:
            # Standard: Bereich Start..Ende (Werktage)
            tage = [start_date]

        # Einträge erzeugen
        for tag_datum in tage:
            eintraege.append({
                "Tag": tag_datum.strftime("%A"),
                "Datum": tag_datum.strftime("%d.%m.%Y"),
                "KW": tag_datum.strftime("%V"),
                "Projekt": projekt_var.get(),
                "Tätigkeit": taetigkeit_var.get(),
                "Bemerkung": bemerkung_entry.get(),
                "Dauer": dauer
            })

        if not eintraege:
            messagebox.showinfo("Hinweis", "Keine Einträge im gewählten Zeitraum.")
            return

        neuer_eintrag = pd.DataFrame(eintraege)

        if os.path.exists(excel_path):
            df_alt = pd.read_excel(excel_path, sheet_name="Erfassung")

            df_alt = _canonize_columns(df_alt)
            # Vorherigen Eintrag ersetzen?
            if eintrag_zum_ersetzen:
                # Werte aus der selektierten Treeview-Zeile normalisieren
                sel_tag, sel_datum, sel_kw, sel_proj, sel_taet, sel_bem, sel_dauer = eintrag_zum_ersetzen

                def _s(x):
                    return "" if x is None or (isinstance(x, float) and pd.isna(x)) else str(x).strip()

                def _num(x):
                    try:
                        return float(str(x).replace(",", "."))
                    except Exception:
                        return float("nan")

                # Vergleichs-Serien im DataFrame normalisieren
                cmp = df_alt.copy()
                cmp["Tag__"]        = cmp["Tag"].astype(str).str.strip()
                cmp["Datum__"]      = cmp["Datum"].astype(str).str.strip()
                cmp["KW__"]         = cmp["KW"].astype(str).str.strip()
                cmp["Projekt__"]    = cmp["Projekt"].astype(str).str.strip()
                # Spaltenname 'Tätigkeit' robust ermitteln (Umlaute/Encodings).
                _taet_col = (
                    'Tätigkeit' if 'Tätigkeit' in cmp.columns else (
                    'Tätigkeit' if 'Tätigkeit' in cmp.columns else (
                    'Taetigkeit' if 'Taetigkeit' in cmp.columns else None))
                )
                if _taet_col is None:
                    raise KeyError("Spalte für Tätigkeit nicht gefunden (Tätigkeit/Tätigkeit/Taetigkeit)")
                cmp["Tätigkeit__"]  = cmp[_taet_col].astype(str).str.strip()
                cmp["Bemerkung__"]  = cmp["Bemerkung"].astype(str).fillna("").str.strip()
                cmp["Dauer__"]      = pd.to_numeric(cmp["Dauer"], errors="coerce")

                # Selektionswerte normalisieren
                sel = {
                    "Tag__": _s(sel_tag),
                    "Datum__": _s(sel_datum),
                    "KW__": _s(sel_kw),
                    "Projekt__": _s(sel_proj),
                    "Tätigkeit__": _s(sel_taet),
                    "Bemerkung__": _s(sel_bem),
                "Dauer__": _num(sel_dauer),
                }

                mask = (
                    (cmp["Tag__"] == sel["Tag__"]) &
                    (cmp["Datum__"] == sel["Datum__"]) &
                    (cmp["KW__"] == sel["KW__"]) &
                    (cmp["Projekt__"] == sel["Projekt__"]) &
                    (cmp["Tätigkeit__"] == sel["Tätigkeit__"]) &
                    (cmp["Bemerkung__"] == sel["Bemerkung__"]) &
                    (cmp["Dauer__"] == sel["Dauer__"])
                )

                # alte Zeile entfernen, dann neue anhängen
                df_alt = df_alt.loc[~mask].copy()

                eintrag_zum_ersetzen = None  # Reset Edit-Modus

            df_neu = pd.concat([df_alt, neuer_eintrag], ignore_index=True)

            # Speichern + Styling/KW-Blatt
            with pd.ExcelWriter(excel_path, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
                df_neu.to_excel(writer, sheet_name="Erfassung", index=False)
            try:
                _style_erfassung_and_build_kw_sheet(excel_path)
            except Exception:
                pass

            messagebox.showinfo("Gespeichert", "Eintrag wurde gespeichert.")
            load_day_entries()
        else:
            messagebox.showerror("Fehler", "Excel-Datei nicht gefunden.")

        if clear_fields:
            bemerkung_entry.delete(0, tk.END)
            hour_var.set(0); minute_var.set(0)
            taetigkeit_var.set("")

            # Projekt auch leeren
            try:
                projekt_var.set("")
            except Exception:
                pass
            try:
                projekt_combo.set("")  # falls du eine Combobox-Instanz hast
            except Exception:
                pass

    except ValueError:
        messagebox.showerror("Fehler", "Ungültige Zahl bei 'Dauer'.")
    except Exception as e:
        messagebox.showerror("Fehler", str(e))


# --- Aktionen-Buttons (Layout aktualisiert) ---
BUTTON_WIDTH = 180

# Rahmen in gleicher Breite/Einrückung wie die Eingabefelder (360) und links bündig
actions_row = ctk.CTkFrame(aktionen, width=360)
actions_row.pack(pady=(8, 0), anchor="w")  # << anchor="w" statt fill='x' für gleiche Startkante

# Zwei Speicher-Buttons nebeneinander, linksbündig
btn_save_keep = ctk.CTkButton(
    actions_row, text="💾 Speichern (behalten)", width=175,
    command=lambda: save_entry(clear_fields=False)
)
btn_save_keep.pack(side="left")

btn_save_clear = ctk.CTkButton(
    actions_row, text="💾 Speichern & leeren", width=175,
    command=lambda: save_entry(clear_fields=True)
)
btn_save_clear.pack(side="left", padx=(8, 0))

# Löschen-Buttons linksbündig, gleiche Breite wie Eingabefelder
btn_delete_sel = ctk.CTkButton(aktionen, text="🗑️ Auswahl löschen", width=360, command=lambda: delete_selected())
btn_delete_sel.pack(pady=(6, 0), anchor="w")

btn_delete_range = ctk.CTkButton(aktionen, text="🗑️ Bereich löschen…", width=360, command=lambda: delete_range_dialog())
btn_delete_range.pack(pady=(6, 0), anchor="w")

# Export-Button direkt darunter, ebenfalls linksbündig und gleiche Breite
btn_export = ctk.CTkButton(aktionen, text="📤 Exportieren", width=360, command=export_dialog)
btn_export.pack(pady=(6, 10), anchor="w")


# ---------- Filter ----------
filter_frame = ctk.CTkFrame(right)
filter_frame.pack(fill="x", padx=10, pady=(10, 0))

ctk.CTkLabel(filter_frame, text="Filter:").pack(side="left", padx=(6, 4))
filter_entry = ctk.CTkEntry(filter_frame, placeholder_text="Projekt / Tätigkeit / Bemerkung", width=260)
filter_entry.pack(side="left", padx=(0, 8))
filter_entry.bind("<Return>", lambda e: apply_filter())
ctk.CTkButton(filter_frame, text="Filtern", width=90, command=lambda: apply_filter()).pack(side="left", padx=(0, 8))

# ---------- TreeView + Scroll ----------
ctk.CTkLabel(right, text="").pack(pady=(6, 0))

scrollbar = ttk.Scrollbar(right, orient="vertical")
scrollbar.pack(side="right", fill="y")

columns = ("Tag", "Datum", "KW", "Projekt", "Tätigkeit", "Bemerkung", "Dauer")
day_tree = ttk.Treeview(right, columns=columns, show="headings", yscrollcommand=scrollbar.set, selectmode="browse")
root.after(0, lambda: _apply_treeview_theme())

default_widths = {"Tag": 106, "Datum": 101, "KW": 65, "Projekt": 177, "Tätigkeit": 459, "Bemerkung": 305, "Dauer": 87}
for col in columns:
    day_tree.heading(col, text=col, anchor="w")
    day_tree.column(col, width=default_widths.get(col, 150), anchor="w")

settings_path = "spaltenbreiten.json"

# Spaltenbreiten laden
if os.path.exists(settings_path):
    try:
        with open(settings_path, 'r', encoding="utf-8") as f:
            widths = json.load(f)
            for col, w in widths.items():
                if col in columns:
                    day_tree.column(col, width=int(w))
    except Exception as e:
        print("Fehler beim Laden der Spaltenbreiten:", e)

scrollbar.config(command=day_tree.yview)
day_tree.pack(fill="both", expand=True, padx=6, pady=6)

# Summenlabel
summe_label = ctk.CTkLabel(right, text="Gesamtstunden: 0.00", anchor="e")
summe_label.pack(anchor="e", padx=12, pady=(0, 10))

# Kontextmenü
menu = tk.Menu(root, tearoff=0)
menu.add_command(label="Löschen", command=lambda: delete_selected())
menu.add_command(label="Bearbeiten", command=lambda: edit_selected())

def show_context_menu(event):
    row = day_tree.identify_row(event.y)
    if row:
        day_tree.selection_set(row)
        menu.post(event.x_root, event.y_root)

day_tree.bind("<Button-3>", show_context_menu)

# ---------- Funktionen ----------

def apply_filter():
    load_day_entries()

def _read_erfassung_df():
    df = pd.read_excel(excel_path, sheet_name="Erfassung")
    df = _canonize_columns(df)
    # Nur valide Datensätze (ohne Summenzeilen/Leerspalten) zeigen
    df["Datum_dt"] = pd.to_datetime(df["Datum"], format="%d.%m.%Y", errors="coerce")
    df = df.dropna(subset=["Datum_dt"]).copy()
    return df

# --- Treeview-Theme anwenden (Light/Dark) ---
def _apply_treeview_theme():
    import tkinter.ttk as ttk
    mode = ctk.get_appearance_mode()  # "Dark" oder "Light"

    style = ttk.Style()
    # "clam" erlaubt zuverlässige Farb-Overrides für Heading/Background auf allen Plattformen
    try:
        style.theme_use("clam")
    except Exception:
        pass

    if mode == "Dark":
        bg = "#1f2937"       # Zeilenhintergrund (grau-800)
        fg = "#e5e7eb"       # Schrift (grau-200)
        row_alt = "#111827"  # noch dunkler
        head_bg = "#374151"  # Header
        head_fg = "#e5e7eb"
        sel_bg = "#1f6aa5"   # Auswahl
        sel_fg = "#ffffff"
    else:
        bg = "#ffffff"
        fg = "#111827"
        row_alt = "#f5f7fa"
        head_bg = "#e5e7eb"
        head_fg = "#111827"
        sel_bg = "#1f6aa5"
        sel_fg = "#ffffff"

    # Grundstil
    style.configure(
        "Treeview",
        background=bg,
        foreground=fg,
        fieldbackground=bg,
        bordercolor=bg,
        rowheight=26
    )
    style.map(
        "Treeview",
        background=[("selected", sel_bg)],
        foreground=[("selected", sel_fg)]
    )

    # Header
    style.configure("Treeview.Heading", background=head_bg, foreground=head_fg, relief="flat")
    style.map("Treeview.Heading", background=[("active", head_bg)])

    # existierende Zeilen einfärben (falls schon Daten da sind)
    try:
        day_tree.tag_configure("odd",  background=row_alt, foreground=fg)
        day_tree.tag_configure("even", background=bg,      foreground=fg)
        for i, iid in enumerate(day_tree.get_children()):
            day_tree.item(iid, tags=("odd" if i % 2 else "even",))
    except Exception:
        pass

def load_day_entries():
    try:
        selected_date = date_entry.get_date()
    except Exception:
        selected_date = datetime.today()
    mode = ansicht_var.get()

    try:
        df = _read_erfassung_df()

        if mode == "Tagesansicht":
            f = selected_date.strftime("%d.%m.%Y")
            df_filtered = df[df["Datum"] == f]
        elif mode == "Wochenansicht":
            iso = df["Datum_dt"].dt.isocalendar()
            df["ISO_Jahr"] = iso["year"].astype(int)
            df["ISO_KW"] = iso["week"].astype(int)
            sel_iso = selected_date.isocalendar()
            df_filtered = df[(df["ISO_Jahr"] == sel_iso.year) & (df["ISO_KW"] == sel_iso.week)]
        elif mode == "Monatsansicht":
            month = selected_date.strftime("%m.%Y")
            df_filtered = df[df["Datum"].str.endswith(month)]
        elif mode == "Jahresansicht":
            year = selected_date.strftime(".%Y")
            df_filtered = df[df["Datum"].str.endswith(year)]
        else:
            df_filtered = df

        if filter_entry.get():
            keyword = filter_entry.get().lower()
            for col in ["Projekt", "Tätigkeit", "Bemerkung"]:
                df_filtered[col] = df_filtered[col].astype(str)
            df_filtered = df_filtered[
                df_filtered["Projekt"].str.lower().str.contains(keyword) |
                df_filtered["Tätigkeit"].str.lower().str.contains(keyword) |
                df_filtered["Bemerkung"].str.lower().str.contains(keyword)
            ]

        df_filtered = df_filtered.sort_values("Datum_dt")
        # Tree leeren & befüllen
        day_tree.delete(*day_tree.get_children())
        odd = True
        for _, row in df_filtered.iterrows():
            item = day_tree.insert("", "end", values=(row["Tag"], row["Datum"], row["KW"],
                                                      row["Projekt"], row["Tätigkeit"],
                                                      row["Bemerkung"], row["Dauer"]))
            day_tree.item(item, tags=("odd",) if odd else ("even",))
            odd = not odd

        apply_zebra_rows()

        # Summenanzeige
        stunden_summe = df_filtered["Dauer"].sum() if not df_filtered.empty else 0.0
        summe_label.configure(text=f"Gesamtstunden: {stunden_summe:.2f}")
    except Exception as e:
        print("Fehler beim Laden der Daten:", e)
    
    _apply_treeview_theme()

def apply_zebra_rows():
    style = ttk.Style()
    current_mode = ctk.get_appearance_mode()
    if current_mode == "Dark":
        day_tree.tag_configure("odd", background="#272b2e")
        day_tree.tag_configure("even", background="#222628")
    else:
        day_tree.tag_configure("odd", background="white")
        day_tree.tag_configure("even", background="#f6f6f6")

def delete_selected():
    iids = day_tree.selection()
    if not iids:
        messagebox.showinfo("Löschen", "Bitte mind. einen Eintrag auswählen.")
        return
    if not messagebox.askyesno("Löschen", f"{len(iids)} ausgewählte(n) Eintrag/Einträge löschen?"):
        return

    try:
        # Excel einlesen & Spalten vereinheitlichen
        df_alt = pd.read_excel(excel_path, sheet_name="Erfassung")
        df_alt = _canonize_columns(df_alt)

        # Vergleichs-DF mit normierten Spalten
        cmp = df_alt.copy()
        cmp["Tag__"]        = cmp["Tag"].astype(str).str.strip()
        cmp["Datum__"]      = cmp["Datum"].astype(str).str.strip()
        cmp["KW__"]         = cmp["KW"].astype(str).str.strip()
        cmp["Projekt__"]    = cmp["Projekt"].astype(str).str.strip()
        taet_col = "Tätigkeit"  # _canonize_columns sorgt dafür
        cmp["Tätigkeit__"]  = cmp[taet_col].astype(str).str.strip()
        cmp["Bemerkung__"]  = cmp["Bemerkung"].astype(str).fillna("").str.strip()
        cmp["Dauer__"]      = pd.to_numeric(cmp["Dauer"], errors="coerce")

        def _s(x):
            return "" if x is None or (isinstance(x, float) and pd.isna(x)) else str(x).strip()
        def _num(x):
            try:
                return float(str(x).replace(",", "."))
            except Exception:
                return float("nan")

        # Alle selektierten Zeilen zusammenstellen und im DF entfernen
        mask_all = pd.Series(False, index=cmp.index)
        for iid in iids:
            v = day_tree.item(iid, "values")
            sel = {
                "Tag__":        _s(v[0]),
                "Datum__":      _s(v[1]),
                "KW__":         _s(v[2]),
                "Projekt__":    _s(v[3]),
                "Tätigkeit__":  _s(v[4]),
                "Bemerkung__":  _s(v[5]),
                "Dauer__":      _num(v[6]),
            }
            mask = (
                (cmp["Tag__"] == sel["Tag__"]) &
                (cmp["Datum__"] == sel["Datum__"]) &
                (cmp["KW__"] == sel["KW__"]) &
                (cmp["Projekt__"] == sel["Projekt__"]) &
                (cmp["Tätigkeit__"] == sel["Tätigkeit__"]) &
                (cmp["Bemerkung__"] == sel["Bemerkung__"]) &
                (cmp["Dauer__"] == sel["Dauer__"])
            )
            mask_all = mask_all | mask

        df_neu = df_alt.loc[~mask_all].copy()

        # Zurückschreiben + Styling
        with pd.ExcelWriter(excel_path, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
            df_neu.to_excel(writer, sheet_name="Erfassung", index=False)
        try:
            _style_erfassung_and_build_kw_sheet(excel_path)
        except Exception:
            pass

        # UI aktualisieren
        load_day_entries()

    except Exception as e:
        messagebox.showerror("Fehler", str(e))


def delete_range_dialog():
    dlg = ctk.CTkToplevel(root)
    dlg.title("Bereich löschen")
    dlg.geometry("360x280")
    dlg.lift(); dlg.focus_force()

    ctk.CTkLabel(dlg, text="Ebene:").pack(pady=(12, 4), anchor="w", padx=12)
    ebene_var = tk.StringVar(value="Tag")
    ctk.CTkComboBox(dlg, variable=ebene_var, values=["Tag", "Woche", "Monat", "Jahr"], width=220).pack(padx=12, anchor="w")

    ctk.CTkLabel(dlg, text="Von (TT.MM.JJJJ):").pack(pady=(12, 4), anchor="w", padx=12)
    von_entry = ctk.CTkEntry(dlg, width=220, placeholder_text="z. B. 01.01.2025"); von_entry.pack(padx=12, anchor="w")

    ctk.CTkLabel(dlg, text="Bis (TT.MM.JJJJ):").pack(pady=(12, 4), anchor="w", padx=12)
    bis_entry = ctk.CTkEntry(dlg, width=220, placeholder_text="z. B. 31.12.2025"); bis_entry.pack(padx=12, anchor="w")

    def _normalize_span(level: str, d1: date, d2: date) -> tuple[date, date]:
        if d2 < d1: d1, d2 = d2, d1
        if level == "Woche":
            d1 = _start_of_week(d1); d2 = _end_of_week(d2)
        elif level == "Monat":
            d1 = _start_of_month(d1); d2 = _end_of_month(d2)
        elif level == "Jahr":
            d1 = _start_of_year(d1);  d2 = _end_of_year(d2)
        return d1, d2

    def _do_delete():
        try:
            d1 = _parse_dt_str(von_entry.get())
            d2 = _parse_dt_str(bis_entry.get())
        except Exception:
            messagebox.showerror("Fehler", "Bitte Datum im Format TT.MM.JJJJ eingeben.")
            return

        d1, d2 = _normalize_span(ebene_var.get(), d1, d2)
        if not messagebox.askyesno("Löschen", f"Einträge von {d1.strftime('%d.%m.%Y')} bis {d2.strftime('%d.%m.%Y')} löschen?"):
            return

        try:
            # Excel lesen
            df = pd.read_excel(excel_path, sheet_name="Erfassung")
            df = _canonize_columns(df)
            df["Datum_dt"] = pd.to_datetime(df["Datum"], format="%d.%m.%Y", errors="coerce")

            # Bereich entfernen (inkl.)
            mask_keep = ~((df["Datum_dt"].dt.date >= d1) & (df["Datum_dt"].dt.date <= d2))
            df_new = df.loc[mask_keep].drop(columns=["Datum_dt"])

            # Zurückschreiben + Styling
            with pd.ExcelWriter(excel_path, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
                df_new.to_excel(writer, sheet_name="Erfassung", index=False)
            try:
                _style_erfassung_and_build_kw_sheet(excel_path)
            except Exception:
                pass

            # UI aktualisieren
            load_day_entries()

            messagebox.showinfo("Löschen", "Einträge im gewählten Bereich wurden gelöscht.")
            dlg.destroy()
        except Exception as e:
            messagebox.showerror("Fehler", str(e))

    btn_row = ctk.CTkFrame(dlg); btn_row.pack(pady=16)
    ctk.CTkButton(btn_row, text="Löschen", command=_do_delete, width=120).pack(side="left", padx=6)
    ctk.CTkButton(btn_row, text="Abbrechen", command=dlg.destroy, width=120).pack(side="left", padx=6)


def edit_selected():
    selected = day_tree.selection()
    if not selected:
        return
    values = day_tree.item(selected[0])['values']

    date_entry.set_date(datetime.strptime(values[1], "%d.%m.%Y"))
    projekt_var.set(values[3])
    taetigkeit_var.set(values[4])
    bemerkung_entry.delete(0, tk.END); bemerkung_entry.insert(0, values[5])
    try:
        d = float(values[6])
    except Exception:
        d = 0.0

    total_mins = int(round(d * 60))
    hh = min(24, total_mins // 60)
    mm = total_mins % 60
    # auf 0/15/30/45 runden
    mm = min((0, 15, 30, 45), key=lambda x: abs(x - mm))
    if hh == 24:
        mm = 0

    hour_var.set(hh)
    minute_var.set(mm)

    # >>> NEU: Flags resetten und Enddaten explizit setzen
    global eintrag_zum_ersetzen, end_date_user_changed, serie_end_user_changed
    end_date_user_changed = False
    serie_end_user_changed = False

    # Falls Serientermin aktiv und „Ende am“ gewählt ist, Standard ebenfalls synchronisieren
    try:
        if serien_var.get() and end_mode_var.get() == "bis_datum":
            serie_end_date.set_date(date_entry.get_date())
    except Exception:
        pass
    # <<< NEU

    eintrag_zum_ersetzen = tuple(values)

# --- Helpers: Datum parsen & Bereichsnormierung ---
def _parse_dt_str(s: str) -> date:
    # erwartet "dd.mm.yyyy"
    return datetime.strptime(s.strip(), "%d.%m.%Y").date()

def _start_of_week(d: date) -> date:
    return d - timedelta(days=d.weekday())

def _end_of_week(d: date) -> date:
    return _start_of_week(d) + timedelta(days=6)

def _start_of_month(d: date) -> date:
    return d.replace(day=1)

def _end_of_month(d: date) -> date:
    if d.month == 12:
        return d.replace(day=31)
    first_next = d.replace(day=1, month=d.month + 1)
    return first_next - timedelta(days=1)

def _start_of_year(d: date) -> date:
    return date(d.year, 1, 1)

def _end_of_year(d: date) -> date:
    return date(d.year, 12, 31)



# ---------- Locale ----------
try:
    locale.setlocale(locale.LC_TIME, 'de_DE.UTF-8')
except Exception:
    pass

# ---------- Excel Utilities ----------
def _auto_set_column_widths(ws, widths_json_path="spaltenbreiten.json"):
    # Nutze gespeicherte Breiten; fallback auf berechnete Länge
    widths = None
    if os.path.exists(widths_json_path):
        try:
            with open(widths_json_path, "r", encoding="utf-8") as f:
                widths = json.load(f)
        except Exception:
            widths = None

    for i, col in enumerate(["Tag", "Datum", "KW", "Projekt", "Tätigkeit", "Bemerkung", "Dauer"], start=1):
        width = None
        if widths and col in widths:
            try:
                width = int(widths[col]) / 6.0  # grobe Umrechnung px -> Excel-Width
            except Exception:
                width = None
        if width is None:
            width = max(12, 1 + len(col))
        ws.column_dimensions[get_column_letter(i)].width = width

def _style_header(ws):
    header_fill = PatternFill("solid", fgColor="4F81BD")  # blau-grau
    header_font = Font(color="FFFFFF", bold=True)
    align = Alignment(horizontal="left", vertical="center")
    thin = Side(border_style="thin", color="BFBFBF")
    border = Border(top=thin, left=thin, right=thin, bottom=thin)

    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = align
        cell.border = border

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

def _style_body(ws):
    # Zebra-Styling für Lesbarkeit
    fill1 = PatternFill("solid", fgColor="FFFFFF")
    fill2 = PatternFill("solid", fgColor="F2F2F2")
    for idx, row in enumerate(ws.iter_rows(min_row=2, max_row=ws.max_row), start=0):
        for cell in row:
            cell.fill = fill1 if idx % 2 == 0 else fill2
            cell.alignment = Alignment(horizontal="left", vertical="center")

def _insert_kw_separators_and_sums(df: pd.DataFrame) -> pd.DataFrame:
    """Erzeugt DataFrame mit Summenzeile pro ISO-KW (ohne Leerzeilen zwischen den KWs)."""
    df2 = df.copy()
    df2["Datum_dt"] = pd.to_datetime(df2["Datum"], format="%d.%m.%Y", errors="coerce")
    iso = df2["Datum_dt"].dt.isocalendar()
    df2["ISO_Jahr"] = iso["year"].astype(int)
    df2["ISO_KW"] = iso["week"].astype(int)
    df2 = df2.sort_values(["ISO_Jahr", "ISO_KW", "Datum_dt"])

    # Spaltenname für Tätigkeit robust ermitteln
    _taet_col = (
        'Tätigkeit' if 'Tätigkeit' in df2.columns else (
        'Tätigkeit' if 'Tätigkeit' in df2.columns else (
        'Taetigkeit' if 'Taetigkeit' in df2.columns else None))
    )
    if _taet_col is None:
        raise KeyError("Spalte für Tätigkeit nicht gefunden (Tätigkeit/Taetigkeit)")
    cols = ["Tag", "Datum", "KW", "Projekt", _taet_col, "Bemerkung", "Dauer"]

    out_rows = []
    for (jahr, kw), grp in df2.groupby(["ISO_Jahr", "ISO_KW"], sort=True):
        # echte Zeilen
        for _, r in grp.iterrows():
            out_rows.append([r[c] for c in cols])
        # Summenzeile (ohne extra Leerzeile danach)
        summe = grp["Dauer"].sum()
        out_rows.append(["", "", f"{int(kw):02d}", f"— Summe KW {int(kw):02d}/{jahr} —", "", "", summe])

    return pd.DataFrame(out_rows, columns=cols)

def _style_sum_and_blank_rows(ws):
    # Fette Schrift und hellgelber Hintergrund für Summenzeilen, Leerzeilen ohne Füllung
    sum_fill = PatternFill("solid", fgColor="FFF2CC")
    sum_font = Font(bold=True)

    for r in range(2, ws.max_row + 1):
        projekt_cell = ws.cell(row=r, column=4)
        dauer_cell = ws.cell(row=r, column=7)
        if isinstance(projekt_cell.value, str) and projekt_cell.value and "Summe KW" in projekt_cell.value:
            for c in range(1, 8):
                cell = ws.cell(row=r, column=c)
                cell.fill = sum_fill
                cell.font = sum_font
        # Leerzeile erkennen: alle Zellen leer
        if all(ws.cell(row=r, column=c).value in (None, "") for c in range(1, 8)):
            # Keine spezielle Formatierung notwendig
            pass

def _style_erfassung_and_build_kw_sheet(path: str):
    """Formatiert die 'Erfassung'-Tabelle (Header, Freeze, Zebra) und erstellt/aktualisiert 'Erfassung_KW'."""
    # Lade Erfassung als DF
    try:
        df = pd.read_excel(path, sheet_name="Erfassung")
        df = _canonize_columns(df)
        df = _canonize_columns(df)
    except Exception:
        return

    # Schreibe Erfassung formatiert zurück
    with pd.ExcelWriter(path, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
        df.to_excel(writer, sheet_name="Erfassung", index=False)
        wb = writer.book
        ws = wb["Erfassung"]
        _style_header(ws)
        _style_body(ws)
        _auto_set_column_widths(ws)

        # KW-Blatt
        df_kw = _insert_kw_separators_and_sums(df)
        df_kw.to_excel(writer, sheet_name="Erfassung_KW", index=False)
        ws_kw = writer.book["Erfassung_KW"]
        _style_header(ws_kw)
        _style_body(ws_kw)
        _style_sum_and_blank_rows(ws_kw)
        _auto_set_column_widths(ws_kw)

# ---------- Stundenformat H:MM ----------
def _fmt_hm(val) -> str:
    try:
        total = float(val)
    except Exception:
        return ""
    neg = total < 0
    total = abs(total)
    mins = int(round(total * 60))
    h = mins // 60
    m = mins % 60
    s = f"{h}:{m:02d}"
    return f"-{s}" if neg else s


# ---------- Projekt x Tätigkeit (01..08) Zusammenfassung ----------
def _extract_taet_code(s):
    """Extrahiert einen 2-stelligen Code 01..08 aus dem Tätigkeitsfeld (z.B. '01 Analyse', '1', '03-Meeting').
    Gibt None zurück, wenn kein Code ermittelbar ist.
    """
    import re
    if s is None:
        return None
    s = str(s).strip()
    # exakte Treffer 01..08
    if re.fullmatch(r'0?[1-8]', s):
        return f"{int(s):02d}"
    # am Anfang
    m = re.match(r'^\s*0?([1-8])\b', s)
    if m:
        return f"{int(m.group(1)):02d}"
    # irgendwo im Text (z.B. 'Tätigkeit 04 - ...')
    m = re.search(r'\b0?([1-8])\b', s)
    if m:
        return f"{int(m.group(1)):02d}"
    return None

def _build_project_activity_summary_manual(df: pd.DataFrame, all_projects=None) -> pd.DataFrame:
    """
    Baut Projekt×Tätigkeit(01..08) über Nullraster + manuelles Aufsummieren:
    - vollständiges Raster inkl. 01..08 und aller Projekte (auch wenn 0)
    - letzte Spalte: ∑ (Projekt-Summen), letzte Zeile: ∑ (Tätigkeits-Summen)
    - Gesamtsumme unten rechts
    """
    df = _canonize_columns(df.copy())
    taet_col = _find_taet_col(df)
    if taet_col is None:
        raise KeyError("Spalte für Tätigkeit nicht gefunden (Tätigkeit/Taetigkeit)")
    if "Projekt" not in df.columns:
        raise KeyError("Spalte 'Projekt' nicht gefunden")
    if "Dauer" not in df.columns:
        raise KeyError("Spalte 'Dauer' nicht gefunden")

    codes = [f"{i:02d}" for i in range(1, 9)]

    # Projekte-Liste: bevorzugt Masterliste (z. B. 'projekte'), sonst aus df
    if all_projects:
        projects = [str(p) for p in all_projects]
    else:
        projects = list(dict.fromkeys(df["Projekt"].astype(str)))  # stabile Reihenfolge

    # Null-Gitter
    grid = {p: {c: 0.0 for c in codes} for p in projects}

    # Aufsummieren
    for _, row in df.iterrows():
        proj = str(row["Projekt"])
        code = _extract_taet_code(row[taet_col])
        try:
            dur = float(row["Dauer"])
        except Exception:
            continue
        if proj in grid and code in codes:
            grid[proj][code] += dur

    # DataFrame konstruieren
    out_rows = []
    for p in projects:
        vals = [grid[p][c] for c in codes]
        out_rows.append([p] + vals + [sum(vals)])

    col_sums = [sum(grid[p][c] for p in projects) for c in codes]
    grand_total = sum(col_sums)
    out_rows.append(["∑"] + col_sums + [grand_total])

    return pd.DataFrame(out_rows, columns=["Projekt"] + codes + ["∑"])

# ---------- Events / Bindings ----------
eintrag_zum_ersetzen = None

def on_close():
    # Spaltenbreiten persistieren
    widths = {col: day_tree.column(col)['width'] for col in day_tree['columns']}
    try:
        with open(settings_path, 'w', encoding="utf-8") as f:
            json.dump(widths, f, ensure_ascii=False)
    except Exception:
        pass
    root.destroy()

# === ERSETZEN: on_date_selected ===
def on_date_selected(event=None):
    global end_date_user_changed, serie_end_user_changed

    # Enddatum (Serientermin „Ende am…“) ebenfalls koppeln, solange User es nicht geändert hat
    try:
        if end_mode_var.get() == "bis_datum" and not serie_end_user_changed:
            serie_end_date.set_date(date_entry.get_date())
    except Exception:
        pass

    # Sinnvoll: Wochentag-Checkboxes an Startdatum angleichen
    try:
        _sync_default_weekday()
    except Exception:
        pass

    load_day_entries()
    root.after(150, lambda: projekt_combo.focus())



root.protocol("WM_DELETE_WINDOW", on_close)
date_entry.bind("<<DateEntrySelected>>", on_date_selected)

# Initialisierung
update_treeview_style()
load_day_entries()
root.after(400, load_day_entries)
# Nach dem kompletten UI-Aufbau einmalig Datenquellen laden
root.after(200, lambda: load_data_sources(show_msg=False))


# Buttons unten im Right-Frame
# Start UI
root.mainloop()