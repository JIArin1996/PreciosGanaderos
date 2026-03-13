"""
Scraper de Precios Ganaderos  ·  ACG + Pantalla Uruguay → Excel
================================================================
Requisitos:
    pip install beautifulsoup4 pandas openpyxl playwright selenium webdriver-manager
    playwright install chromium

Uso:
    python acg_scraper.py
"""

import re
import sys
import time
import queue
import urllib.parse
import threading
import tkinter as tk
from tkinter import ttk

import pandas as pd
from bs4 import BeautifulSoup
from playwright.sync_api import sync_playwright

# ── Selenium (opcional, requerido para Pantalla Uruguay) ─────────────────────
try:
    from selenium import webdriver
    from selenium.webdriver.common.by import By
    from selenium.webdriver.support.ui import Select, WebDriverWait
    from selenium.webdriver.support import expected_conditions as EC
    from selenium.webdriver.chrome.options import Options as ChromeOptions
    _SELENIUM_OK = True
except ImportError:
    _SELENIUM_OK = False

try:
    from webdriver_manager.chrome import ChromeDriverManager
    from selenium.webdriver.chrome.service import Service as ChromeService
    _WDM_OK = True
except ImportError:
    _WDM_OK = False

# ─── Credenciales ACG ────────────────────────────────────────────────────────
USERNAME   = "msecco"
PASSWORD   = "Uruguay21"
BASE_URL   = "https://acg.com.uy"
LOGIN_URL  = f"{BASE_URL}/iniciar-sesion/"
LIST_URL   = f"{BASE_URL}/semanas-anteriores/"

# ─── Pantalla Uruguay ────────────────────────────────────────────────────────
PU_URL     = "https://www.pantallauruguay.com.uy/promedios/"
PU_OUTPUT  = "pantalla_uruguay_promedios.xlsx"

# ─── Paleta de colores (dark modern) ────────────────────────────────────────
C_BG       = "#0f0f1a"
C_SURFACE  = "#1a1a2e"
C_CARD     = "#16213e"
C_BORDER   = "#0d3b6e"
C_ACCENT   = "#4f8ef7"
C_ACCENT2  = "#7eb8f7"
C_TEXT     = "#dce7f5"
C_MUTED    = "#7a90b0"
C_SUCCESS  = "#34d399"
C_WARN     = "#fbbf24"
C_ERROR    = "#f87171"
C_FONT     = "Segoe UI"
C_FONT_MON = "Cascadia Code"


# ══════════════════════════════════════════════════════════════════════════════
#  GUI
# ══════════════════════════════════════════════════════════════════════════════
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Scraper de Precios Ganaderos")
        self.configure(bg=C_BG)
        self.minsize(900, 640)
        self.resizable(True, True)
        self._queue   = queue.Queue()
        self._running = False
        self._apply_styles()
        self._build()
        self._poll()

    # ── estilos ttk ──────────────────────────────────────────────────────────
    def _apply_styles(self):
        s = ttk.Style(self)
        s.theme_use("clam")

        base = {"background": C_BG, "foreground": C_TEXT,
                "fieldbackground": C_SURFACE, "borderwidth": 0,
                "font": (C_FONT, 10)}
        s.configure(".", **base)
        s.configure("TFrame",  background=C_BG)
        s.configure("TLabel",  background=C_BG,     foreground=C_TEXT,  font=(C_FONT, 10))
        s.configure("TSpinbox",fieldbackground=C_SURFACE, foreground=C_TEXT,
                    arrowcolor=C_MUTED, background=C_SURFACE)

        # Radiobuttons / checkbuttons en cards
        for w in ("TRadiobutton", "TCheckbutton"):
            s.configure(w, background=C_CARD, foreground=C_TEXT, font=(C_FONT, 10))
            s.map(w, background=[("active", C_CARD)],
                     foreground=[("active", C_ACCENT2)])

        # Botón principal
        s.configure("Run.TButton", background=C_ACCENT, foreground="white",
                    font=(C_FONT, 11, "bold"), padding=(20, 11), relief="flat",
                    borderwidth=0)
        s.map("Run.TButton",
              background=[("active", C_ACCENT2), ("disabled", "#334466")],
              foreground=[("disabled", "#667799")])

        # Barra de progreso
        s.configure("TProgressbar", troughcolor=C_SURFACE,
                    background=C_ACCENT, thickness=6, borderwidth=0)

        # LabelFrame personalizado
        s.configure("Card.TLabelframe", background=C_CARD,
                    bordercolor=C_BORDER, relief="solid", borderwidth=1)
        s.configure("Card.TLabelframe.Label", background=C_CARD,
                    foreground=C_ACCENT, font=(C_FONT, 9, "bold"))

        # Scrollbar
        s.configure("TScrollbar", background=C_SURFACE, troughcolor=C_BG,
                    arrowcolor=C_MUTED, borderwidth=0)

    # ── construcción de UI ───────────────────────────────────────────────────
    def _build(self):
        # ── Header bar
        header = tk.Frame(self, bg=C_SURFACE, height=60)
        header.pack(fill="x")
        header.pack_propagate(False)
        tk.Label(header, text="Scraper de Precios Ganaderos",
                 bg=C_SURFACE, fg=C_ACCENT2,
                 font=(C_FONT, 15, "bold")).pack(side="left", padx=20, pady=14)
        tk.Label(header, text="ACG  ·  Pantalla Uruguay",
                 bg=C_SURFACE, fg=C_MUTED,
                 font=(C_FONT, 9)).pack(side="left", pady=20)

        # ── Separador
        tk.Frame(self, bg=C_BORDER, height=1).pack(fill="x")

        # ── Cuerpo principal
        body = ttk.Frame(self)
        body.pack(fill="both", expand=True, padx=18, pady=14)

        # ── Columna izquierda (opciones)
        left = ttk.Frame(body, width=280)
        left.pack(side="left", fill="y", padx=(0, 14))
        left.pack_propagate(False)

        # Fuente
        src = ttk.LabelFrame(left, text=" ¿Qué datos querés descargar? ",
                             style="Card.TLabelframe")
        src.pack(fill="x", pady=(0, 10))
        self.choice = tk.IntVar(value=1)
        for val, txt in [(1, "Precios ACG"),
                         (2, "Precios Pantalla Uruguay"),
                         (3, "Ambos")]:
            ttk.Radiobutton(src, text=txt, variable=self.choice,
                            value=val, style="TRadiobutton").pack(
                anchor="w", padx=14, pady=3)
        src_note = tk.Label(src, text="", bg=C_CARD)
        src_note.pack(pady=(0, 4))

        # Config ACG
        acg = ttk.LabelFrame(left, text=" Configuración ACG ",
                             style="Card.TLabelframe")
        acg.pack(fill="x", pady=(0, 10))
        _inner_acg = tk.Frame(acg, bg=C_CARD)
        _inner_acg.pack(fill="x", padx=12, pady=(4, 10))
        tk.Label(_inner_acg, text="Últimas N semanas:", bg=C_CARD, fg=C_TEXT,
                 font=(C_FONT, 10)).grid(row=0, column=0, sticky="w")
        self.n_semanas = ttk.Spinbox(_inner_acg, from_=0, to=500, width=7)
        self.n_semanas.set(1)
        self.n_semanas.grid(row=0, column=1, padx=(10, 0))
        tk.Label(_inner_acg, text="0 = descargar todas", bg=C_CARD, fg=C_MUTED,
                 font=(C_FONT, 8)).grid(row=1, column=0, columnspan=2,
                                        sticky="w", pady=(2, 0))

        # Config Pantalla Uruguay
        pu = ttk.LabelFrame(left, text=" Configuración Pantalla Uruguay ",
                            style="Card.TLabelframe")
        pu.pack(fill="x", pady=(0, 10))
        _inner_pu = tk.Frame(pu, bg=C_CARD)
        _inner_pu.pack(fill="x", padx=12, pady=(4, 10))
        tk.Label(_inner_pu, text="Últimos N remates:", bg=C_CARD, fg=C_TEXT,
                 font=(C_FONT, 10)).grid(row=0, column=0, sticky="w")
        self.n_remates = ttk.Spinbox(_inner_pu, from_=0, to=500, width=7)
        self.n_remates.set(1)
        self.n_remates.grid(row=0, column=1, padx=(10, 0))
        tk.Label(_inner_pu, text="0 = descargar todos", bg=C_CARD, fg=C_MUTED,
                 font=(C_FONT, 8)).grid(row=1, column=0, columnspan=2,
                                        sticky="w", pady=(2, 0))

        # Opciones
        opts = ttk.LabelFrame(left, text=" Opciones ", style="Card.TLabelframe")
        opts.pack(fill="x", pady=(0, 14))
        self.headless = tk.BooleanVar(value=False)
        ttk.Checkbutton(opts, text="Sin ventana (headless)",
                        variable=self.headless).pack(anchor="w", padx=14, pady=6)

        # Botón
        self._btn = ttk.Button(left, text="▶   INICIAR DESCARGA",
                               style="Run.TButton", command=self._start)
        self._btn.pack(fill="x")

        # ── Columna derecha (log)
        right = ttk.Frame(body)
        right.pack(side="left", fill="both", expand=True)

        # Header de log
        log_hdr = tk.Frame(right, bg=C_CARD, height=32)
        log_hdr.pack(fill="x")
        log_hdr.pack_propagate(False)
        tk.Label(log_hdr, text="  Registro de ejecución",
                 bg=C_CARD, fg=C_ACCENT, font=(C_FONT, 9, "bold")).pack(
            side="left", pady=7)

        # Área de log
        log_frame = tk.Frame(right, bg=C_BORDER, bd=1)
        log_frame.pack(fill="both", expand=True, pady=(1, 0))

        self._log = tk.Text(
            log_frame, state="disabled", wrap="word",
            bg=C_SURFACE, fg=C_TEXT,
            font=(C_FONT_MON, 9),
            relief="flat", padx=12, pady=10,
            insertbackground=C_ACCENT,
            selectbackground=C_BORDER,
            cursor="arrow",
        )
        sb = ttk.Scrollbar(log_frame, orient="vertical",
                           command=self._log.yview)
        self._log.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self._log.pack(fill="both", expand=True)

        # Color tags
        self._log.tag_configure("ok",     foreground=C_SUCCESS)
        self._log.tag_configure("warn",   foreground=C_WARN)
        self._log.tag_configure("err",    foreground=C_ERROR)
        self._log.tag_configure("muted",  foreground=C_MUTED)
        self._log.tag_configure("accent", foreground=C_ACCENT2,
                                font=(C_FONT_MON, 9, "bold"))
        self._log.tag_configure("head",   foreground=C_ACCENT2,
                                font=(C_FONT, 10, "bold"))

        # ── Footer barra de progreso
        footer = tk.Frame(self, bg=C_BG)
        footer.pack(fill="x", padx=18, pady=(6, 12))
        self._status = tk.Label(footer, text="Listo.", bg=C_BG,
                                fg=C_MUTED, font=(C_FONT, 9))
        self._status.pack(anchor="w")
        self._prog = ttk.Progressbar(footer, mode="indeterminate",
                                     style="TProgressbar")
        self._prog.pack(fill="x", pady=(4, 0))

    # ── threading / log ──────────────────────────────────────────────────────
    def _poll(self):
        while not self._queue.empty():
            item = self._queue.get_nowait()
            if item[0] == "log":
                self._write_log(item[1], item[2])
            elif item[0] == "status":
                self._status.configure(text=item[1])
        self.after(80, self._poll)

    def _write_log(self, msg, tag):
        self._log.configure(state="normal")
        if tag:
            self._log.insert("end", msg + "\n", tag)
        else:
            self._log.insert("end", msg + "\n")
        self._log.see("end")
        self._log.configure(state="disabled")

    def log(self, msg, tag=""):
        self._queue.put(("log", msg, tag))

    def set_status(self, msg):
        self._queue.put(("status", msg))

    # ── run ──────────────────────────────────────────────────────────────────
    def _start(self):
        if self._running:
            return
        self._running = True
        self._btn.configure(state="disabled")
        self._prog.start(10)
        self._log.configure(state="normal")
        self._log.delete("1.0", "end")
        self._log.configure(state="disabled")

        cfg = {
            "choice":    self.choice.get(),
            "n_semanas": int(self.n_semanas.get()),
            "n_remates": int(self.n_remates.get()),
            "headless":  self.headless.get(),
        }
        threading.Thread(target=self._worker, args=(cfg,), daemon=True).start()

    def _worker(self, cfg):
        try:
            run_scraper(cfg, self.log, self.set_status)
        except Exception as exc:
            self.log(f"Error inesperado: {exc}", "err")
        finally:
            self._running = False
            self.after(0, lambda: (
                self._btn.configure(state="normal"),
                self._prog.stop(),
            ))
            self.set_status("Listo.")


# ══════════════════════════════════════════════════════════════════════════════
#  ACG — funciones originales (sin cambios)
# ══════════════════════════════════════════════════════════════════════════════
def acg_login(page, log):
    log("🔐 Iniciando sesión en ACG...", "muted")
    page.goto(LOGIN_URL, wait_until="domcontentloaded")
    time.sleep(2)

    user_filled = False
    for sel in ['input[name="user_login"]', 'input[name="log"]',
                'input[type="text"]', 'input[type="email"]']:
        try:
            el = page.locator(sel).first
            if el.is_visible(timeout=2000):
                el.click()
                el.fill(USERNAME)
                user_filled = True
                break
        except Exception:
            continue

    if not user_filled:
        log("❌ No se encontró campo de usuario", "err")
        return False

    pass_filled = False
    for sel in ['input[name="user_password"]', 'input[name="pwd"]',
                'input[type="password"]']:
        try:
            el = page.locator(sel).first
            if el.is_visible(timeout=2000):
                el.click()
                el.fill(PASSWORD)
                pass_filled = True
                break
        except Exception:
            continue

    if not pass_filled:
        log("❌ No se encontró campo de contraseña", "err")
        return False

    submitted = False
    for sel in [
        'button:has-text("Iniciar sesión")',
        'input[value="Iniciar sesión"]',
        'button:has-text("Iniciar")',
        'button[type="submit"]:first-of-type',
    ]:
        try:
            el = page.locator(sel).first
            if el.is_visible(timeout=2000):
                el.click()
                submitted = True
                break
        except Exception:
            continue

    if not submitted:
        for sel in ['input[type="password"]', 'input[name="user_password"]']:
            try:
                page.locator(sel).first.press("Enter")
                submitted = True
                break
            except Exception:
                continue

    page.wait_for_load_state("networkidle")
    time.sleep(3)

    if "iniciar-sesion" not in page.url and "login" not in page.url:
        log(f"✅ Login exitoso — {page.url}", "ok")
        return True
    log(f"❌ Error de login — URL: {page.url}", "err")
    return False


def acg_get_week_links(page, log):
    log("🔍 Buscando semanas disponibles...", "muted")
    page.goto(LIST_URL, wait_until="networkidle")
    time.sleep(2)

    soup  = BeautifulSoup(page.content(), "html.parser")
    weeks = []

    for a in soup.find_all("a", href=True):
        href = a["href"]
        text = a.get_text(strip=True)
        if "/precio_semanal/" not in href:
            continue
        m = re.search(r"Semana\s+(\d+)\s*[–\-]\s*(\d{4})", text, re.IGNORECASE)
        if not m:
            continue
        week_num = int(m.group(1))
        year     = int(m.group(2))
        url = urllib.parse.urljoin(BASE_URL, href)
        weeks.append({"week": week_num, "year": year, "url": url})

    # Ordenar de más antigua a más reciente → Excel: izquierda=antiguo, derecha=nuevo
    weeks.sort(key=lambda x: (x["year"], x["week"]))
    log(f"   📎 {len(weeks)} semanas disponibles en total", "muted")
    return weeks


def _parse_num(s):
    s = str(s).strip().replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


def acg_extract_reposicion(page):
    try:
        page.wait_for_selector("table tbody tr", timeout=10000)
    except Exception:
        pass
    time.sleep(1)

    soup = BeautifulSoup(page.content(), "html.parser")

    for table in soup.find_all("table"):
        table_text = table.get_text()
        if "Terneros" not in table_text or "Novillos" not in table_text:
            continue

        all_rows = []
        for tr in table.find_all("tr"):
            cells = [td.get_text(strip=True) for td in tr.find_all(["th", "td"])]
            if any(c for c in cells):
                all_rows.append(cells)

        if len(all_rows) < 4:
            continue

        curr_start = None
        for row in all_rows[:4]:
            mins = [i for i, c in enumerate(row) if c.strip().upper() == "MIN"]
            if len(mins) >= 2:
                curr_start = mins[1]
                break

        if curr_start is None:
            curr_start = 4

        skip_keywords = {"MIN", "MAX", "PROM", "SEMANA", "ANTERIOR", ""}
        data = []
        for row in all_rows:
            if len(row) < curr_start + 3:
                continue
            categoria = row[0].strip()
            if categoria.upper() in skip_keywords:
                continue
            if re.search(r"Semana|Anterior", categoria, re.IGNORECASE):
                continue
            min_v  = _parse_num(row[curr_start])
            max_v  = _parse_num(row[curr_start + 1])
            prom_v = _parse_num(row[curr_start + 2])
            if min_v is None and max_v is None and prom_v is None:
                continue
            data.append({"Categoria": categoria, "MIN": min_v,
                         "MAX": max_v, "PROM": prom_v})

        if len(data) >= 5:
            return pd.DataFrame(data)

    return None


def run_acg(cfg, log):
    log("━" * 46, "accent")
    log("  ACG — Mercado de Reposición", "head")
    log("━" * 46, "accent")

    n_semanas = cfg["n_semanas"]
    headless  = cfg["headless"]

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=headless)
        page    = browser.new_context().new_page()

        if not acg_login(page, log):
            browser.close()
            return

        weeks = acg_get_week_links(page, log)
        if not weeks:
            log("❌ No se encontraron semanas.", "err")
            browser.close()
            return

        # Tomar las últimas N (más recientes); 0 = todas
        # Como están ordenadas antiguo→nuevo, [-N:] da las más recientes en orden correcto
        if n_semanas and n_semanas > 0:
            weeks = weeks[-n_semanas:]
            log(f"   ↪ Procesando últimas {n_semanas} semanas", "muted")
        else:
            log(f"   ↪ Procesando todas las semanas", "muted")

        # Nombre del archivo basado en rango real descargado
        if weeks:
            label_ini = f"{weeks[0]['year']}_S{weeks[0]['week']:02d}"
            label_fin = f"{weeks[-1]['year']}_S{weeks[-1]['week']:02d}"
            output = f"reposicion_{label_ini}_a_{label_fin}.xlsx"
        else:
            output = "reposicion_acg.xlsx"

        semanas_data = {}
        for w in weeks:
            label = f"S{w['week']:02d}/{w['year']}"
            log(f"📅 Semana {w['week']:>2}  /  {w['year']}", "")
            try:
                page.goto(w["url"], wait_until="networkidle")
                time.sleep(1)
                df = acg_extract_reposicion(page)
            except Exception as e:
                log(f"   ❌ Error: {e}", "err")
                continue

            if df is not None:
                semanas_data[label] = df[["Categoria", "PROM"]].set_index("Categoria")
                log(f"   ✅ {len(df)} categorías", "ok")
            else:
                log("   ⚠️  No se encontró tabla de reposición", "warn")

        browser.close()

    if not semanas_data:
        log("❌ No se capturaron datos ACG.", "err")
        return

    all_cats = []
    for df in semanas_data.values():
        for cat in df.index:
            if cat not in all_cats:
                all_cats.append(cat)

    result = pd.DataFrame(index=all_cats)
    result.index.name = "Categoria"
    for label, df in semanas_data.items():
        result[label] = df["PROM"].reindex(all_cats)

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        result.to_excel(writer, sheet_name="Reposición")
        ws = writer.sheets["Reposición"]
        ws.column_dimensions["A"].width = 30
        for col in ws.columns:
            if col[0].column_letter != "A":
                ws.column_dimensions[col[0].column_letter].width = 10

    log(f"✅ ACG exportado → {output}", "ok")


# ══════════════════════════════════════════════════════════════════════════════
#  PANTALLA URUGUAY — scraper con Selenium
# ══════════════════════════════════════════════════════════════════════════════
def _make_driver(headless: bool):
    opts = ChromeOptions()
    if headless:
        opts.add_argument("--headless=new")
    opts.add_argument("--no-sandbox")
    opts.add_argument("--disable-dev-shm-usage")
    opts.add_argument("--disable-gpu")
    opts.add_argument("--window-size=1366,768")
    opts.add_argument("--log-level=3")
    opts.add_experimental_option("excludeSwitches", ["enable-logging"])

    if _WDM_OK:
        return webdriver.Chrome(
            service=ChromeService(ChromeDriverManager().install()),
            options=opts,
        )
    return webdriver.Chrome(options=opts)


def pu_extract_table(driver):
    """
    Parsea la tabla visible de Pantalla Uruguay.
    Busca la columna 'Promedio' por el encabezado.
    Devuelve DataFrame con columnas [Categoria, PROM] o None.
    """
    try:
        WebDriverWait(driver, 15).until(
            EC.presence_of_element_located((By.CSS_SELECTOR, "table"))
        )
        time.sleep(1.5)
    except Exception:
        return None

    soup = BeautifulSoup(driver.page_source, "html.parser")

    for table in soup.find_all("table"):
        rows = table.find_all("tr")
        if len(rows) < 3:
            continue

        # ── Buscar fila de encabezado y detectar columna de Promedio ──────
        prom_col  = None
        data_rows = []

        for tr in rows:
            cells = [c.get_text(strip=True) for c in tr.find_all(["th", "td"])]
            if not any(cells):
                continue

            upper = [c.upper() for c in cells]

            # Detectar encabezado: tiene "PROM" o "PROMEDIO" entre sus celdas
            if prom_col is None and any(
                "PROM" in u or "PROMEDIO" in u for u in upper
            ):
                for i, u in enumerate(upper):
                    if "PROM" in u or "PROMEDIO" in u:
                        prom_col = i
                        break
                continue  # fila de encabezado, no es dato

            # Fila de datos: primera celda no vacía y no es encabezado repetido
            if cells[0].strip() and not any(
                k in cells[0].upper() for k in ("CAT", "DESCR", "TOTAL", "PROM")
            ):
                data_rows.append(cells)

        # Si no encontramos columna Promedio, fallback al último numérico
        if prom_col is None:
            for row in data_rows[:3]:
                # Buscar columna con valores numéricos plausibles
                for i in range(len(row) - 1, 0, -1):
                    n = _parse_num(row[i])
                    if n is not None and 0.1 < n < 50000:
                        prom_col = i
                        break
                if prom_col is not None:
                    break

        if prom_col is None or len(data_rows) < 3:
            continue

        # ── Extraer datos ─────────────────────────────────────────────────
        data = []
        for row in data_rows:
            if len(row) <= prom_col:
                continue
            cat = row[0].strip()
            if not cat:
                continue
            n = _parse_num(row[prom_col])
            if n is not None and 0.1 < n < 50000:
                data.append({"Categoria": cat, "PROM": n})

        if len(data) >= 3:
            return pd.DataFrame(data).drop_duplicates("Categoria")

    return None


def run_pantalla_uruguay(cfg, log):
    if not _SELENIUM_OK:
        log("❌ Selenium no está instalado.", "err")
        log("   Ejecutá:  pip install selenium webdriver-manager", "warn")
        return

    log("━" * 46, "accent")
    log("  Pantalla Uruguay — Promedios de Remates", "head")
    log("━" * 46, "accent")

    n_max    = cfg["n_remates"]
    headless = cfg["headless"]

    log("🌐 Iniciando Chrome...", "muted")
    try:
        driver = _make_driver(headless)
    except Exception as e:
        log(f"❌ No se pudo iniciar Chrome: {e}", "err")
        return

    remates_data = {}

    try:
        log(f"🌐 Cargando {PU_URL}", "muted")
        driver.get(PU_URL)
        time.sleep(3)

        # Buscar el <select> de remates
        wait = WebDriverWait(driver, 20)
        try:
            select_el = wait.until(
                EC.presence_of_element_located((By.TAG_NAME, "select"))
            )
        except Exception:
            log("❌ No se encontró dropdown de remates en la página.", "err")
            return

        select  = Select(select_el)
        options = [
            (o.get_attribute("value"), o.text.strip())
            for o in select.options
            if o.get_attribute("value") and o.text.strip()
        ]

        if not options:
            log("❌ El dropdown no tiene opciones.", "err")
            return

        log(f"   📋 {len(options)} remates disponibles", "muted")

        # El dropdown lista los remates de más nuevo a más antiguo (R308, R307, ...)
        # Tomamos los primeros N (los más recientes) y los invertimos
        # para procesar de más antiguo a más nuevo → Excel: izquierda=antiguo
        if n_max and n_max > 0:
            options = options[:n_max]
            log(f"   ↪ Procesando últimos {n_max} remates (antiguo→nuevo)", "muted")
        else:
            log(f"   ↪ Procesando todos los remates (antiguo→nuevo)", "muted")

        options = list(reversed(options))  # antiguo → nuevo

        for idx, (val, text) in enumerate(options, 1):
            log(f"📦 [{idx:>3}/{len(options)}]  {text}", "")
            try:
                # Re-obtener el select para evitar stale element
                sel_el = WebDriverWait(driver, 10).until(
                    EC.presence_of_element_located((By.TAG_NAME, "select"))
                )
                Select(sel_el).select_by_value(val)

                # Esperar que la tabla se actualice
                time.sleep(2)

                df = pu_extract_table(driver)
                if df is not None and not df.empty:
                    m = re.search(r"(\d+)", text)
                    label = f"R{m.group(1)}" if m else text[:8]
                    remates_data[label] = df.set_index("Categoria")["PROM"]
                    log(f"   ✅ {len(df)} categorías", "ok")
                else:
                    log(f"   ⚠️  Sin datos para este remate", "warn")

            except Exception as e:
                log(f"   ❌ Error: {e}", "err")

    finally:
        driver.quit()

    if not remates_data:
        log("❌ No se capturaron datos de Pantalla Uruguay.", "err")
        return

    # Pivotear: filas = categorías, columnas = remates
    all_cats = []
    for series in remates_data.values():
        for cat in series.index:
            if cat not in all_cats:
                all_cats.append(cat)

    result = pd.DataFrame(index=all_cats)
    result.index.name = "Categoria"
    for label, series in remates_data.items():
        result[label] = series.reindex(all_cats)

    with pd.ExcelWriter(PU_OUTPUT, engine="openpyxl") as writer:
        result.to_excel(writer, sheet_name="Promedios")
        ws = writer.sheets["Promedios"]
        ws.column_dimensions["A"].width = 35
        for col in ws.columns:
            if col[0].column_letter != "A":
                ws.column_dimensions[col[0].column_letter].width = 11

    log(f"✅ Pantalla Uruguay exportado → {PU_OUTPUT}", "ok")


# ══════════════════════════════════════════════════════════════════════════════
#  ORQUESTADOR
# ══════════════════════════════════════════════════════════════════════════════
def run_scraper(cfg, log, set_status):
    choice = cfg["choice"]

    if choice in (1, 3):
        set_status("Descargando ACG...")
        run_acg(cfg, log)

    if choice in (2, 3):
        set_status("Descargando Pantalla Uruguay...")
        run_pantalla_uruguay(cfg, log)

    log("")
    log("✅  Proceso finalizado.", "ok")
    set_status("Finalizado.")


# ══════════════════════════════════════════════════════════════════════════════
if __name__ == "__main__":
    App().mainloop()
