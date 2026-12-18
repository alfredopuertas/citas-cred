"""Aplicativo Semanal CITEN (C.S. Chilca) — Interfaz amigable para procesar TD_NIÑO.

Permite:
1. Seleccionar (o detectar automáticamente) el archivo TD_NIÑO*.xlsx semanal.
2. Extraer por streaming XML (bajo consumo de RAM) las atenciones configuradas
   en config_reglas.json (CHILCA, CRED 99382, SF 99199.17, captación <1A).
3. Enviar los datos agrupados por DNI en lotes seguros al endpoint doPost(e)
   de Google Apps Script (acción IMPORTAR_HIS_FILTRADO).
4. Subir Master_Inicial.json la primera vez en 1 clic.
"""

from __future__ import annotations

import argparse
import json
import os
import threading
from datetime import datetime
from dateutil.relativedelta import relativedelta
import requests

from td_reader import (
    find_latest_td,
    normalize_dni,
    parse_iso_date,
    stream_td_records,
)

CONFIG_REGLAS_FILE = "config_reglas.json"
CONFIG_PC_FILE = "config_pc.json"
BATCH_SIZE = 200


def load_json(path: str, default: dict | list | None = None):
    if not os.path.exists(path):
        return default if default is not None else {}
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)


def save_json(path: str, data: dict | list) -> None:
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def months_between(birth: datetime, target: datetime) -> int:
    rd = relativedelta(target, birth)
    return rd.years * 12 + rd.months


def parse_lab_num(raw_ldx: str, valid_nums: set[int]) -> int | None:
    s = str(raw_ldx or "").strip()
    if s.isdigit():
        n = int(s)
        if n in valid_nums:
            return n
    return None


def _build_vaccine_lookup(vac_cfg: dict) -> dict[str, list[tuple[str, set[str], int]]]:
    """Mapea cada código DX de vacuna a [(nombre_vacuna, set_ldx_upper, edad_min)]."""
    lookup: dict[str, list[tuple[str, set[str], int]]] = {}
    for vname, vdef in vac_cfg.items():
        ldx_set = {str(x).strip().upper() for x in vdef.get("ldx", [])}
        emin = int(vdef.get("edad_min", 0))
        for dx in vdef.get("dx", []):
            lookup.setdefault(dx, []).append((vname, ldx_set, emin))
    return lookup


def procesar_td_para_envio(
    td_path: str,
    log_cb=print,
    min_edad_meses: int | None = None,
    max_edad_meses: int | None = None,
    ignorar_filtro_edad: bool = False,
) -> list[dict]:
    """Lee el TD por streaming y devuelve la lista consolidada por DNI lista para Apps Script."""
    cfg = load_json(CONFIG_REGLAS_FILE)
    estab = cfg["establecimiento"]
    today = datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)

    cred_cfg = cfg["prestaciones"]["CRED_1A"]
    sf_cfg = cfg["prestaciones"]["SF_1A"]
    cap_cfg = cfg["prestaciones"].get("CAPTACION_MENOR_1A", {})
    vac_cfg = cfg["prestaciones"].get("VACUNAS_1A", {})
    vac_lookup = _build_vaccine_lookup(vac_cfg)

    cap_dx = set(cap_cfg.get("dx", []))
    cap_ano_min = cap_cfg.get("ano_min", 2026)

    target_dx = set(cred_cfg["dx"]) | set(sf_cfg["dx"]) | cap_dx | set(vac_lookup.keys())
    cred_valid_nums = {int(k) for k in cred_cfg["calendario_meses"].keys()}
    sf_valid_nums = {int(k) for k in sf_cfg["calendario_meses"].keys()} | {4, 5, 6}

    min_m = None if ignorar_filtro_edad else (min_edad_meses if min_edad_meses is not None else cfg["filtro_edad_actual_meses"]["min"])
    max_m = None if ignorar_filtro_edad else (max_edad_meses if max_edad_meses is not None else cfg["filtro_edad_actual_meses"]["max"])

    por_dni: dict[str, dict] = {}
    log_cb(f"Leyendo archivo TD: {os.path.basename(td_path)}...")

    for rec in stream_td_records(
        td_path,
        establecimiento=estab,
        target_dx_codes=target_dx,
        extra_fields=cfg.get("campos_extra_td", []),
        progress_cb=lambda n: log_cb(f"  ... {n:,} filas escaneadas"),
    ):
        dni = normalize_dni(rec.get("DNI", ""))
        fnac = parse_iso_date(rec.get("FECHA_NAC", ""))
        if not dni or not fnac:
            continue
        try:
            ano_at = int(rec["ANO"])
            fat = datetime(ano_at, int(rec["MES"]), int(rec["DIA"]))
        except (ValueError, KeyError):
            continue

        edad_at_meses = months_between(fnac, fat)
        edad_actual = months_between(fnac, today)
        en_rango_edad = (min_m is None or edad_actual >= min_m) and (max_m is None or edad_actual <= max_m)
        if not en_rango_edad:
            continue

        dx = rec.get("DX", "")
        ldx_raw = rec.get("LDX", "")
        ldx_up = str(ldx_raw or "").strip().upper()
        is_cred = dx in cred_cfg["dx"] and cred_cfg["edad_atencion_meses_min"] <= edad_at_meses <= cred_cfg["edad_atencion_meses_max"]
        is_sf = dx in sf_cfg["dx"] and sf_cfg["edad_atencion_meses_min"] <= edad_at_meses <= sf_cfg["edad_atencion_meses_max"]
        cnum = parse_lab_num(ldx_raw, cred_valid_nums) if is_cred else None
        snum = parse_lab_num(ldx_raw, sf_valid_nums) if is_sf else None
        is_sf_ta = is_sf and (ldx_up == "TA")
        is_captacion_2026 = (dx in cap_dx) and (ano_at >= cap_ano_min) and (edad_at_meses < 12)

        vac_matches: list[str] = []
        if dx in vac_lookup:
            for vname, ldx_set, emin in vac_lookup[dx]:
                if edad_at_meses >= emin and (not ldx_set or ldx_up in ldx_set):
                    vac_matches.append(vname)

        if cnum is None and snum is None and not is_sf_ta and not is_captacion_2026 and not vac_matches:
            continue

        if dni not in por_dni:
            por_dni[dni] = {
                "DNI": dni,
                "HCL": str(rec.get("FICHAFAM", "")).strip(),
                "Sexo": rec.get("SEXO", ""),
                "Fecha_Nac": fnac.strftime("%Y-%m-%d"),
                "Edad_Meses": edad_actual,
                "Estado_Paciente": "ACTIVO",
                "cred_hist": {},
                "sf_hist": {},
                "sf_ta_fechas": [],
                "vacunas": {},
                "Ultima_Hb": "",
                "Fecha_Hb": "",
                "Fuente": "TD_HIS",
            }

        entry = por_dni[dni]
        hmb = str(rec.get("hmb", "")).strip()
        fhmb = str(rec.get("FECHA_HMB", "")).strip()[:10]
        if hmb and hmb != "0":
            entry["Ultima_Hb"] = hmb
            if fhmb:
                entry["Fecha_Hb"] = fhmb
        if cnum is not None:
            prev = entry["cred_hist"].get(cnum)
            if prev is None or fat > prev:
                entry["cred_hist"][cnum] = fat
        if snum is not None:
            prev = entry["sf_hist"].get(snum)
            if prev is None or fat > prev:
                entry["sf_hist"][snum] = fat
        if is_sf_ta:
            entry["sf_ta_fechas"].append(fat)
        for vname in vac_matches:
            prev_v = entry["vacunas"].get(vname)
            if prev_v is None or fat > prev_v:
                entry["vacunas"][vname] = fat

    registros = []
    for entry in por_dni.values():
        ult_c = max(entry["cred_hist"].keys()) if entry["cred_hist"] else 0
        f_ult_c = entry["cred_hist"][ult_c].strftime("%Y-%m-%d") if ult_c else ""
        ult_s = max(entry["sf_hist"].keys()) if entry["sf_hist"] else 0
        f_ult_s = entry["sf_hist"][ult_s].strftime("%Y-%m-%d") if ult_s else ""
        sf_ta_ult = max(entry["sf_ta_fechas"]).strftime("%Y-%m-%d") if entry["sf_ta_fechas"] else ""
        registros.append({
            "DNI": entry["DNI"],
            "HCL": entry["HCL"],
            "Sexo": entry["Sexo"],
            "Fecha_Nac": entry["Fecha_Nac"],
            "Edad_Meses": entry["Edad_Meses"],
            "Estado_Paciente": entry["Estado_Paciente"],
            "Ultimo_CRED_Num": ult_c if ult_c else "",
            "Fecha_Ultimo_CRED": f_ult_c,
            "CRED_Fechas": {str(k): v.strftime("%Y-%m-%d") for k, v in sorted(entry["cred_hist"].items())},
            "Ultimo_SF_Num": ult_s if ult_s else "",
            "Fecha_Ultimo_SF": f_ult_s,
            "SF_Fechas": {str(k): v.strftime("%Y-%m-%d") for k, v in sorted(entry["sf_hist"].items())},
            "SF_TA_Fecha": sf_ta_ult,
            "Ultima_Hb": entry["Ultima_Hb"],
            "Fecha_Hb": entry["Fecha_Hb"],
            "Vacunas": {k: v.strftime("%Y-%m-%d") for k, v in sorted(entry["vacunas"].items())},
            "Fuente": entry["Fuente"],
        })

    log_cb(f"Extracción lista: {len(registros)} niños consolidados.")
    return registros


def enviar_lotes_a_apps_script(
    webapp_url: str,
    registros: list[dict],
    token: str = "",
    log_cb=print,
) -> dict:
    """Envía los registros en lotes a IMPORTAR_HIS_FILTRADO."""
    if not webapp_url.strip():
        raise ValueError("Falta la URL de la Aplicación Web de Google Apps Script.")

    totales = {"insertados": 0, "actualizados": 0, "citasAutoAtendidas": 0, "lotes": 0}
    total_chunks = max(1, (len(registros) + BATCH_SIZE - 1) // BATCH_SIZE)

    for idx in range(0, len(registros), BATCH_SIZE):
        chunk = registros[idx : idx + BATCH_SIZE]
        lote_num = idx // BATCH_SIZE + 1
        log_cb(f"Enviando lote {lote_num}/{total_chunks} ({len(chunk)} registros)...")
        resp = requests.post(
            webapp_url.strip(),
            json={"action": "IMPORTAR_HIS_FILTRADO", "token": token.strip(), "registros": chunk},
            timeout=90,
        )
        resp.raise_for_status()
        data = resp.json()
        if data.get("status") != "ok":
            raise RuntimeError(data.get("message", "Error desconocido en Apps Script"))
        res = data.get("resumen", {})
        totales["insertados"] += res.get("insertados", 0)
        totales["actualizados"] += res.get("actualizados", 0)
        totales["citasAutoAtendidas"] += res.get("citasAutoAtendidas", 0)
        totales["lotes"] += 1

    return totales


def launch_gui() -> None:
    import tkinter as tk
    from tkinter import filedialog, messagebox, scrolledtext

    pc_cfg = load_json(CONFIG_PC_FILE, {"webapp_url": "", "token": ""})

    root = tk.Tk()
    root.title("CITEN C.S. Chilca — Actualizador Semanal TD")
    root.geometry("660x520")
    root.resizable(False, False)

    url_var = tk.StringVar(value=pc_cfg.get("webapp_url", ""))
    token_var = tk.StringVar(value=pc_cfg.get("token", ""))
    td_var = tk.StringVar(value=find_latest_td(".") or "No se detectó TD_NIÑO*.xlsx")

    frame = tk.Frame(root, padx=16, pady=14)
    frame.pack(fill="both", expand=True)

    tk.Label(frame, text="Actualizador Semanal CITEN (CRED 1 Año)", font=("Segoe UI", 14, "bold")).pack(anchor="w")
    tk.Label(frame, text="Procesa el archivo TD_NIÑO en tu PC y actualiza la hoja Master en Google Drive.", fg="#555").pack(anchor="w", pady=(0, 10))

    tk.Label(frame, text="1. URL de Google Apps Script (se guarda automáticamente):", font=("Segoe UI", 9, "bold")).pack(anchor="w")
    tk.Entry(frame, textvariable=url_var, width=88).pack(fill="x", pady=(2, 8))

    tk.Label(frame, text="2. Archivo TD_NIÑO semanal:", font=("Segoe UI", 9, "bold")).pack(anchor="w")
    row_td = tk.Frame(frame)
    row_td.pack(fill="x", pady=(2, 10))
    tk.Entry(row_td, textvariable=td_var, state="readonly").pack(side="left", fill="x", expand=True)

    def elegir_td():
        p = filedialog.askopenfilename(title="Seleccionar archivo TD_NIÑO", filetypes=[("Excel", "*.xlsx")])
        if p:
            td_var.set(p)

    tk.Button(row_td, text="Elegir archivo...", command=elegir_td, padx=10).pack(side="left", padx=(8, 0))

    btn_frame = tk.Frame(frame)
    btn_frame.pack(fill="x", pady=(4, 10))

    log_box = scrolledtext.ScrolledText(frame, height=13, font=("Consolas", 9), state="disabled")
    log_box.pack(fill="both", expand=True)

    def log(msg: str) -> None:
        def _append():
            log_box.configure(state="normal")
            log_box.insert("end", msg + "\n")
            log_box.see("end")
            log_box.configure(state="disabled")
        root.after(0, _append)

    def run_task(fn):
        save_json(CONFIG_PC_FILE, {"webapp_url": url_var.get().strip(), "token": token_var.get().strip()})
        btn_td.configure(state="disabled")
        btn_init.configure(state="disabled")

        def worker():
            try:
                fn()
            except Exception as exc:
                log(f"ERROR: {exc}")
                root.after(0, lambda: messagebox.showerror("Error", str(exc)))
            finally:
                root.after(0, lambda: (btn_td.configure(state="normal"), btn_init.configure(state="normal")))

        threading.Thread(target=worker, daemon=True).start()

    def accion_td():
        td_path = td_var.get()
        if not os.path.exists(td_path):
            raise FileNotFoundError("Selecciona un archivo TD_NIÑO*.xlsx válido.")
        regs = procesar_td_para_envio(td_path, log_cb=log)
        res = enviar_lotes_a_apps_script(url_var.get(), regs, token_var.get(), log_cb=log)
        msg = (
            f"Actualización completada:\n"
            f"- Insertados: {res['insertados']}\n"
            f"- Actualizados: {res['actualizados']}\n"
            f"- Citas auto-marcadas ATENDIDO: {res['citasAutoAtendidas']}"
        )
        log(msg)
        root.after(0, lambda: messagebox.showinfo("Éxito", msg))

    def accion_inicial():
        if not os.path.exists("Master_Inicial.json"):
            raise FileNotFoundError("No existe Master_Inicial.json. Ejecuta primero migrar_master.py.")
        regs = load_json("Master_Inicial.json", [])
        log(f"Subiendo migración inicial ({len(regs)} niños)...")
        res = enviar_lotes_a_apps_script(url_var.get(), regs, token_var.get(), log_cb=log)
        msg = f"Migración inicial subida: {res['insertados']} insertados, {res['actualizados']} actualizados."
        log(msg)
        root.after(0, lambda: messagebox.showinfo("Éxito", msg))

    btn_td = tk.Button(
        btn_frame,
        text="▶ Actualizar CITEN con TD Semanal",
        bg="#1F4E78",
        fg="white",
        font=("Segoe UI", 10, "bold"),
        padx=14,
        pady=8,
        command=lambda: run_task(accion_td),
    )
    btn_td.pack(side="left")

    btn_init = tk.Button(
        btn_frame,
        text="Subir Master_Inicial (1ª vez)",
        padx=12,
        pady=8,
        command=lambda: run_task(accion_inicial),
    )
    btn_init.pack(side="right")

    root.mainloop()


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Procesador semanal TD_NIÑO para CITEN")
    parser.add_argument("--cli", action="store_true", help="Ejecuta en consola sin ventana gráfica")
    parser.add_argument("--td", type=str, default="", help="Ruta al archivo TD_NIÑO*.xlsx")
    parser.add_argument("--url", type=str, default="", help="URL del Web App de Google Apps Script")
    parser.add_argument("--export-json", type=str, default="", help="Solo extrae y guarda JSON sin enviar")
    args = parser.parse_args()

    if args.cli:
        td_path = args.td or find_latest_td(".")
        if not td_path:
            raise FileNotFoundError("No se encontró TD_NIÑO*.xlsx")
        regs = procesar_td_para_envio(td_path)
        if args.export_json:
            save_json(args.export_json, regs)
            print(f"Guardado en {args.export_json}")
        elif args.url:
            print(enviar_lotes_a_apps_script(args.url, regs))
    else:
        launch_gui()
