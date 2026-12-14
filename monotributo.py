"""
Control de monotributo - lee las facturas PDF (QR de ARCA) desde Google Drive (o desde la carpeta
"facturas" del repositorio), actualiza los datos, genera el Excel y el RESUMEN.md, y avisa por mail
si alguien pasa a ALERTA/EXCEDIDO.
"""
import base64
import configparser
import io
import json
import os
import re
import shutil
import smtplib
import ssl
import sys
import tempfile
import time
import urllib.request
from dataclasses import dataclass
from datetime import date, datetime
from email.message import EmailMessage
from pathlib import Path
from urllib.parse import parse_qs, urlparse

import cv2
try:
    import pymupdf as fitz  # PyMuPDF (nombre nuevo)
except ImportError:  # versiones viejas
    import fitz
import numpy as np
import pandas as pd

import planilla

BASE = Path(__file__).resolve().parent
DATOS = BASE / "datos"
ENTRADA, PROCESADAS, ERRORES = BASE / "facturas", BASE / "procesadas", BASE / "con_error"
F_TRAB, F_TOPES, F_FAC = DATOS / "trabajadores.csv", DATOS / "topes.csv", DATOS / "facturas.csv"
ESTADO = DATOS / "estado.json"
F_DRIVE = DATOS / "drive_procesados.json"
F_HIST = DATOS / "historico.csv"
F_RECEPTORES = DATOS / "receptores.csv"
EXCEL = BASE / "Control_Monotributo_SERVELEC.xlsx"
RESUMEN_MD = BASE / "RESUMEN.md"
LOG = BASE / "registro.log"
CONFIG = BASE / "config.ini"

TIPOS = {
    1: "Factura A", 2: "Nota de Débito A", 3: "Nota de Crédito A",
    6: "Factura B", 7: "Nota de Débito B", 8: "Nota de Crédito B",
    11: "Factura C", 12: "Nota de Débito C", 13: "Nota de Crédito C",
    51: "Factura M", 52: "Nota de Débito M", 53: "Nota de Crédito M",
    201: "Factura de Crédito MiPyME A", 202: "Nota de Débito MiPyME A", 203: "Nota de Crédito MiPyME A",
    206: "Factura de Crédito MiPyME B", 207: "Nota de Débito MiPyME B", 208: "Nota de Crédito MiPyME B",
    211: "Factura de Crédito MiPyME C", 212: "Nota de Débito MiPyME C", 213: "Nota de Crédito MiPyME C",
}
NOTAS_DE_CREDITO = {3, 8, 13, 53, 203, 208, 213}
RECIBOS = {4, 9, 15, 54}  # los recibos documentan un cobro: no se suman como facturación
RANGO = {"OK": 0, "FALTA TOPE": 0, "ALERTA": 1, "EXCEDIDO": 2}
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
COLUMNAS_FAC = ["clave", "fecha", "cuit", "comprobante", "pto_vta", "numero", "importe", "moneda",
                "archivo", "cargado", "receptor_doc", "receptor", "concepto"]


# ------------------------------------------------------------------ utilidades
def log(msg):
    print(msg)
    with open(LOG, "a", encoding="utf-8") as f:
        f.write(f"{datetime.now():%Y-%m-%d %H:%M:%S}  {msg}\n")


def pesos(v):
    return "$ " + f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def cuit_fmt(c):
    s = str(int(c)).zfill(11)
    return f"{s[:2]}-{s[2:10]}-{s[10]}"


def numero(txt):
    """Acepta 12009410.45 / 12.009.410,45 / $ 12009410,45"""
    s = str(txt).replace("$", "").replace(" ", "").strip()
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".")
    elif "," in s:
        s = s.replace(",", ".")
    return float(s)


def hoy_argentina():
    try:
        from zoneinfo import ZoneInfo
        return datetime.now(ZoneInfo("America/Argentina/Buenos_Aires")).date()
    except Exception:
        return date.today()


def _umbral(txt):
    v = float(str(txt).replace("%", "").replace(",", ".").strip() or 0.8)
    return v / 100 if v > 1 else v


def leer_config():
    cp = configparser.ConfigParser(interpolation=None)  # permite '%' en los valores
    cp.read(CONFIG, encoding="utf-8")
    g = cp["general"] if cp.has_section("general") else {}
    return {
        "empresa": g.get("empresa", "SERVELEC"),
        "umbral": _umbral(g.get("umbral", "0.80")),
        "vigencia": g.get("topes_vigencia", ""),
        "periodo": g.get("periodo", "anio").strip().lower(),
        "mail": cp["email"] if cp.has_section("email") else {},
    }


# ------------------------------------------------------------------ datos (CSV)
def leer_csv(ruta):
    """Lee un CSV (separado por coma o punto y coma) como texto. Si falla, avisa y devuelve una tabla vacía."""
    if not ruta.exists():
        return pd.DataFrame()
    try:
        with open(ruta, encoding="utf-8-sig") as f:
            primera = f.readline()
        sep = ";" if primera.count(";") > primera.count(",") else ","
        df = pd.read_csv(ruta, dtype=str, encoding="utf-8-sig", sep=sep, index_col=False,
                         on_bad_lines="warn").fillna("")
    except Exception as e:
        if ruta.stat().st_size:
            print(f"[AVISO] No pude leer {ruta.name}: {e}")
        return pd.DataFrame()
    df.columns = [c.strip().lower() for c in df.columns]
    return df


def cargar_trabajadores():
    df, out = leer_csv(F_TRAB), []
    for _, r in df.iterrows():
        cuit = re.sub(r"\D", "", r.get("cuit", ""))
        if cuit:
            out.append({"cuit": int(cuit), "nombre": r.get("nombre", "").strip(),
                        "cat": r.get("categoria", "").strip().upper()})
    return out


def cargar_topes():
    df, out = leer_csv(F_TOPES), []
    for _, r in df.iterrows():
        if r.get("categoria", "").strip() and r.get("tope", "").strip():
            out.append((r["categoria"].strip().upper(), numero(r["tope"])))
    return out


def cargar_facturas():
    df = leer_csv(F_FAC)
    if df.empty:
        return pd.DataFrame(columns=COLUMNAS_FAC)
    for c in COLUMNAS_FAC:
        if c not in df.columns:
            df[c] = ""
    df["fecha"] = pd.to_datetime(df["fecha"]).dt.date
    df["cargado"] = pd.to_datetime(df["cargado"]).dt.date
    df["cuit"] = df["cuit"].astype("int64")
    df["pto_vta"] = df["pto_vta"].astype(int)
    df["numero"] = df["numero"].astype("int64")
    df["importe"] = df["importe"].astype(float)
    return df[COLUMNAS_FAC]


def cargar_historico():
    """Facturación anterior al uso de los PDF (una fila por comprobante o por mes).
    Columnas: cuit, fecha, importe y, si se tienen, tipo (código: 11, 13...), pto_vta, numero, receptor_doc.
    La fecha puede ser un día (2026-03-15) o un mes completo (2026-03 = total de ese mes)."""
    df, out = leer_csv(F_HIST), []
    for i, r in df.iterrows():
        cuit = re.sub(r"\D", "", r.get("cuit", ""))
        valor = (r.get("fecha") or r.get("mes") or "").strip()
        if not cuit or not valor or not r.get("importe", "").strip():
            continue
        try:
            if len(valor) <= 7:
                fecha, texto = pd.Period(valor, "M").end_time.date(), "Histórico (total del mes)"
            else:
                if "/" in valor:
                    fecha = datetime.strptime(valor[:10], "%d/%m/%Y").date()
                else:
                    fecha = date.fromisoformat(valor[:10])
                texto = "Histórico (factura)"
            importe = numero(r["importe"])
            tipo = int(re.sub(r"\D", "", r.get("tipo", "")) or 0)
            pto = int(re.sub(r"\D", "", r.get("pto_vta", "")) or 0)
            nro = int(re.sub(r"\D", "", r.get("numero", "")) or 0)
        except ValueError:
            print(f"[AVISO] historico.csv: fila ignorada (revisar fecha o importe): {dict(r)}")
            continue
        if tipo and pto and nro:  # misma clave que la de un PDF: así no se cuenta dos veces
            clave, texto = f"{int(cuit)}-{pto:05d}-{tipo}-{nro}", TIPOS.get(tipo, f"Tipo {tipo}")
        else:
            clave = f"HIST-{cuit}-{fecha}-{i}"
        out.append({"clave": clave, "fecha": fecha, "cuit": int(cuit), "comprobante": texto,
                    "pto_vta": pto, "numero": nro, "importe": importe, "moneda": "PES",
                    "archivo": "historico.csv", "cargado": hoy_argentina(),
                    "receptor_doc": re.sub(r"\D", "", r.get("receptor_doc", "")),
                    "receptor": "", "concepto": ""})
    return pd.DataFrame(out, columns=COLUMNAS_FAC)


def mapa_receptores(*tablas):
    """CUIT/DNI del receptor -> nombre, desde datos/receptores.csv y desde lo ya cargado."""
    m = {}
    for _, r in leer_csv(F_RECEPTORES).iterrows():
        d = re.sub(r"\D", "", r.get("doc", ""))
        if d and r.get("nombre", "").strip():
            m[d] = r["nombre"].strip()
    for t in tablas:
        for d, n in zip(t["receptor_doc"], t["receptor"]):
            d, n = re.sub(r"\D", "", str(d)), str(n).strip()
            if d and n and d != "0":
                m.setdefault(d, n)
    return m


# ------------------------------------------------------------------ lectura del QR
def _decodificar_qr(gris):
    detectores = [cv2.QRCodeDetector()]
    if hasattr(cv2, "QRCodeDetectorAruco"):  # más robusto con QR chicos (OpenCV 4.8 o más nuevo)
        detectores.append(cv2.QRCodeDetectorAruco())
    for img in (gris, cv2.threshold(gris, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)[1]):
        for detector in detectores:
            try:
                texto, _, _ = detector.detectAndDecode(img)
            except cv2.error:
                continue
            if texto:
                return texto
    return ""


def extraer_url_qr(pdf):
    doc = fitz.open(str(pdf))
    for pagina in list(doc)[:2]:
        for dpi in (150, 220, 300, 400):
            pix = pagina.get_pixmap(dpi=dpi)
            arr = np.frombuffer(pix.samples, np.uint8).reshape(pix.height, pix.width, pix.n)
            if pix.n == 1:
                gris = arr[:, :, 0].copy()
            elif pix.n == 4:
                gris = cv2.cvtColor(arr, cv2.COLOR_RGBA2GRAY)
            else:
                gris = cv2.cvtColor(arr, cv2.COLOR_RGB2GRAY)
            texto = _decodificar_qr(gris)
            if texto:
                return texto
    raise ValueError("no se encontró ningún código QR en el PDF")


def _valor_tras_etiqueta(lineas, patron):
    for i, l in enumerate(lineas):
        if re.search(patron, l, re.I):
            resto = l.split(":", 1)[1].strip() if ":" in l else ""
            if resto:
                return " ".join(resto.split())
            for sig in lineas[i + 1:i + 4]:
                if not sig.endswith(":") and not re.match(r"(condici|domicilio|cuit|ingresos|fecha)", sig, re.I):
                    return " ".join(sig.split())
    return ""


def _concepto(pagina, lineas):
    """Primer renglón del detalle de la factura (por ejemplo 'Honorarios')."""
    palabras = ("producto", "servicio", "descrip")
    try:  # 1) tabla del detalle
        for t in pagina.find_tables().tables:
            filas = t.extract()
            for k, fila in enumerate(filas):
                celdas = [(c or "").strip().lower() for c in fila]
                cols = [j for j, c in enumerate(celdas) if any(p in c for p in palabras)]
                if cols:
                    for f2 in filas[k + 1:]:
                        v = (f2[cols[0]] or "").strip() if cols[0] < len(f2) else ""
                        if v:
                            return " ".join(v.split())
    except Exception:
        pass
    ruido = re.compile(r"^(c[oó]digo|producto\s*/\s*servicio|cantidad|u\.?\s*medida|precio\s*unit\.?|"
                       r"%\s*bonif\.?|imp\.?\s*bonif\.?|subtotal|unidades?|otras unidades|horas?)$", re.I)
    for i, l in enumerate(lineas):  # 2) por el texto
        if re.search(r"producto\s*/\s*servicio", l, re.I):
            for sig in lineas[i + 1:i + 15]:
                if re.match(r"(subtotal|importe|total)\s*:", sig, re.I):
                    break
                if re.search(r"[A-Za-zÁÉÍÓÚÑáéíóúñ]{3,}", sig) and not ruido.match(sig.strip(": ")):
                    return " ".join(sig.split())
    return ""


def _texto_con_espacios(pagina):
    """Líneas de texto de la página. Si el PDF no trae caracteres de espacio, los reconstruye
    mirando la separación entre letras (así 'Honorariosprofesionales' vuelve a ser 'Honorarios profesionales')."""
    lineas = []
    try:
        for bloque in pagina.get_text("rawdict")["blocks"]:
            for linea in bloque.get("lines", []):
                texto, prev = "", None
                for span in linea["spans"]:
                    for ch in span["chars"]:
                        c = ch["c"]
                        if c == " ":
                            if texto and not texto.endswith(" "):
                                texto += " "
                            prev = ch
                            continue
                        if prev is not None and prev["c"] != " ":
                            hueco = ch["bbox"][0] - prev["bbox"][2]
                            if hueco > 0.18 * (span.get("size") or 10) and not texto.endswith(" "):
                                texto += " "
                        texto += c
                        prev = ch
                if texto.strip():
                    lineas.append(texto.strip())
    except Exception:
        pass
    if not lineas:
        lineas = [l.strip() for l in pagina.get_text("text").splitlines() if l.strip()]
    return lineas


def _arreglar_espacios(texto, lineas):
    """Si 'texto' salió pegado (sin espacios), lo busca en las líneas ya reconstruidas y devuelve esa versión."""
    if not texto or " " in texto or len(texto) < 12:
        return texto
    clave = texto.replace(" ", "")
    for l in lineas:
        sin = l.replace(" ", "")
        i = sin.find(clave)
        if i < 0:
            continue
        # recorre la línea contando solo los caracteres que no son espacio
        cuenta, ini, fin = 0, None, None
        for pos, c in enumerate(l):
            if c == " ":
                continue
            if cuenta == i:
                ini = pos
            cuenta += 1
            if cuenta == i + len(clave):
                fin = pos + 1
                break
        if ini is not None and fin is not None:
            return " ".join(l[ini:fin].split())
    return texto


def datos_del_texto(pdf):
    """Lee del texto del PDF el nombre del receptor y el concepto. Si no se puede, devuelve vacío."""
    try:
        pagina = fitz.open(str(pdf))[0]
        lineas = _texto_con_espacios(pagina)
        receptor = _valor_tras_etiqueta(lineas, r"apellido y nombre\s*/\s*raz[oó]n social")
        concepto = _arreglar_espacios(_concepto(pagina, lineas), lineas)
        return _arreglar_espacios(receptor, lineas), concepto
    except Exception:
        return "", ""


def leer_comprobante(pdf, nombre=None, mapa=None):
    url = extraer_url_qr(pdf)
    p = parse_qs(urlparse(url).query).get("p")
    if not p:
        raise ValueError("el QR no es de un comprobante de ARCA")
    b64 = p[0].replace(" ", "+").replace("-", "+").replace("_", "/")
    d = json.loads(base64.b64decode(b64 + "=" * (-len(b64) % 4)))
    tipo, importe = int(d["tipoCmp"]), float(d["importe"])
    if tipo in RECIBOS:
        raise ValueError("es un recibo, no una factura: no se suma")
    if str(d.get("moneda", "PES")).upper() != "PES":
        importe *= float(d.get("ctz", 1))
    if tipo in NOTAS_DE_CREDITO:
        importe = -abs(importe)
    doc_rec = re.sub(r"\D", "", str(d.get("nroDocRec", "") or ""))
    doc_rec = "" if doc_rec.strip("0") == "" else doc_rec
    receptor_txt, concepto = datos_del_texto(pdf)
    if not doc_rec and str(d.get("tipoDocRec", "")) == "99":
        receptor = "Consumidor final"
    else:
        receptor = (mapa or {}).get(doc_rec) or receptor_txt
    return {
        "clave": f'{int(d["cuit"])}-{int(d["ptoVta"]):05d}-{tipo}-{int(d["nroCmp"])}',
        "fecha": date.fromisoformat(d["fecha"]), "cuit": int(d["cuit"]),
        "comprobante": TIPOS.get(tipo, f"Tipo {tipo}"), "pto_vta": int(d["ptoVta"]),
        "numero": int(d["nroCmp"]), "importe": round(importe, 2),
        "moneda": str(d.get("moneda", "PES")), "archivo": nombre or pdf.name, "cargado": hoy_argentina(),
        "receptor_doc": doc_rec, "receptor": receptor, "concepto": concepto,
    }


# ------------------------------------------------------------------ cálculos
def calcular(trab, topes_lista, fac, umbral, hoy, periodo="anio"):
    topes = dict(topes_lista)
    if periodo.startswith("mov"):  # últimos 12 meses móviles
        inicio = (pd.Timestamp(hoy.year, hoy.month, 1) - pd.DateOffset(months=11)).date()
        meses = list(pd.period_range(end=pd.Period(hoy, "M"), periods=12, freq="M"))
    else:  # año calendario: enero a diciembre del año en curso
        inicio = date(hoy.year, 1, 1)
        meses = list(pd.period_range(start=pd.Period(inicio, "M"), periods=12, freq="M"))
    en_periodo = fac[(fac["fecha"] >= inicio) & (fac["fecha"] <= hoy)].copy()
    en_periodo["mes"] = [pd.Period(f, "M") for f in en_periodo["fecha"]]
    hace90 = (pd.Timestamp(hoy) - pd.Timedelta(days=90)).date()

    estados, matriz = [], {}
    for t in trab:
        mias = en_periodo[en_periodo["cuit"] == t["cuit"]]
        matriz[t["cuit"]] = [round(float(mias.loc[mias["mes"] == m, "importe"].sum()), 2) for m in meses]
        total = round(float(mias["importe"].sum()), 2)
        tope = topes.get(t["cat"])
        uso = total / tope if tope else None
        disp = tope - total if tope else None
        estado = ("FALTA TOPE" if tope is None else "EXCEDIDO" if uso >= 1
                  else "ALERTA" if uso >= umbral else "OK")
        ritmo = round(float(mias.loc[mias["fecha"] > hace90, "importe"].sum()) / 3, 2)
        if tope is None or ritmo <= 0:
            meses_tope = None
        else:
            meses_tope = 0 if disp <= 0 else disp / ritmo
        estados.append({"cuit": t["cuit"], "nombre": t["nombre"], "cat": t["cat"], "tope": tope,
                        "total": total, "disp": disp, "uso": uso, "estado": estado, "ritmo": ritmo,
                        "meses_tope": meses_tope, "ultima": mias["fecha"].max() if len(mias) else None})
    estados.sort(key=lambda x: (-RANGO[x["estado"]], -(x["uso"] or 0)))
    return estados, matriz, inicio, meses


# ------------------------------------------------------------------ salidas
def escribir_resumen_md(cfg, hoy, meses, estados, sin_registrar, n_errores):
    ico = {"OK": "🟢", "ALERTA": "🟡", "EXCEDIDO": "🔴", "FALTA TOPE": "⚪"}
    cuenta = lambda e: sum(1 for x in estados if x["estado"] == e)
    L = [f"# Control de Monotributo — {cfg['empresa']}", "",
         f"**Actualizado:** {hoy:%d/%m/%Y} · **Período:** {meses[0].start_time:%m/%Y} a {meses[-1].start_time:%m/%Y}", "",
         f"🟢 En regla: **{cuenta('OK')}** · 🟡 En alerta: **{cuenta('ALERTA')}** · "
         f"🔴 Excedidos: **{cuenta('EXCEDIDO')}**", "",
         "| Estado | Trabajador | Cat. | Facturado | Tope | Uso | Disponible |", "|---|---|:-:|--:|--:|--:|--:|"]
    for x in estados:
        uso = f"{x['uso']:.1%}" if x["uso"] is not None else "-"
        tope = pesos(x["tope"]) if x["tope"] else "-"
        disp = pesos(x["disp"]) if x["disp"] is not None else "-"
        L.append(f"| {ico[x['estado']]} {x['estado']} | {x['nombre']} | {x['cat']} | "
                 f"{pesos(x['total'])} | {tope} | {uso} | {disp} |")
    if sin_registrar:
        L += ["", "⚠️ CUIT con facturas que no están en `datos/trabajadores.csv`: "
              + ", ".join(cuit_fmt(c) for c in sorted(sin_registrar))]
    if n_errores:
        L += ["", f"⚠️ {n_errores} PDF no se pudieron leer en la última ejecución (quedaron en `con_error`)."]
    L += ["", "_Detalle y gráficos en `Control_Monotributo_SERVELEC.xlsx`._"]
    RESUMEN_MD.write_text("\n".join(L) + "\n", encoding="utf-8")


def mostrar(estados):
    print("\n" + "=" * 78)
    print(f"{'Trabajador':<28}{'Cat':<5}{'Facturado':>20}{'Uso':>8}  Estado")
    print("-" * 78)
    for x in estados:
        uso = f"{x['uso']:.1%}" if x["uso"] is not None else "-"
        print(f"{x['nombre'][:27]:<28}{x['cat']:<5}{pesos(x['total']):>20}{uso:>8}  {x['estado']}")
    print("=" * 78)


def _enviar_smtp(msg, servidor, puerto, usuario, clave):
    """Prueba primero el puerto configurado (587 con STARTTLS) y después el 465 (SSL), con un reintento
    por vía. Devuelve None si salió bien o un texto con el motivo del fallo."""
    vias = [(puerto, puerto == 465)]
    otra = 465 if puerto != 465 else 587
    vias.append((otra, otra == 465))
    errores = []
    for pto, ssl_directo in vias:
        for intento in (1, 2):
            etapa = "conectar"
            try:
                if ssl_directo:
                    s = smtplib.SMTP_SSL(servidor, pto, timeout=30, context=ssl.create_default_context())
                else:
                    s = smtplib.SMTP(servidor, pto, timeout=30)
                with s:
                    s.ehlo()
                    if not ssl_directo:
                        etapa = "STARTTLS"
                        s.starttls(context=ssl.create_default_context())
                        s.ehlo()
                    etapa = "iniciar sesión"
                    s.login(usuario, clave)
                    etapa = "enviar"
                    s.send_message(msg)
                return None
            except smtplib.SMTPAuthenticationError as e:
                # la clave o el usuario están mal: reintentar por otra vía no sirve
                return (f"Gmail rechazó el usuario o la clave ({e.smtp_code}). Hace falta una 'contraseña de aplicación' "
                        f"de {usuario} (16 letras, sin espacios) cargada en el secret SMTP_CLAVE, y SMTP_USUARIO "
                        f"tiene que ser esa misma cuenta.")
            except Exception as e:
                errores.append(f"puerto {pto}, al {etapa}: {type(e).__name__}: {e}")
                time.sleep(3)
    return "; ".join(errores)


def _enviar_webhook(url, token, asunto, texto):
    """Manda el aviso a un Apps Script de Google (corre dentro de la cuenta de la empresa y envía el mail).
    Devuelve None si salió bien o un texto con el motivo del fallo."""
    datos = json.dumps({"token": token, "asunto": asunto, "texto": texto}).encode("utf-8")
    error = ""
    for intento in (1, 2):
        try:
            req = urllib.request.Request(url, data=datos, headers={"Content-Type": "application/json"}, method="POST")
            with urllib.request.urlopen(req, timeout=60) as r:
                cuerpo = r.read().decode("utf-8", "replace")
            try:
                resp = json.loads(cuerpo)
            except ValueError:
                return ("el Apps Script no devolvió la respuesta esperada (¿la URL es la de la 'aplicación web' y el acceso "
                        "es 'Cualquier persona'?). Respuesta: " + cuerpo[:150].replace("\n", " "))
            if resp.get("ok"):
                return None
            return "el Apps Script respondió: " + str(resp.get("error", resp))
        except Exception as e:
            error = f"{type(e).__name__}: {e}"
            time.sleep(3)
    return error


def enviar_avisos(cfg, estados):
    m = cfg["mail"]
    if str(m.get("activar", "no")).strip().lower() not in ("si", "sí", "yes", "true", "1"):
        return
    usuario = (os.environ.get("SMTP_USUARIO") or m.get("usuario", "")).strip()
    # las contraseñas de aplicación de Google se muestran con espacios (o con espacios "duros" al copiar): se sacan
    clave = re.sub(r"\s+", "", os.environ.get("SMTP_CLAVE") or m.get("clave", ""))
    destinos = ", ".join(d.strip() for d in re.split(r"[,;\s]+", os.environ.get("SMTP_DESTINATARIOS") or m.get("destinatarios", "")) if d.strip())
    servidor = (m.get("servidor", "") or "").strip() or "smtp.gmail.com"
    try:
        puerto = int(str(m.get("puerto", "587")).strip() or 587)
    except ValueError:
        puerto = 587
    url_web = (os.environ.get("APPS_SCRIPT_URL") or m.get("apps_script_url", "")).strip()
    token_web = (os.environ.get("APPS_SCRIPT_TOKEN") or m.get("apps_script_token", "")).strip()
    if url_web:
        if not token_web:
            log("Avisos por mail: falta el secret APPS_SCRIPT_TOKEN.")
            print("::warning title=Mail no enviado::Falta el secret APPS_SCRIPT_TOKEN")
            return
    elif not (usuario and clave and destinos):
        faltan = [n for n, v in (("SMTP_USUARIO", usuario), ("SMTP_CLAVE", clave), ("SMTP_DESTINATARIOS", destinos)) if not v]
        log("Avisos por mail activados pero faltan: " + ", ".join(faltan) + ".")
        print("::warning title=Mail no enviado::Faltan secrets: " + ", ".join(faltan))
        return
    try:
        previo = json.loads(ESTADO.read_text(encoding="utf-8")) if ESTADO.exists() else {}
    except Exception:
        previo = {}
    nuevos = [x for x in estados if RANGO[x["estado"]] > RANGO.get(previo.get(str(x["cuit"]), "OK"), 0)]
    if nuevos:
        cuerpo = ["Cambios detectados en el control de monotributo:\n"]
        for x in nuevos:
            cuerpo.append(f"- {x['nombre']} ({cuit_fmt(x['cuit'])}), categoría {x['cat']}: {x['estado']} - "
                          f"{pesos(x['total'])} de {pesos(x['tope'])} ({x['uso']:.1%})")
        msg = EmailMessage()
        msg["Subject"] = f"Monotributo: {len(nuevos)} trabajador(es) en alerta o excedidos"
        msg["From"], msg["To"] = usuario, destinos
        msg.set_content("\n".join(cuerpo))
        if url_web:
            error = _enviar_webhook(url_web, token_web, msg["Subject"], "\n".join(cuerpo))
            destinos = "los destinatarios del Apps Script"
        else:
            error = _enviar_smtp(msg, servidor, puerto, usuario, clave)
        if error:
            log(f"No se pudo enviar el mail: {error}")
            print(f"::warning title=Mail no enviado::{error}")
            return  # no se guarda el estado: en la próxima ejecución se vuelve a intentar
        log(f"Mail de aviso enviado a {destinos} ({len(nuevos)} trabajador/es).")
    # el estado guardado baja si mejora (así vuelve a avisar si empeora de nuevo)
    ESTADO.write_text(json.dumps({str(x["cuit"]): x["estado"] for x in estados}), encoding="utf-8")


# ------------------------------------------------------------------ de dónde salen los PDF
@dataclass
class Item:
    id: str
    nombre: str
    ruta: Path


def mover(archivo, carpeta):
    destino = carpeta / archivo.name
    if destino.exists():
        destino = carpeta / f"{archivo.stem}_{datetime.now():%H%M%S}{archivo.suffix}"
    shutil.move(str(archivo), str(destino))


class OrigenLocal:
    """PDF subidos a la carpeta 'facturas' del repositorio (alternativa a Drive)."""
    nombre = "carpeta facturas del repositorio"

    def pendientes(self):
        ENTRADA.mkdir(exist_ok=True)
        return [Item(str(p), p.name, p) for p in sorted(ENTRADA.iterdir()) if p.suffix.lower() == ".pdf"]

    def terminar(self, item, resultado):
        destino = ERRORES if resultado == "error" else PROCESADAS
        destino.mkdir(exist_ok=True)
        mover(item.ruta, destino)


class OrigenDrive:
    """PDF guardados en una carpeta de Google Drive compartida con la cuenta de servicio."""
    nombre = "Google Drive"

    def __init__(self, servicio, carpeta_id, tmp):
        self.s, self.carpeta, self.tmp = servicio, carpeta_id, Path(tmp)
        self.hechos = json.loads(F_DRIVE.read_text(encoding="utf-8")) if F_DRIVE.exists() else {}
        self.sub = {n: self._buscar_subcarpeta(n) for n in ("procesadas", "con_error")}

    @classmethod
    def desde_entorno(cls, tmp):
        from google.oauth2 import service_account
        from googleapiclient.discovery import build
        info = json.loads(os.environ["GOOGLE_CREDENTIALS"])
        creds = service_account.Credentials.from_service_account_info(
            info, scopes=["https://www.googleapis.com/auth/drive"])
        servicio = build("drive", "v3", credentials=creds, cache_discovery=False)
        return cls(servicio, os.environ["DRIVE_FOLDER_ID"].strip(), tmp)

    def _listar(self, q):
        out, token = [], None
        while True:
            r = self.s.files().list(q=q, fields="nextPageToken, files(id, name)", pageSize=100,
                                    pageToken=token, supportsAllDrives=True,
                                    includeItemsFromAllDrives=True).execute()
            out += r.get("files", [])
            token = r.get("nextPageToken")
            if not token:
                return out

    def _buscar_subcarpeta(self, nombre):
        q = (f"'{self.carpeta}' in parents and trashed=false and name='{nombre}' "
             "and mimeType='application/vnd.google-apps.folder'")
        r = self._listar(q)
        return r[0]["id"] if r else None

    def _descargar(self, file_id):
        from googleapiclient.http import MediaIoBaseDownload
        buf = io.BytesIO()
        dl = MediaIoBaseDownload(buf, self.s.files().get_media(fileId=file_id, supportsAllDrives=True))
        listo = False
        while not listo:
            _, listo = dl.next_chunk()
        return buf.getvalue()

    def _mover(self, file_id, destino):
        self.s.files().update(fileId=file_id, addParents=destino, removeParents=self.carpeta,
                              supportsAllDrives=True, fields="id").execute()

    def subir_informe(self, ruta):
        """Deja el Excel en la carpeta de Drive (lo actualiza si ya está) para verlo sin bajarlo de GitHub."""
        from googleapiclient.http import MediaFileUpload
        nombre = Path(ruta).name
        media = MediaFileUpload(str(ruta), mimetype=XLSX_MIME)
        q = f"'{self.carpeta}' in parents and trashed=false and name='{nombre}'"
        existentes = self._listar(q)
        if existentes:
            self.s.files().update(fileId=existentes[0]["id"], media_body=media,
                                  supportsAllDrives=True, fields="id").execute()
            return "actualizado"
        self.s.files().create(body={"name": nombre, "parents": [self.carpeta]}, media_body=media,
                              supportsAllDrives=True, fields="id").execute()
        return "creado"

    def pendientes(self):
        q = f"'{self.carpeta}' in parents and trashed=false and mimeType='application/pdf'"
        items = []
        for f in self._listar(q):
            if f["id"] in self.hechos:
                continue
            ruta = self.tmp / f"{f['id']}.pdf"
            ruta.write_bytes(self._descargar(f["id"]))
            items.append(Item(f["id"], f["name"], ruta))
        return items

    def terminar(self, item, resultado):
        # Se anota siempre qué PDF ya se vio (así no se relee aunque no se pueda mover en Drive)
        self.hechos[item.id] = {"nombre": item.nombre, "resultado": resultado,
                                "fecha": hoy_argentina().isoformat()}
        F_DRIVE.write_text(json.dumps(self.hechos, indent=1, ensure_ascii=False), encoding="utf-8")
        destino = self.sub["con_error" if resultado == "error" else "procesadas"]
        if destino:
            try:
                self._mover(item.id, destino)
            except Exception as e:
                log(f"[AVISO] No pude mover '{item.nombre}' dentro de Drive: {e}")


# ------------------------------------------------------------------ principal
def main():
    DATOS.mkdir(exist_ok=True)
    cfg, hoy = leer_config(), hoy_argentina()
    trab, topes, fac = cargar_trabajadores(), cargar_topes(), cargar_facturas()
    hist = cargar_historico()
    sin_num = hist[hist["numero"] == 0] if not hist.empty else hist  # filas del histórico sin número de factura
    hasta = sin_num.groupby("cuit")["fecha"].max().to_dict() if not sin_num.empty else {}
    mapa = mapa_receptores(fac, hist)
    if not topes:
        sys.exit("Falta datos/topes.csv (o está vacío).")
    if not trab:
        print("[AVISO] datos/trabajadores.csv está vacío o no se pudo leer: el informe saldrá sin trabajadores.")

    tmp = tempfile.TemporaryDirectory()
    origenes, hubo_fallo = [OrigenLocal()], False
    if os.environ.get("GOOGLE_CREDENTIALS") and os.environ.get("DRIVE_FOLDER_ID"):
        try:
            origenes.append(OrigenDrive.desde_entorno(tmp.name))
        except Exception as e:
            log(f"[ERROR] No pude conectarme a Google Drive: {e}")
            hubo_fallo = True
    pendientes = []
    for o in origenes:
        try:
            pendientes += [(o, it) for it in o.pendientes()]
        except Exception as e:
            log(f"[ERROR] No pude leer los PDF de {o.nombre}: {e}")
            hubo_fallo = True

    claves = set(fac["clave"]) | (set(hist.loc[hist["numero"] != 0, "clave"]) if not hist.empty else set())
    agregadas, resultados = [], []
    for o, it in pendientes:
        try:
            c = leer_comprobante(it.ruta, it.nombre, mapa)
        except Exception as e:
            log(f"[ERROR] {it.nombre}: {e}")
            resultados.append((o, it, "error"))
            continue
        if c["fecha"] <= hasta.get(c["cuit"], date.min):
            log(f"[AVISO] {it.nombre}: es del {c['fecha']:%d/%m/%Y}, un mes que ya está en el histórico: no se suma.")
            resultados.append((o, it, "duplicado"))
        elif c["clave"] in claves:
            resultados.append((o, it, "duplicado"))
        else:
            claves.add(c["clave"])
            if c["receptor_doc"] and c["receptor"]:
                mapa.setdefault(c["receptor_doc"], c["receptor"])
            agregadas.append(c)
            resultados.append((o, it, "ok"))
    if agregadas:
        fac = pd.concat([fac, pd.DataFrame(agregadas)[COLUMNAS_FAC]], ignore_index=True)
        fac.sort_values(["fecha", "cuit", "numero"]).to_csv(F_FAC, index=False, encoding="utf-8", columns=COLUMNAS_FAC)
    for o, it, r in resultados:
        o.terminar(it, r)
    if pendientes:
        cuenta = lambda r: sum(1 for x in resultados if x[2] == r)
        log(f"PDF encontrados: {len(pendientes)} | cargados: {cuenta('ok')} | "
            f"duplicados: {cuenta('duplicado')} | con error: {cuenta('error')}")
        for c in agregadas:
            log(f"  + {cuit_fmt(c['cuit'])}  {c['comprobante']} {c['pto_vta']:05d}-{c['numero']:08d}  "
                f"{pesos(c['importe'])}")
    else:
        print("No hay PDF nuevos.")
    errores_pend = sum(1 for x in resultados if x[2] == "error")

    fac = pd.concat([fac, hist], ignore_index=True) if not hist.empty else fac
    estados, matriz, inicio, meses = calcular(trab, topes, fac, cfg["umbral"], hoy, cfg["periodo"])
    nombres = {t["cuit"]: t["nombre"] for t in trab}
    sin_registrar = set(fac["cuit"]) - set(nombres)
    registro = []
    for _, f in fac.sort_values(["fecha", "numero"], ascending=False).iterrows():
        doc = re.sub(r"\D", "", str(f["receptor_doc"]))
        receptor = f["receptor"] or mapa.get(doc) or ("" if doc else "(sin dato)")
        registro.append({"receptor": receptor, "receptor_doc": cuit_fmt(doc) if len(doc) == 11 else doc,
                         "concepto": f["concepto"], "fecha": f["fecha"], "cuit": int(f["cuit"]),
                         "trabajador": nombres.get(int(f["cuit"]), "No registrado"),
                         "tipo": f["comprobante"], "pto_vta": int(f["pto_vta"]) or None, "numero": int(f["numero"]) or None,
                         "importe": f["importe"], "moneda": f["moneda"], "archivo": f["archivo"],
                         "cargado": f["cargado"], "computa": inicio <= f["fecha"] <= hoy})
    try:
        planilla.construir(EXCEL, cfg["empresa"], cfg["umbral"], hoy, inicio, meses, estados, matriz,
                           registro, topes, cfg["vigencia"], sin_registrar, errores_pend)
    except PermissionError:
        sys.exit("El Excel está abierto. Cerralo y volvé a ejecutar.")
    escribir_resumen_md(cfg, hoy, meses, estados, sin_registrar, errores_pend)
    for o in origenes:
        if isinstance(o, OrigenDrive):
            try:
                log(f"Excel {o.subir_informe(EXCEL)} en la carpeta de Drive.")
            except Exception as e:
                log(f"[ERROR] No pude subir el Excel a Drive: {e}")
                if "quota" in str(e).lower():
                    log("   -> Subí a mano, UNA sola vez, el archivo Control_Monotributo_SERVELEC.xlsx a la carpeta "
                        "Facturas de Drive (descargalo de GitHub) y volvé a ejecutar: desde ahí se actualiza solo.")
                hubo_fallo = True
    for cuit in sin_registrar:
        print(f"[AVISO] El CUIT {cuit_fmt(cuit)} tiene facturas pero no está en trabajadores.csv")
    mostrar(estados)
    enviar_avisos(cfg, estados)
    if hubo_fallo:
        sys.exit("Hubo errores con Drive o con algún PDF (ver arriba): el control se generó con los datos disponibles.")


if __name__ == "__main__":
    main()
