#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
===============================================================================
 ACTUALIZAR CONSUMOS  --  Portal de Compras Corporativas (SANVER FORTE)
===============================================================================

 Lee los kardex del ERP que estan en las carpetas  Insumos_2025 / Insumos_2026
 (y cualquier otra  Insumos_AAAA  que agregues), quita los movimientos
 duplicados, revisa que cada mes traiga todos los almacenes, y escribe la hoja
 "Consumo mensual" que alimenta el portal.

 QUE ARREGLA respecto del proceso anterior (Salida insumos.xlsx):

  1. Los duplicados se detectan por la IDENTIDAD DEL MOVIMIENTO
     (clave + folio + movimiento + fecha/hora + cantidad + saldo + almacen),
     no por CONCAT(DESCRIPCION, FOLIO) comparado contra el renglon de arriba.
     La formula vieja dejaba pasar ~3,000 copias y borraba ~666 filas buenas.

  2. Avisa cuando a un mes le falta un almacen. Antes el mes incompleto se
     colaba y el portal leia "cero consumo" donde en realidad no habia dato.

  3. Usa la fecha/hora real del kardex, no el mes redondeado.

 COMO SE USA
  -----------
  Cada mes: bajas el kardex del ERP, lo guardas en la carpeta del año
  correspondiente y corres:

      python actualizar_consumos.py

  Puedes volver a dejar el mismo mes en dos archivos distintos: el script
  quita las copias. No hace falta borrar nada.

  Opciones:
      --base   RUTA    carpeta que contiene las Insumos_AAAA (por omision, la
                       carpeta donde esta este script)
      --salida RUTA    archivo .xlsx de salida
      --datos-json RUTA  si lo pasas, tambien actualiza la llave "mensual" de
                       ese datos.json para el portal
      --desde  AAAA-MM primer mes a incluir (por omision, todo)

 REQUISITOS
  ----------
  Python 3.9 o mas nuevo con openpyxl y lxml:
      pip install openpyxl lxml
===============================================================================
"""

import argparse
import collections
import datetime
import glob
import hashlib
import json
import os
import pickle
import re
import sys
import zipfile

try:
    from lxml import etree
except ImportError:
    sys.exit("Falta lxml.  Instalalo con:  pip install lxml")

NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"

# --------------------------------------------------------------------------
# PARAMETROS QUE PUEDES CAMBIAR
# --------------------------------------------------------------------------

# Movimientos que cuentan como consumo.  Decision de Fernando (oct 2026):
# cuentan TODOS los movimientos que descargan inventario.
# Si algun dia quieres excluir los ajustes de inventario, saca "AJUSTE (-)"
# de esta lista: hoy representa ~22% de la salida total.
MOVIMIENTOS_CONSUMO = None   # None = todos.  Ejemplo: {"FACTURA", "VENTA-MOS.", "INSUMO"}

# La cobertura se revisa a nivel ALMACEN / SUB ALMACEN y la lista de los que se
# esperan se saca sola de los datos: cada sub almacen se espera desde el primer
# mes en que aparece y hasta el ultimo mes cargado.  No hay lista fija que
# mantener; si abren un sub almacen nuevo, el script lo empieza a exigir solo.
ALMACENES_ESPERADOS = None

# Nombre de la hoja del kardex dentro de cada archivo del ERP.
HOJA_KARDEX = "RP03-04 Kardex de Productos por"

# Columnas del kardex que identifican UN movimiento.  Dos filas que coincidan
# en todas estas son el mismo movimiento exportado dos veces: OBSERVACIONES
# queda fuera a proposito, porque el ERP la llena distinto en cada extraccion
# (es lo que hacia invisible la duplicacion).
IDENTIDAD = ["CLAVE", "FOLIO", "NCRED/FACT", "MOVIMIENTO", "FECHA",
             "ENTRADA", "SALIDA", "SALDO", "COSTO/PRECIO", "COSTO PROMEDIO",
             "NOMBRE ALMACEN", "NOMBRE SUB ALMACEN"]

COLUMNAS = ["CLAVE", "DESCRIPCION", "UNIDAD", "CONTENIDO", "GRUPO", "MOVIMIENTO",
            "FOLIO", "NCRED/FACT", "FECHA", "ENTRADA", "SALIDA", "SALDO",
            "COSTO/PRECIO", "COSTO PROMEDIO", "OBSERVACIONES",
            "NOMBRE ALMACEN", "NOMBRE SUB ALMACEN"]

EPOCA = datetime.date(1899, 12, 30)
MESES_ES = ["ene", "feb", "mar", "abr", "may", "jun",
            "jul", "ago", "sep", "oct", "nov", "dic"]


# --------------------------------------------------------------------------
# LECTURA DE XLSX EN STREAMING  (los kardex pesan cientos de MB sin comprimir)
# --------------------------------------------------------------------------

def _cadenas_compartidas(z):
    if "xl/sharedStrings.xml" not in z.namelist():
        return []
    out = []
    with z.open("xl/sharedStrings.xml") as f:
        for _, el in etree.iterparse(f, events=("end",), tag=NS + "si"):
            out.append("".join(el.itertext()))
            el.clear()
            while el.getprevious() is not None:
                del el.getparent()[0]
    return out


def _indice_columna(ref):
    n = 0
    for ch in ref:
        if ch.isalpha():
            n = n * 26 + (ord(ch.upper()) - 64)
        else:
            break
    return n - 1


def _parte_de_hoja(z, nombre_hoja):
    """Devuelve la ruta interna del XML de la hoja que se llama nombre_hoja."""
    RNS = "{http://schemas.openxmlformats.org/package/2006/relationships}"
    ONS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
    mapa = {}
    for rel in etree.fromstring(z.read("xl/_rels/workbook.xml.rels")):
        if rel.tag == RNS + "Relationship":
            mapa[rel.get("Id")] = rel.get("Target")
    hojas = []
    raiz = etree.fromstring(z.read("xl/workbook.xml"))
    for hs in raiz.iter(NS + "sheets"):
        for sh in hs.iter(NS + "sheet"):
            hojas.append((sh.get("name") or "", sh.get(ONS + "id")))

    def ruta(rid):
        t = mapa.get(rid)
        if not t:
            return None
        t = t.lstrip("/")
        return t if t.startswith("xl/") else "xl/" + t

    for nom, rid in hojas:
        if nom.strip() == nombre_hoja.strip():
            return ruta(rid)
    # Si no aparece con ese nombre exacto y el libro trae una sola hoja, usala.
    if len(hojas) == 1:
        return ruta(hojas[0][1])
    for nom, rid in hojas:
        if "kardex" in nom.lower():
            return ruta(rid)
    return None


def _filas(z, parte, sst):
    with z.open(parte) as f:
        for _, el in etree.iterparse(f, events=("end",), tag=NS + "row"):
            vals = {}
            for c in el.iterchildren(NS + "c"):
                ci = _indice_columna(c.get("r") or "")
                t = c.get("t")
                v = c.find(NS + "v")
                if t == "s":
                    vals[ci] = sst[int(v.text)] if v is not None else None
                elif t == "inlineStr":
                    isx = c.find(NS + "is")
                    vals[ci] = "".join(isx.itertext()) if isx is not None else None
                else:
                    vals[ci] = v.text if v is not None else None
            yield vals
            el.clear()
            while el.getprevious() is not None:
                del el.getparent()[0]


def _a_numero(v):
    """Numero tolerante: el CSV del RP03-04-A trae '2,000.0000' y '$5.5080'."""
    if v is None or v == "":
        return 0.0
    try:
        return float(v)
    except (TypeError, ValueError):
        pass
    try:
        return float(str(v).replace("$", "").replace(",", "").strip() or 0)
    except ValueError:
        return 0.0


def _a_fecha(v):
    """El kardex guarda la fecha como numero de serie de Excel, con hora."""
    if v is None or v == "":
        return None
    try:
        serie = float(v)
    except (TypeError, ValueError):
        return None
    if serie <= 0:
        return None
    return EPOCA + datetime.timedelta(days=serie)


def leer_kardex(ruta):
    """Devuelve (lista de dicts, aviso).  Cada dict es un movimiento."""
    z = zipfile.ZipFile(ruta)
    parte = _parte_de_hoja(z, HOJA_KARDEX)
    if parte is None:
        return [], "no encontre la hoja del kardex"
    sst = _cadenas_compartidas(z)

    mapa = None
    salida = []
    for vals in _filas(z, parte, sst):
        textos = {str(v).strip(): i for i, v in vals.items() if isinstance(v, str)}
        if mapa is None:
            # El encabezado es la fila que trae CLAVE y DESCRIPCION.
            if "CLAVE" in textos and "DESCRIPCION" in textos:
                mapa = {c: textos[c] for c in COLUMNAS if c in textos}
                faltan = [c for c in COLUMNAS if c not in mapa]
                if "CLAVE" not in mapa or "SALIDA" not in mapa or "FECHA" not in mapa:
                    return [], "el encabezado no trae CLAVE / SALIDA / FECHA"
            continue
        clave = vals.get(mapa["CLAVE"])
        if clave is None or str(clave).strip() in ("", "CLAVE"):
            continue          # renglon de corte, subtotal o encabezado repetido
        fecha = _a_fecha(vals.get(mapa["FECHA"]))
        if fecha is None:
            continue
        reg = {}
        for c in COLUMNAS:
            i = mapa.get(c)
            reg[c] = vals.get(i) if i is not None else None
        reg["CLAVE"] = str(clave).strip()
        if reg["CLAVE"].endswith(".0"):
            reg["CLAVE"] = reg["CLAVE"][:-2]
        reg["FECHA"] = fecha
        reg["SALIDA"] = _a_numero(reg["SALIDA"])
        reg["ENTRADA"] = _a_numero(reg["ENTRADA"])
        reg["MOVIMIENTO"] = (reg["MOVIMIENTO"] or "").strip()
        reg["NOMBRE ALMACEN"] = (reg["NOMBRE ALMACEN"] or "").strip()
        reg["NOMBRE SUB ALMACEN"] = (reg["NOMBRE SUB ALMACEN"] or "").strip()
        salida.append(reg)
    if mapa is None:
        return [], "no encontre la fila de encabezados"
    return salida, None


# --------------------------------------------------------------------------
# KARDEX RP03-04-A  (refacciones)
# --------------------------------------------------------------------------
# El area de refacciones exporta OTRO reporte del ERP: el RP03-04-A.  Trae las
# mismas ideas con otros nombres, y dos cosas que el de insumos no tiene:
#   * la FECHA con dia y hora (el de insumos solo deja el mes)
#   * EXISTENCIA ACTUAL, el stock del articulo a la fecha de consulta
# La hoja Existencias del Stock no sirve para refacciones (reporta cero en
# 4,190 de 4,193 renglones), asi que la existencia de esas claves sale de aqui.

HOJA_KARDEX_A = "RP03-04-A Kardex de Productos p"

# nombre en el RP03-04-A  ->  nombre que usa el resto del script
MAPA_A = {
    "FECHA": "FECHA", "CLAVE": "CLAVE", "DESCRIPCION": "DESCRIPCION",
    "UNIDAD": "UNIDAD", "CONTENIDO": "CONTENIDO", "GRUPO": "GRUPO",
    "MOVIMIENTO": "MOVIMIENTO", "FOLIO": "FOLIO",
    "ENTRADA": "ENTRADA", "SALIDA": "SALIDA",
    "EXISTENCIA ACTUAL": "EXISTENCIA", "BACK ORDER": "BACKORDER",
    "COSTO / PRECIO": "COSTO/PRECIO", "OBSERVACIONES": "OBSERVACIONES",
    "ALMACÉN": "NOMBRE ALMACEN", "SUBALMACÉN": "NOMBRE SUB ALMACEN",
}

# El mismo reporte exportado a CSV sale con los encabezados internos del ERP.
# Esta es la correspondencia, verificada contra el XLSX del mismo periodo.
MAPA_A_CSV = {
    "Fecha2": "FECHA", "IDArticulo2": "CLAVE", "Descripcion": "DESCRIPCION",
    "Descripcion2": "MARCA", "Descripcion3": "UNIDAD", "PzasxUnidad9": "CONTENIDO",
    "Descripcion4": "GRUPO", "Descripcion7": "MOVIMIENTO", "Folio": "FOLIO",
    "PzasxUnidad3": "ENTRADA", "PzasxUnidad4": "SALIDA",
    "PzasxUnidad5": "EXISTENCIA", "PzasxUnidad6": "BACKORDER",
    "PzasxUnidad7": "COSTO/PRECIO", "Observaciones": "OBSERVACIONES",
    "Descripcion8": "NOMBRE ALMACEN", "Descripcion9": "NOMBRE SUB ALMACEN",
}


def _normaliza_a(reg):
    """Deja un registro del RP03-04-A con la forma que usa el resto."""
    for c in COLUMNAS:
        reg.setdefault(c, None)
    reg["CLAVE"] = str(reg["CLAVE"]).strip()
    if reg["CLAVE"].endswith(".0"):
        reg["CLAVE"] = reg["CLAVE"][:-2]
    # El costo viene '$4.1538' en el CSV y 4.1538 en el XLSX: hay que
    # normalizarlo o el mismo movimiento no se reconoce como copia.
    for c in ("ENTRADA", "SALIDA", "EXISTENCIA", "BACKORDER", "COSTO/PRECIO"):
        reg[c] = _a_numero(reg.get(c))
    reg["FOLIO"] = str(reg.get("FOLIO") or "").strip()
    reg["SALDO"] = reg["EXISTENCIA"]      # para la llave de identidad
    for c in ("MOVIMIENTO", "NOMBRE ALMACEN", "NOMBRE SUB ALMACEN"):
        reg[c] = (reg.get(c) or "").strip()
    reg["AREA"] = "REFACCIONES"
    return reg


def leer_kardex_a_xlsx(ruta):
    z = zipfile.ZipFile(ruta)
    parte = _parte_de_hoja(z, HOJA_KARDEX_A)
    if parte is None:
        return [], "no encontre la hoja del kardex RP03-04-A"
    sst = _cadenas_compartidas(z)
    mapa, salida = None, []
    for vals in _filas(z, parte, sst):
        textos = {str(v).strip(): i for i, v in vals.items() if isinstance(v, str)}
        if mapa is None:
            if "CLAVE" in textos and "DESCRIPCION" in textos:
                mapa = {MAPA_A[k]: i for k, i in textos.items() if k in MAPA_A}
                if not {"CLAVE", "SALIDA", "FECHA"} <= set(mapa):
                    return [], "el encabezado no trae CLAVE / SALIDA / FECHA"
            continue
        clave = vals.get(mapa["CLAVE"])
        if clave is None or str(clave).strip() in ("", "CLAVE"):
            continue
        fecha = _a_fecha(vals.get(mapa["FECHA"]))
        if fecha is None:
            continue
        reg = {k: vals.get(i) for k, i in mapa.items()}
        reg["FECHA"] = fecha
        salida.append(_normaliza_a(reg))
    if mapa is None:
        return [], "no encontre la fila de encabezados"
    return salida, None


def leer_kardex_a_csv(ruta):
    import csv as _csv
    salida = []
    with open(ruta, encoding="utf-8-sig", newline="") as f:
        lector = _csv.DictReader(f)
        if not lector.fieldnames or "IDArticulo2" not in lector.fieldnames:
            return [], "el CSV no tiene el encabezado del RP03-04-A"
        for d in lector:
            crudo = d.get("Fecha2") or ""
            fecha = None
            for fmt in ("%d/%m/%Y %H:%M:%S", "%d/%m/%Y", "%Y-%m-%d"):
                try:
                    fecha = datetime.datetime.strptime(crudo.strip(), fmt)
                    break
                except ValueError:
                    pass
            if fecha is None or not (d.get("IDArticulo2") or "").strip():
                continue
            # El XLSX del mismo reporte pierde la hora al convertirse (queda
            # solo la fecha).  Si aqui dejaramos un datetime, el mismo
            # movimiento exportado a CSV y a XLSX no se reconoceria como copia.
            fecha = fecha.date()
            reg = {dest: d.get(orig) for orig, dest in MAPA_A_CSV.items()}
            reg["FECHA"] = fecha
            salida.append(_normaliza_a(reg))
    return salida, None


def leer_kardex_a(ruta):
    if ruta.lower().endswith(".csv"):
        return leer_kardex_a_csv(ruta)
    return leer_kardex_a_xlsx(ruta)


# --------------------------------------------------------------------------
# PROCESO
# --------------------------------------------------------------------------

def huella(reg):
    crudo = "\x1f".join(
        reg["FECHA"].isoformat() if c == "FECHA" else str(reg.get(c))
        for c in IDENTIDAD
    )
    return hashlib.blake2b(crudo.encode("utf8"), digest_size=16).digest()


def mes_de(fecha):
    return f"{fecha.year:04d}-{fecha.month:02d}"


def etiqueta_mes(m):
    a, mm = m.split("-")
    return f"{MESES_ES[int(mm) - 1]} {a}"


def nom_alm(k):
    """(ALMACEN, SUB ALMACEN) -> texto corto para reportes."""
    if not isinstance(k, tuple):
        return str(k)
    a, s = k
    return a if (not s or s == a) else f"{a} / {s}"


# --------------------------------------------------------------------------
# MEMORIA ENTRE CORRIDAS
# --------------------------------------------------------------------------
# De cada movimiento solo se guarda lo que el resto del proceso usa.  Guardar
# el diccionario completo haria el archivo de memoria enorme sin ganar nada.
I_HUELLA, I_CLAVE, I_MES, I_SAL, I_MOV, I_ALM, I_SUB, I_DESC, I_UNI, I_AREA, I_EXI = range(11)
ARCHIVO_CACHE = ".memoria_consumos.pkl"
VERSION_CACHE = 2


def _compacta(reg):
    # sys.intern: las mismas descripciones, unidades y almacenes se repiten
    # cientos de miles de veces.  Internadas, el archivo de memoria guarda cada
    # texto UNA vez en lugar de una por movimiento (de 187 MB a ~25 MB).
    it = sys.intern
    return (
        huella(reg),
        it(reg["CLAVE"]),
        it(mes_de(reg["FECHA"])),
        reg.get("SALIDA") or 0.0,
        it(reg.get("MOVIMIENTO") or ""),
        it(reg.get("NOMBRE ALMACEN") or ""),
        it(reg.get("NOMBRE SUB ALMACEN") or ""),
        it(str(reg["DESCRIPCION"]).strip()) if reg.get("DESCRIPCION") else "",
        it(str(reg["UNIDAD"]).strip()) if reg.get("UNIDAD") else "",
        it(reg.get("AREA") or "INSUMOS"),
        reg.get("EXISTENCIA"),
    )


def _ruta_cache(base):
    """La memoria NO va en la carpeta de trabajo: es un archivo grande y de
    usar y tirar, y ahi OneDrive lo sincronizaria cada vez. Va en la carpeta
    temporal del usuario, con el nombre atado a la carpeta base."""
    import tempfile
    sello = hashlib.blake2b(os.path.abspath(base).encode("utf8"), digest_size=8).hexdigest()
    return os.path.join(tempfile.gettempdir(), f"consumos_{sello}.pkl")


def cargar_cache(base):
    for ruta in (_ruta_cache(base), os.path.join(base, ARCHIVO_CACHE)):
        try:
            with open(ruta, "rb") as f:
                d = pickle.load(f)
            if d.get("version") == VERSION_CACHE:
                return d.get("archivos", {})
        except Exception:
            continue
    return {}


def guardar_cache(base, archivos):
    # si quedo una memoria vieja dentro de la carpeta de trabajo, se limpia
    viejo = os.path.join(base, ARCHIVO_CACHE)
    if os.path.exists(viejo):
        try: os.remove(viejo)
        except OSError: pass
    try:
        with open(_ruta_cache(base), "wb") as f:
            pickle.dump({"version": VERSION_CACHE, "archivos": archivos}, f, protocol=4)
    except OSError:
        pass


def mes_en_curso():
    h = datetime.date.today()
    return f"{h.year:04d}-{h.month:02d}"


def procesar(base, desde=None):
    carpetas = sorted(glob.glob(os.path.join(base, "Insumos_*")))
    carpetas = [c for c in carpetas if os.path.isdir(c)]
    if not carpetas:
        sys.exit(f"No encontre ninguna carpeta Insumos_AAAA dentro de:\n  {base}")

    vistos = set()
    unicos = []
    por_archivo = []
    muestras_dup = []

    # Los kardex de insumos van sueltos en Insumos_AAAA.  Los de refacciones
    # van en subcarpetas (Refacciones) y usan el reporte RP03-04-A, que puede
    # venir en .xlsx o en .csv.  Se distinguen por donde estan, no por el nombre.
    tareas = []          # (carpeta, ruta, lector)
    for carpeta in carpetas:
        for ruta in sorted(glob.glob(os.path.join(carpeta, "*.xls*"))):
            if not os.path.basename(ruta).startswith("~$"):
                tareas.append((carpeta, ruta, leer_kardex))
        for sub in sorted(glob.glob(os.path.join(carpeta, "*"))):
            if not os.path.isdir(sub):
                continue
            pats = sorted(glob.glob(os.path.join(sub, "*.xls*")) +
                          glob.glob(os.path.join(sub, "*.csv")))
            for ruta in pats:
                if not os.path.basename(ruta).startswith("~$"):
                    tareas.append((carpeta, ruta, leer_kardex_a))

    # ---- memoria entre corridas ----
    # Leer los kardex es lo lento (son decenas de archivos de XML). Pero mes a
    # mes casi todos siguen igual: lo unico nuevo es el kardex que acabas de
    # bajar. Asi que se guarda lo ya leido de cada archivo y se vuelve a leer
    # solo el que cambio de fecha o de tamaño. La deduplicacion se rehace
    # completa cada vez (es barata), asi que el resultado es identico.
    cache = cargar_cache(base)
    cache_nuevo = {}
    releidos = 0

    existencia_kardex = {}
    area_clave = {}
    for carpeta, ruta, lector in tareas:
        nombre = os.path.basename(ruta)
        try:
            st = os.stat(ruta)
            firma = (int(st.st_mtime), st.st_size)
        except OSError:
            firma = None
        guardado = cache.get(ruta)
        if guardado and firma and guardado.get("firma") == list(firma):
            regs, aviso = guardado["regs"], None
            marca = "cache "
        else:
            crudos, aviso = lector(ruta)
            regs = [_compacta(r) for r in crudos] if not aviso else []
            marca = "leido "
            releidos += 1
        if aviso:
            por_archivo.append((os.path.basename(carpeta), nombre, 0, 0, aviso))
            print(f"  AVISO  {nombre[:70]:<70} {aviso}", flush=True)
            continue
        if firma:
            cache_nuevo[ruta] = {"firma": list(firma), "regs": regs}
        nuevos = 0
        for t in regs:
            # La existencia del RP03-04-A es el stock del articulo a la fecha de
            # consulta: va igual en todos sus renglones, asi que basta leerla.
            if t[I_AREA] == "REFACCIONES":
                area_clave[t[I_CLAVE]] = "REFACCIONES"
                if t[I_EXI] is not None:
                    existencia_kardex[t[I_CLAVE]] = t[I_EXI]
            else:
                area_clave.setdefault(t[I_CLAVE], "INSUMOS")
            if t[I_HUELLA] in vistos:
                if len(muestras_dup) < 400:
                    muestras_dup.append((nombre, t))
                continue
            vistos.add(t[I_HUELLA])
            unicos.append(t)
            nuevos += 1
        por_archivo.append((os.path.basename(carpeta), nombre,
                            len(regs), nuevos, None))
        print(f"  {marca} {nombre[:70]:<70} filas={len(regs):>7,}  nuevas={nuevos:>7,}",
              flush=True)

    guardar_cache(base, cache_nuevo)
    print(f"\n  archivos releidos: {releidos} de {len(tareas)}"
          f"{'  (el resto salio de la memoria de la corrida anterior)' if releidos < len(tareas) else ''}")

    if desde:
        unicos = [t for t in unicos if t[I_MES] >= desde]

    # El mes en curso va a la mitad por definicion: ni se reporta como mes
    # incompleto ni se escribe en la hoja.  El portal solo promedia meses
    # cerrados, asi que incluirlo solo servia para pedir un kardex que no hace
    # falta.  (Decision de Fernando, dic 2026.)
    corte_mes = mes_en_curso()
    antes = len(unicos)
    unicos = [t for t in unicos if t[I_MES] < corte_mes]
    if antes != len(unicos):
        print(f"  (se ignoran {antes-len(unicos):,} movimientos de {corte_mes}: "
              f"el mes en curso siempre va incompleto)")

    # ---- cobertura: que almacen/sub almacen trae cada mes ----
    # Se revisa a nivel SUB ALMACEN, no de almacen.  Un almacen puede estar
    # presente en el mes y aun asi faltarle un sub almacen completo: fue el caso
    # de COSAS PEQUEÑAS, que tiene dos (COSAS PEQUEÑAS y ALMACEN PAPELERIA) y
    # nunca vienen en el mismo kardex.
    cobertura = collections.defaultdict(collections.Counter)
    for t in unicos:
        cobertura[t[I_MES]][(t[I_ALM], t[I_SUB])] += 1

    meses = sorted(cobertura)
    almacenes = sorted({a for c in cobertura.values() for a in c})
    # Cada sub almacen se espera desde el primer mes en que aparece y hasta el
    # final del periodo cargado.  Si deja de aparecer, es que falta el kardex
    # (no que haya cerrado): mas vale avisar de mas que promediar un hueco.
    primera = {}
    for a in almacenes:
        ms = [m for m in meses if cobertura[m][a]]
        if ms:
            primera[a] = ms[0]
    esperados = sorted(primera, key=lambda a: (a[0], a[1]))
    huecos = {m: [a for a in esperados if m >= primera[a] and cobertura[m][a] == 0]
              for m in meses}

    # ---- consumo por clave y mes ----
    consumo = collections.defaultdict(lambda: collections.defaultdict(float))
    descrip, unidad = {}, {}
    almacenes_clave = collections.defaultdict(collections.Counter)
    for t in unicos:
        if MOVIMIENTOS_CONSUMO is not None and t[I_MOV] not in MOVIMIENTOS_CONSUMO:
            continue
        c = t[I_CLAVE]
        consumo[c][t[I_MES]] += t[I_SAL]
        if t[I_DESC]:
            descrip.setdefault(c, t[I_DESC])
        if t[I_UNI]:
            unidad.setdefault(c, t[I_UNI])
        almacenes_clave[c][(t[I_ALM], t[I_SUB])] += 1

    # Una clave puede moverse en mas de un almacen.  El mes se considera
    # incompleto para esa clave si falta CUALQUIERA de los almacenes donde
    # tiene actividad de peso (10% o mas de sus movimientos).
    almacen_de_clave, almacenes_relevantes = {}, {}
    for c, cuenta in almacenes_clave.items():
        total = sum(cuenta.values()) or 1
        a, s = cuenta.most_common(1)[0][0]
        almacen_de_clave[c] = f"{a} / {s}" if s and s != a else a
        almacenes_relevantes[c] = {k for k, n in cuenta.items() if n / total >= 0.10}

    return {
        "unicos": unicos, "por_archivo": por_archivo, "muestras_dup": muestras_dup,
        "n_dup": sum(f[2] - f[3] for f in por_archivo),
        "cobertura": cobertura, "meses": meses, "almacenes": almacenes,
        "esperados": esperados, "huecos": huecos,
        "consumo": consumo, "descrip": descrip, "unidad": unidad,
        "almacen_de_clave": almacen_de_clave,
        "almacenes_relevantes": almacenes_relevantes,
        "primer_mes": {c: min(s) for c, s in consumo.items() if s},
        # Existencia que trae el propio kardex de refacciones, y de que area es
        # cada clave.  La hoja Existencias del Stock no cubre refacciones.
        "existencia_kardex": existencia_kardex,
        "area_clave": area_clave,
    }


def mes_incompleto_para(R, clave, mes):
    """True si ese mes NO tiene dato util para la clave: o le falta un sub
    almacen donde la clave tiene peso, o es anterior a su primer movimiento
    (la clave todavia no existia, y un cero ahi inventaria demanda)."""
    primero = R["primer_mes"].get(clave)
    if primero and mes < primero:
        return True
    falt = R["huecos"].get(mes) or []
    if not falt:
        return False
    rel = R["almacenes_relevantes"].get(clave) or set()
    return bool(rel & set(falt))


# --------------------------------------------------------------------------
# REPORTE EN PANTALLA
# --------------------------------------------------------------------------

def reportar(R):
    print()
    print("=" * 78)
    print(" RESUMEN")
    print("=" * 78)
    total_leidas = sum(f[2] for f in R["por_archivo"])
    print(f"  archivos procesados : {len([f for f in R['por_archivo'] if not f[4]])}")
    print(f"  filas leidas        : {total_leidas:,}")
    print(f"  movimientos unicos  : {len(R['unicos']):,}")
    print(f"  COPIAS DESCARTADAS  : {R['n_dup']:,}")
    print(f"  claves con consumo  : {len(R['consumo']):,}")
    print(f"  meses               : {len(R['meses'])}  ({R['meses'][0]} a {R['meses'][-1]})"
          if R["meses"] else "  meses: 0")

    malos = [f for f in R["por_archivo"] if f[4]]
    if malos:
        print()
        print("  ARCHIVOS QUE NO PUDE LEER:")
        for carp, nom, _, _, aviso in malos:
            print(f"    {carp}/{nom}: {aviso}")

    print()
    print("=" * 78)
    print(" COBERTURA POR MES  (filas por almacen / sub almacen)")
    print("=" * 78)
    eti = {a: nom_alm(a) for a in R["esperados"]}
    anchos = {a: max(10, len(eti[a][:20]) + 2) for a in R["esperados"]}
    print(f"  {'mes':10}", "".join(f"{eti[a][:20]:>{anchos[a]}}" for a in R["esperados"]))
    for m in R["meses"]:
        fila = "".join(
            f"{(R['cobertura'][m][a] if R['cobertura'][m][a] else '-- FALTA'):>{anchos[a]}}"
            for a in R["esperados"])
        estado = "completo" if not R["huecos"][m] else "INCOMPLETO"
        print(f"  {etiqueta_mes(m):10}", fila, f"   {estado}")

    pendientes = [m for m in R["meses"] if R["huecos"][m]]
    if pendientes:
        print()
        print("=" * 78)
        print(" ARCHIVOS QUE TE FALTA AGREGAR")
        print("=" * 78)
        print(" Baja del ERP el kardex de estos SUB ALMACENES y meses, y guardalo en")
        print(" la carpeta Insumos_AAAA del año que corresponda.  No importa si el")
        print(" archivo trae meses que ya tenias: el script quita las copias.")
        print()
        faltan_por_alm = collections.defaultdict(list)
        for m in pendientes:
            for a in R["huecos"][m]:
                faltan_por_alm[a].append(m)
        for a in sorted(faltan_por_alm, key=nom_alm):
            ms = faltan_por_alm[a]
            print(f"   {nom_alm(a):<34} {len(ms):>2} mes(es): "
                  f"{', '.join(etiqueta_mes(x) for x in ms)}")
        print()
        print(f" Meses completos hoy: {len(R['meses']) - len(pendientes)} de {len(R['meses'])}.")
        print(" Mientras falten, la hoja Consumo mensual deja esos meses EN BLANCO")
        print(" para las claves del almacen ausente, en lugar de reportar cero.")
    else:
        print()
        print(" Todos los meses traen todos los almacenes.")


# --------------------------------------------------------------------------
# SALIDA A EXCEL
# --------------------------------------------------------------------------

def escribir_excel(R, ruta):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    neg = Font(bold=True)
    enc = PatternFill("solid", fgColor="1F3A5F")
    encf = Font(bold=True, color="FFFFFF")
    sin = PatternFill("solid", fgColor="FFF3CD")

    # ---------- Consumo mensual ----------
    ws = wb.active
    ws.title = "Consumo mensual"
    meses = R["meses"]
    ws.append(["CLAVE", "DESCRIPCION", "UNIDAD", "ALMACEN"] + meses)
    for c in ws[1]:
        c.fill, c.font = enc, encf
        c.alignment = Alignment(horizontal="center")

    for clave in sorted(R["consumo"], key=lambda x: (len(x), x)):
        alm = R["almacen_de_clave"].get(clave, "")
        fila = [clave, R["descrip"].get(clave, ""), R["unidad"].get(clave, ""), alm]
        for m in meses:
            if mes_incompleto_para(R, clave, m):
                fila.append(None)          # mes incompleto para este almacen
            else:
                fila.append(R["consumo"][clave].get(m, 0))
        ws.append(fila)

    # pinta de amarillo las celdas en blanco por mes incompleto
    for j, m in enumerate(meses, start=5):
        for i in range(2, ws.max_row + 1):
            if ws.cell(i, j).value is None:
                ws.cell(i, j).fill = sin
    ws.freeze_panes = "E2"
    for j, w in enumerate([10, 46, 10, 16], start=1):
        ws.column_dimensions[get_column_letter(j)].width = w
    for j in range(5, 5 + len(meses)):
        ws.column_dimensions[get_column_letter(j)].width = 9

    # ---------- Cobertura ----------
    ws2 = wb.create_sheet("Cobertura")
    ws2.append(["MES"] + [nom_alm(a) for a in R["esperados"]]
               + ["ESTADO", "SUB ALMACENES QUE FALTAN"])
    for c in ws2[1]:
        c.fill, c.font = enc, encf
    for m in meses:
        falt = R["huecos"][m]
        ws2.append([m] + [R["cobertura"][m][a] or None for a in R["esperados"]]
                   + ["COMPLETO" if not falt else "INCOMPLETO",
                      ", ".join(nom_alm(a) for a in falt)])
    for i in range(2, ws2.max_row + 1):
        if ws2.cell(i, len(R["esperados"]) + 2).value == "INCOMPLETO":
            for j in range(1, len(R["esperados"]) + 4):
                ws2.cell(i, j).fill = sin
    ws2.column_dimensions["A"].width = 12
    ws2.column_dimensions[get_column_letter(len(R["esperados"]) + 3)].width = 40

    # ---------- Archivos ----------
    ws3 = wb.create_sheet("Archivos")
    ws3.append(["CARPETA", "ARCHIVO", "FILAS LEIDAS", "FILAS NUEVAS",
                "COPIAS DESCARTADAS", "AVISO"])
    for c in ws3[1]:
        c.fill, c.font = enc, encf
    for carp, nom, leidas, nuevas, aviso in R["por_archivo"]:
        ws3.append([carp, nom, leidas, nuevas, leidas - nuevas, aviso or ""])
    ws3.column_dimensions["B"].width = 72
    ws3.column_dimensions["F"].width = 34

    # ---------- Duplicados (muestra) ----------
    ws4 = wb.create_sheet("Duplicados (muestra)")
    ws4.append(["ARCHIVO", "CLAVE", "DESCRIPCION", "MES", "SALIDA",
                "MOVIMIENTO", "ALMACEN", "SUB ALMACEN"])
    for c in ws4[1]:
        c.fill, c.font = enc, encf
    for nom, t in R["muestras_dup"][:400]:
        ws4.append([nom, t[I_CLAVE], t[I_DESC], t[I_MES], t[I_SAL],
                    t[I_MOV], t[I_ALM], t[I_SUB]])
    ws4.column_dimensions["A"].width = 60
    ws4.column_dimensions["C"].width = 44

    # ---------- Resumen ----------
    ws5 = wb.create_sheet("Resumen", 0)
    ws5.column_dimensions["A"].width = 42
    ws5.column_dimensions["B"].width = 58
    filas = [
        ("Generado", datetime.datetime.now().strftime("%d/%m/%Y %H:%M")),
        ("Archivos procesados", len([f for f in R["por_archivo"] if not f[4]])),
        ("Filas leidas", sum(f[2] for f in R["por_archivo"])),
        ("Movimientos unicos", len(R["unicos"])),
        ("Copias descartadas", R["n_dup"]),
        ("Claves con consumo", len(R["consumo"])),
        ("Meses", f"{meses[0]} a {meses[-1]}" if meses else "-"),
        ("Meses completos", f"{len(meses) - len([m for m in meses if R['huecos'][m]])} de {len(meses)}"),
        ("Movimientos contados como consumo",
         "todos" if MOVIMIENTOS_CONSUMO is None else ", ".join(sorted(MOVIMIENTOS_CONSUMO))),
        ("Identidad del movimiento", " + ".join(IDENTIDAD)),
    ]
    ws5.append(["ACTUALIZAR CONSUMOS - Portal de Compras Corporativas"])
    ws5["A1"].font = Font(bold=True, size=14)
    ws5.append([])
    for k, v in filas:
        ws5.append([k, v])
        ws5.cell(ws5.max_row, 1).font = neg
    ws5.append([])
    ws5.append(["Celdas amarillas en Consumo mensual", "mes incompleto: el almacen de esa clave no venia en el kardex de ese mes"])
    ws5.cell(ws5.max_row, 1).font = neg

    wb.save(ruta)
    return ruta


def _tiene_hoja_sku(ruta):
    """True si el libro trae la hoja 'SKU Compras Corporativas'."""
    try:
        z = zipfile.ZipFile(ruta)
        return any(n.upper().replace(" ", "").startswith("SKUCOMPRAS")
                   for n in _todas_las_hojas(z))
    except Exception:
        return False


def leer_sku(ruta):
    """Lee la hoja 'SKU Compras Corporativas' del libro de Stock: el catalogo
    de claves con area, comprador, parametros y clasificacion."""
    z = zipfile.ZipFile(ruta)
    parte = None
    for nom, p in _todas_las_hojas(z).items():
        if nom.upper().replace(" ", "").startswith("SKUCOMPRAS"):
            parte = p
            break
    if parte is None:
        return None, "el libro no trae la hoja 'SKU Compras Corporativas'"
    sst = _cadenas_compartidas(z)
    import unicodedata
    def norm(s):
        # sin acentos ni espacios: "Descripción" -> "DESCRIPCION"
        s = unicodedata.normalize("NFKD", str(s))
        s = "".join(c for c in s if not unicodedata.combining(c))
        return s.strip().upper().replace(" ", "")
    cab, out = None, {}
    for vals in _filas(z, parte, sst):
        textos = {norm(v): i for i, v in vals.items() if isinstance(v, str)}
        if cab is None:
            if any(k in textos for k in ("ID", "CLAVE", "IDARTICULO")):
                cab = textos
            continue
        def col(*alts):
            for a in alts:
                for k, i in cab.items():
                    if k.startswith(a):
                        return i
            return None
        iId = col("ID", "CLAVE", "IDARTICULO")
        if iId is None:
            return None, "la hoja SKU no trae columna de clave"
        clave = vals.get(iId)
        if clave is None or str(clave).strip() == "":
            continue
        txt = lambda i: str(vals.get(i) or "").strip() if i is not None else ""
        area = txt(col("ESTATUSDECOMPRA", "ESTATUSCOMPRA")).upper()
        cl = txt(col("CLASIFICACIONABC", "CLASIFICACION", "ABC")).upper()
        k = str(clave).strip()
        if k.endswith(".0"):
            k = k[:-2]
        out[k] = {
            "desc": txt(col("DESCRIPCION")),
            "area": "REFACCIONES" if area.startswith("REFACC") else "INSUMOS",
            "uni": txt(col("UM", "UNIDAD")),
            "buy": txt(col("COMPRADOR")),
            "lead": _a_numero(vals.get(col("TIEMPODEENTREGA"))),
            "obj": _a_numero(vals.get(col("INVENTARIOOBJETIVO"))),
            "clase": cl if cl not in ("", "NONE", "NULL") else "",
        }
    if not out:
        return None, "la hoja SKU vino vacia"
    return out, None


def _todas_las_hojas(z):
    RNS = "{http://schemas.openxmlformats.org/package/2006/relationships}"
    ONS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
    mapa = {}
    for rel in etree.fromstring(z.read("xl/_rels/workbook.xml.rels")):
        if rel.tag == RNS + "Relationship":
            mapa[rel.get("Id")] = rel.get("Target")
    out = {}
    raiz = etree.fromstring(z.read("xl/workbook.xml"))
    for hs in raiz.iter(NS + "sheets"):
        for sh in hs.iter(NS + "sheet"):
            t = (mapa.get(sh.get(ONS + "id")) or "").lstrip("/")
            out[sh.get("name") or ""] = t if t.startswith("xl/") else "xl/" + t
    return out


def escribir_datos_json(R, ruta):
    """Reemplaza la llave 'mensual' del datos.json que lee el portal."""
    with open(ruta, "r", encoding="utf8") as f:
        dj = json.load(f)
    meses = R["meses"]
    filas = {}
    for clave, serie in R["consumo"].items():
        filas[clave] = [
            None if mes_incompleto_para(R, clave, m) else serie.get(m, 0)
            for m in meses
        ]
    dj["mensual"] = {"hoja": "Consumo mensual", "meses": meses, "filas": filas,
                     # los ceros van escritos: una celda vacia significa "no hay dato",
                     # no "no se vendio".  El portal lo usa para no promediar huecos.
                     "ceros_explicitos": True,
                     "incompletos": {m: [nom_alm(a) for a in R["huecos"][m]]
                                     for m in meses if R["huecos"][m]},
                     # Existencia que trae el propio kardex de refacciones.  La
                     # hoja Existencias del Stock reporta cero para esas claves,
                     # asi que esta es la unica fuente buena para el area.
                     "existencias": {k: v for k, v in R["existencia_kardex"].items()}}
    if R.get("catalogo"):
        dj["sku"] = {"hoja": "SKU Compras Corporativas", "filas": R["catalogo"]}
    dj["generado"] = datetime.datetime.now().isoformat(timespec="seconds")
    with open(ruta, "w", encoding="utf8") as f:
        json.dump(dj, f, ensure_ascii=False, separators=(",", ":"))
    return ruta


# --------------------------------------------------------------------------

class Bitacora:
    """Escribe en pantalla y en un archivo de texto al mismo tiempo, para que
    quede constancia aunque la ventana se cierre."""

    def __init__(self, ruta):
        self.terminal = sys.stdout
        self.archivo = None
        try:
            self.archivo = open(ruta, "w", encoding="utf8")
        except OSError:
            pass

    def write(self, texto):
        try:
            self.terminal.write(texto)
        except UnicodeEncodeError:
            self.terminal.write(texto.encode("ascii", "replace").decode("ascii"))
        if self.archivo:
            self.archivo.write(texto)

    def flush(self):
        self.terminal.flush()
        if self.archivo:
            self.archivo.flush()


def guardar_con_respaldo(fn, ruta, que):
    """Guarda; si el archivo esta abierto en Excel, usa un nombre alterno."""
    try:
        fn(ruta)
        print(f"Escrito: {ruta}")
        return ruta
    except PermissionError:
        raiz, ext = os.path.splitext(ruta)
        alterno = f"{raiz}_{datetime.datetime.now():%Y%m%d_%H%M}{ext}"
        print()
        print(f"*** No pude escribir {os.path.basename(ruta)}:")
        print("***   el archivo esta abierto en Excel (o sin permiso de escritura).")
        print(f"*** Guarde {que} aqui en su lugar:")
        fn(alterno)
        print(f"***   {alterno}")
        print("*** Cierra el archivo en Excel y vuelve a correr para reemplazarlo.")
        return alterno


def main():
    aqui = os.path.dirname(os.path.abspath(__file__))
    ap = argparse.ArgumentParser(description="Actualiza la hoja Consumo mensual del portal.")
    ap.add_argument("--base", default=aqui,
                    help="carpeta que contiene las Insumos_AAAA (por omision, la de este script)")
    ap.add_argument("--salida", default=None, help="archivo .xlsx de salida")
    ap.add_argument("--datos-json", default=None,
                    help="datos.json del portal; si lo pasas, se actualiza su llave 'mensual'")
    ap.add_argument("--desde", default=None, help="primer mes a incluir, AAAA-MM")
    ap.add_argument("--stock", default=None,
                    help="libro de Stock del que se lee la hoja 'SKU Compras Corporativas' "
                         "(por omision, el Stock compras corporativas.xlsx de la carpeta base)")
    a = ap.parse_args()

    salida = a.salida or os.path.join(a.base, "Consumo_mensual.xlsx")
    sys.stdout = Bitacora(os.path.join(a.base, "actualizar_consumos.log"))

    print("=" * 78)
    print(" ACTUALIZAR CONSUMOS  -  Portal de Compras Corporativas")
    print("=" * 78)
    print(" corrida      :", datetime.datetime.now().strftime("%d/%m/%Y %H:%M:%S"))
    print(" python       :", sys.version.split()[0], "-", sys.executable)
    print(" base         :", a.base)
    print(" salida       :", salida)
    try:
        import openpyxl
        print(" openpyxl     :", openpyxl.__version__)
    except ImportError:
        sys.exit("\n*** Falta openpyxl.  Corre:  pip install openpyxl lxml")
    print()

    carpetas = sorted(c for c in glob.glob(os.path.join(a.base, "Insumos_*"))
                      if os.path.isdir(c))
    if not carpetas:
        print("*** No encontre ninguna carpeta Insumos_AAAA dentro de la base.")
        print("*** Revisa que el script este en la carpeta Compras Corporativas,")
        print("*** o pasale la ruta:  python actualizar_consumos.py --base \"C:\\...\"")
        sys.exit(1)
    for c in carpetas:
        n = len([x for x in glob.glob(os.path.join(c, "*.xls*"))
                 if not os.path.basename(x).startswith("~$")])
        print(f" carpeta: {os.path.basename(c):<16} {n} archivo(s)")
    print()

    R = procesar(a.base, a.desde)

    # ---- catalogo de claves (hoja SKU del libro de Stock) ----
    stock = a.stock
    if not stock:
        # Puede haber varios libros de Stock en la carpeta (respaldos con fecha,
        # un _V2...).  Se usa el MAS RECIENTE QUE TRAIGA la hoja SKU, porque es
        # la unica que dice que claves analizar y con que clasificacion.  Si
        # ninguno la trae, se cae al mas reciente a secas.
        cand = [c for c in sorted(glob.glob(os.path.join(a.base, "Stock*ompras*orporativas*.xlsx")),
                                  key=os.path.getmtime, reverse=True)
                if not os.path.basename(c).startswith("~$")]
        stock = next((c for c in cand if _tiene_hoja_sku(c)), cand[0] if cand else None)
    R["catalogo"] = None
    if stock and os.path.exists(stock):
        cat, aviso = leer_sku(stock)
        R["catalogo"] = cat
        print(f" catalogo    : {os.path.basename(stock)}"
              + (f" -> {len(cat)} claves" if cat else f" -> {aviso}"))
        if cat:
            porarea = collections.Counter(v["area"] for v in cat.values())
            porcl = collections.Counter(v["clase"] or "(sin clase)" for v in cat.values())
            print(f"               areas: {dict(porarea)}  clases: {dict(porcl)}")
            sinexi = [k for k, v in cat.items()
                      if v["area"] == "REFACCIONES" and k not in R["existencia_kardex"]]
            if sinexi:
                print(f"               refacciones sin existencia en el kardex: {len(sinexi)}")
    else:
        print(" catalogo    : no encontre el libro de Stock (usa --stock RUTA)")
    print()

    reportar(R)
    print()
    guardar_con_respaldo(lambda p: escribir_excel(R, p), salida, "el Excel")
    if a.datos_json:
        guardar_con_respaldo(lambda p: escribir_datos_json(R, p), a.datos_json,
                             "el datos.json")
    print()
    print("Bitacora de esta corrida:", os.path.join(a.base, "actualizar_consumos.log"))
    print("LISTO.")


if __name__ == "__main__":
    try:
        main()
    except SystemExit:
        raise
    except Exception:
        import traceback
        print()
        print("*" * 78)
        print("*** LA CORRIDA FALLO.  Copia esto y mandalo para revisarlo:")
        print("*" * 78)
        traceback.print_exc(file=sys.stdout)
        sys.exit(1)
