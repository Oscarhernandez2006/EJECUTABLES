"""Generación de tramas 412 de inventario físico para Siesa."""

import os
from decimal import Decimal, InvalidOperation

import pandas as pd

from . import siesa
from .inventario_documentos import numero, texto


COLUMNAS = ("CIA", "NUMERO", "BODEGA", "UBICACION", "LOTE", "REFERENCIA", "TALLA", "CANT")
ALIAS_COLUMNAS = {"REF": "REFERENCIA", "CONTEO I": "CANT"}


def cantidad_conteo(valor):
    try:
        cantidad = Decimal(str(valor))
    except (InvalidOperation, ValueError, TypeError) as exc:
        raise ValueError("CONTEO I: debe ser numérico.") from exc
    if not cantidad.is_finite() or cantidad < 0:
        raise ValueError("CONTEO I: debe ser finito y no negativo.")
    try:
        campo = f"{cantidad:016.4f}"
    except InvalidOperation as exc:
        raise ValueError("CONTEO I: no cabe en 16 posiciones con 4 decimales.") from exc
    if len(campo) != 16:
        raise ValueError("CONTEO I: no cabe en 16 posiciones con 4 decimales.")
    return campo


def generar(datos, empresa_id):
    if not empresa_id:
        raise ValueError("Debes seleccionar la empresa.")
    renombrar = {anterior: actual for anterior, actual in ALIAS_COLUMNAS.items()
                 if anterior in datos.columns and actual not in datos.columns}
    if renombrar:
        datos = datos.rename(columns=renombrar)
    faltantes = [columna for columna in COLUMNAS if columna not in datos.columns]
    if faltantes:
        raise ValueError("Faltan columnas en Hoja1: " + ", ".join(faltantes) + ".")
    datos = datos.dropna(how="all").copy()
    siesa.exigir_datos(datos, "La hoja Hoja1 no tiene conteos de inventario físico.")
    if len(datos) > 9999998:
        raise ValueError("El archivo supera el máximo de registros de la trama.")
    cia = f"{int(empresa_id):03d}"
    trama = [f"000000100000001{cia}"]
    for consecutivo, (_, fila) in enumerate(datos.iterrows(), start=2):
        try:
            if not siesa.codigo(fila["CIA"]):
                raise ValueError("CIA: es obligatoria.")
            siesa.validar_empresa(fila["CIA"], empresa_id)
            inventario = numero(fila["NUMERO"], "NUMERO", positivo=True, entero=True)
            bodega = texto(fila["BODEGA"], "BODEGA", 5)
            ubicacion = texto(fila["UBICACION"], "UBICACION", 10, obligatorio=False)
            lote = texto(fila["LOTE"], "LOTE", 15, obligatorio=False).strip()
            referencia = texto(fila["REFERENCIA"], "REFERENCIA", 50)
            talla = texto(fila["TALLA"], "TALLA", 20, obligatorio=False)
            conteo = cantidad_conteo(fila["CANT"])
        except ValueError as exc:
            raise ValueError(f"Hoja1 · fila {consecutivo}: {exc}") from exc
        linea = (
            f"{consecutivo:07d}04120002{cia}{inventario:08d}"
            + " " * 55 + f"{bodega:<5}{ubicacion:<10}{lote:<15}" + "0" * 9
            + f"{Decimal(0):016.4f}" * 2 + conteo + f"{Decimal(0):016.4f}" * 3
            + "0" * 7 + f"{referencia:<50}" + " " * 20 + f"{talla:<20}" + " " * 20
        )
        if len(linea) != 333:
            raise ValueError(f"Hoja1 · fila {consecutivo}: el registro no tiene 333 posiciones.")
        trama.append(linea)
    trama.append(f"{len(trama) + 1:07d}99990001{cia}")
    return trama


def procesar(excel_path, work_dir, empresa_id=None, hojas=None):
    siesa.reportar_progreso(5, "Leyendo conteos de inventario físico...")
    if hojas is None:
        datos = siesa.leer_hoja(
            excel_path, "Hoja1",
            dtype={columna: str for columna in ("CIA", "BODEGA", "UBICACION", "LOTE", "REFERENCIA", "REF", "TALLA")},
        )
    else:
        datos = siesa.hoja_df(hojas, "Hoja1").copy()
        if "CIA" not in datos:
            datos["CIA"] = empresa_id
        else:
            datos["CIA"] = datos["CIA"].map(lambda valor: valor if siesa.codigo(valor) else empresa_id)
    trama = generar(datos, empresa_id)
    nombre = "FISICO.TXT"
    txt_path = os.path.join(work_dir, nombre)
    xml_path = os.path.join(work_dir, "FISICO.xml")
    siesa.guardar_trama(trama, txt_path)
    siesa.reportar_progreso(20, "Inventario físico validado. Preparando envío a Siesa...")
    siesa.generar_xml(txt_path, xml_path, str(int(empresa_id)))
    resultado = siesa.consumir_servicio_web(xml_path)
    resultado.update(registros=len(trama) - 2, trama_txt="\n".join(trama) + "\n", trama_nombre=nombre)
    return resultado