"""Aplicación web para la carga y ejecución de procesos de integración con Siesa.

Expone una interfaz donde el usuario selecciona el tipo de proceso
(Pedidos, Requisiciones o Sobrecostos), carga el archivo Excel y ejecuta
la importación hacia el servicio web de Siesa.

Diseñado para integrarse posteriormente a un hub de aplicaciones.
"""

import inspect
import json
import logging
import os
import queue
import shutil
import tempfile
import threading
import traceback

from dotenv import load_dotenv
from flask import (Flask, Response, abort, jsonify, render_template, request,
                   send_file, send_from_directory, stream_with_context)
from werkzeug.utils import secure_filename

load_dotenv(os.path.join(os.path.dirname(os.path.abspath(__file__)), ".env"), override=False)

from procesadores import PROCESADORES, siesa, taller_siesa
from config import (
    EMPRESAS,
    empresa_valida,
    esquema_de,
    datos_esquema_de,
    hojas_manuales_de,
    admite_parametros_manuales,
)

app = Flask(__name__)

# Logging: nivel configurable por env (LOG_LEVEL). En Dokploy se ve en la
# pestaña Logs del contenedor.
logging.basicConfig(
    level=os.getenv("LOG_LEVEL", "INFO").upper(),
    format="%(asctime)s [%(levelname)s] %(name)s: %(message)s",
)
app.logger.setLevel(os.getenv("LOG_LEVEL", "INFO").upper())


@app.after_request
def _log_status_peticion(response):
    """Deja en el log método, ruta y status HTTP (200/400/404/500...) de cada request."""
    if request.path != "/health":  # evita ruido de los pings del healthcheck
        app.logger.info("%s %s -> %s", request.method, request.path, response.status_code)
    return response


# Devuelve el traceback completo al cliente solo si APP_DEBUG=1 (no en prod).
DEBUG_ERRORES = os.getenv("APP_DEBUG", "0") == "1"

# Carpeta base del proyecto (donde viven las plantillas Excel).
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
PLANTILLAS_DIR = os.path.join(BASE_DIR, "plantillas")

# Límite de tamaño de archivo: 25 MB.
app.config["MAX_CONTENT_LENGTH"] = 25 * 1024 * 1024

# Extensiones de Excel permitidas.
EXTENSIONES_PERMITIDAS = {".xlsx", ".xlsm", ".xls"}

# Catálogo de procesos, agrupado por categoría para el panel lateral.
# Campos por proceso: id, nombre, descripcion, grupo, hoja, entradas,
# requiere_empresa, requiere_fecha. ``disponible`` se calcula según exista un
# procesador registrado en ``PROCESADORES``.
PROCESOS = [
    # --- Compras -------------------------------------------------------------
    {
        "id": "compra_vacuno", "nombre": "Compra Vacuno", "grupo": "Compras",
        "descripcion": "Factura de compra de ganado vacuno al proveedor.", "hoja": "CANAL",
        "requiere_empresa": True, "requiere_fecha": True,
        "entradas": [{"clave": "archivo", "etiqueta": "Archivo de análisis", "archivo": "ANALISIS.xlsx"}],
    },
    {
        "id": "compra_porcino", "nombre": "Compra Porcino", "grupo": "Compras",
        "descripcion": "Factura de compra de ganado porcino al proveedor.", "hoja": "CANAL",
        "requiere_empresa": True, "requiere_fecha": True,
        "entradas": [{"clave": "archivo", "etiqueta": "Archivo de análisis", "archivo": "ANALISIS.xlsx"}],
    },
    # --- Contable ------------------------------------------------------------
    {
        "id": "cruce_contable", "nombre": "Cruce Contable", "grupo": "Contable",
        "descripcion": "Asiento contable (débito/crédito) de reclasificación de compra.", "hoja": "CANAL",
        "requiere_empresa": True, "requiere_fecha": False,
        "entradas": [{"clave": "archivo", "etiqueta": "Archivo de análisis", "archivo": "ANALISIS.xlsx"}],
    },
    # --- Inventario / Producción --------------------------------------------
    {
        "id": "cargue_lotes", "nombre": "Cargue de Lotes", "grupo": "Inventario",
        "descripcion": "Crea los lotes de producción en Siesa.", "hoja": "CANAL",
        "requiere_empresa": True, "requiere_fecha": True,
        "entradas": [{"clave": "archivo", "etiqueta": "Archivo de análisis", "archivo": "ANALISIS.xlsx"}],
    },
    {
        "id": "retoma_vacuno", "nombre": "Retoma Vacuno", "grupo": "Inventario",
        "descripcion": "Retoma de despojos / subproductos de vacuno.", "hoja": "CANAL",
        "requiere_empresa": True, "requiere_fecha": True,
        "entradas": [{"clave": "archivo", "etiqueta": "Archivo de análisis", "archivo": "ANALISIS.xlsx"}],
    },
    {
        "id": "retoma_porcino", "nombre": "Retoma Porcino", "grupo": "Inventario",
        "descripcion": "Retoma de despojos / subproductos de porcino.", "hoja": "CANAL",
        "requiere_empresa": True, "requiere_fecha": True,
        "entradas": [{"clave": "archivo", "etiqueta": "Archivo de análisis", "archivo": "ANALISIS.xlsx"}],
    },
    {
        "id": "canal_vacuno", "nombre": "Canal Vacuno", "grupo": "Inventario",
        "descripcion": "Entrada de canales de res al inventario.", "hoja": "CANAL",
        "requiere_empresa": True, "requiere_fecha": True,
        "entradas": [{"clave": "archivo", "etiqueta": "Archivo de análisis", "archivo": "ANALISIS.xlsx"}],
    },
    {
        "id": "canal_porcino", "nombre": "Canal Porcino", "grupo": "Inventario",
        "descripcion": "Entrada de canales de cerdo al inventario.", "hoja": "CANAL",
        "requiere_empresa": True, "requiere_fecha": True,
        "entradas": [{"clave": "archivo", "etiqueta": "Archivo de análisis", "archivo": "ANALISIS.xlsx"}],
    },
    # --- Sacrificio / Costos -------------------------------------------------
    {
        "id": "taller", "nombre": "Taller", "grupo": "Inventario",
        "descripcion": "Transformaciones: salidas SAI y entradas EIN con distribución de costos.",
        "hoja": "Hoja1", "requiere_empresa": True, "requiere_fecha": True,
        "entradas": [{"clave": "archivo", "etiqueta": "Archivo de taller", "archivo": "Taller.xlsx"}],
    },
    {
        "id": "siinv", "nombre": "Saldos Iniciales Inventarios (SIINV)", "grupo": "Inventario",
        "descripcion": "Carga saldos iniciales de inventario mediante documentos SIN.",
        "hoja": "Hoja1", "requiere_empresa": True, "requiere_fecha": True,
        "entradas": [{"clave": "archivo", "etiqueta": "Saldos iniciales", "archivo": "PLANT3.xlsx"}],
    },
    {
        "id": "inventario_fisico", "nombre": "Inventario físico", "grupo": "Inventario",
        "descripcion": "Genera el archivo TXT de conteos físicos (registro 412), sin importar a Siesa.",
        "hoja": "Hoja1", "requiere_empresa": True, "requiere_fecha": False,
        "entradas": [{"clave": "archivo", "etiqueta": "Conteos de inventario", "archivo": "FISICO.xlsx"}],
    },
    {
        "id": "flete_bovino", "nombre": "Flete Bovino", "grupo": "Costos",
        "descripcion": "Factura de fletes de transporte de ganado bovino.", "hoja": "CANAL",
        "requiere_empresa": True, "requiere_fecha": True,
        "entradas": [{"clave": "archivo", "etiqueta": "Archivo de análisis", "archivo": "ANALISIS.xlsx"}],
    },
    {
        "id": "sacrificio_bovino", "nombre": "Sacrificio Bovino", "grupo": "Costos",
        "descripcion": "Documento de sacrificio / beneficio bovino.", "hoja": "CANAL",
        "requiere_empresa": True, "requiere_fecha": True,
        "entradas": [{"clave": "archivo", "etiqueta": "Archivo de análisis", "archivo": "ANALISIS.xlsx"}],
    },
    {
        "id": "impuestos_sacrificio", "nombre": "Impuestos Sacrificio", "grupo": "Costos",
        "descripcion": "Impuestos asociados al sacrificio bovino.", "hoja": "CANAL",
        "requiere_empresa": True, "requiere_fecha": True,
        "entradas": [
            {"clave": "analisis", "etiqueta": "Archivo de análisis", "archivo": "ANALISIS.xlsx"},
            {"clave": "impuestos", "etiqueta": "Archivo de impuestos", "archivo": "IMP_SACRIFICIO.xlsx"},
        ],
    },
    # --- Documentos de pedidos ----------------------------------------------
    {
        "id": "doc_pedidos", "nombre": "Doc. Pedidos", "grupo": "Documentos",
        "descripcion": "Genera los documentos de pedidos.", "hoja": "CANAL",
        "requiere_empresa": True, "requiere_fecha": True,
        "entradas": [{"clave": "archivo", "etiqueta": "Archivo de análisis", "archivo": "ANALISIS.xlsx"}],
    },
    {
        "id": "compromisos_pedidos", "nombre": "Compromisos Pedidos", "grupo": "Documentos",
        "descripcion": "Genera los compromisos de los pedidos.", "hoja": "CANAL",
        "requiere_empresa": True, "requiere_fecha": True,
        "entradas": [{"clave": "archivo", "etiqueta": "Archivo de análisis", "archivo": "ANALISIS.xlsx"}],
    },
    # --- Procesos originales (restaurados desde a415d47) ---------------------
    # No usan selector de empresa ni fecha: leen todo del propio Excel.
    {
        "id": "pedidos", "nombre": "Pedidos", "grupo": "Pedidos y Sobrecostos",
        "descripcion": "Importa pedidos de venta a Siesa.", "hoja": "PEDIDO",
        "requiere_empresa": True, "requiere_fecha": False,
        "entradas": [{"clave": "archivo", "etiqueta": "Archivo Excel", "archivo": "PEDIDOS-SOBRECOSTOS.xlsx"}],
    },
    {
        "id": "requisiciones", "nombre": "Requisiciones", "grupo": "Pedidos y Sobrecostos",
        "descripcion": "Importa transferencias / requisiciones de inventario.", "hoja": "TRASNFERENCIA",
        "requiere_empresa": True, "requiere_fecha": False,
        "entradas": [{"clave": "archivo", "etiqueta": "Archivo Excel", "archivo": "PEDIDOS-SOBRECOSTOS.xlsx"}],
    },
    {
        "id": "sobrecostos", "nombre": "Sobrecostos", "grupo": "Pedidos y Sobrecostos",
        "descripcion": "Importa ajustes de sobrecostos a documentos base.", "hoja": "SOBRECOSTOS",
        "requiere_empresa": True, "requiere_fecha": False,
        "entradas": [{"clave": "archivo", "etiqueta": "Archivo Excel", "archivo": "PEDIDOS-SOBRECOSTOS.xlsx"}],
    },
    {
        "id": "transferencia_sc", "nombre": "Transferencia Desposte", "grupo": "Desposte",
        "descripcion": "Importa la entrada de productos terminados por transferencia de desposte.", "hoja": "DESPOSTE",
        "requiere_empresa": True, "requiere_fecha": False,
        "entradas": [
            {"clave": "desposte", "etiqueta": "Transferencia Desposte", "archivo": "TRANSFERENCIA DESPOSTE.xlsx"},
            {"clave": "equivalentes", "etiqueta": "Equivalentes", "archivo": "Equivalentes.xlsx"},
        ],
    },
    {
        "id": "precios", "nombre": "Lista de Precios", "grupo": "Precios",
        "descripcion": "Importa/actualiza la lista de precios de items en Siesa.", "hoja": "PDV",
        "requiere_empresa": True, "requiere_fecha": True,
        "entradas": [{"clave": "archivo", "etiqueta": "Archivo Excel", "archivo": "PRECIOS.xlsx"}],
    },
]


def _marcar_disponibilidad(procesos):
    """Marca cada proceso como disponible y adjunta sus esquemas."""
    for p in procesos:
        p["disponible"] = p["id"] in PROCESADORES
        p["esquema_parametros"] = esquema_de(p["id"])
        p["esquema_datos"] = datos_esquema_de(p["id"])
        p["hojas_manuales"] = hojas_manuales_de(p["id"])
        p["admite_manual"] = admite_parametros_manuales(p["id"])
    return procesos


PROCESOS = _marcar_disponibilidad(PROCESOS)


def _extension_valida(nombre_archivo):
    _, ext = os.path.splitext(nombre_archivo.lower())
    return ext in EXTENSIONES_PERMITIDAS


def _proceso_por_id(tipo):
    return next((p for p in PROCESOS if p["id"] == tipo), None)


@app.route("/")
def index():
    return render_template(
        "index.html",
        procesos=PROCESOS,
        procesos_json=json.dumps(PROCESOS),
        empresas=EMPRESAS,
        empresas_json=json.dumps(EMPRESAS),
    )


@app.route("/plantilla/<tipo>/<clave>")
def descargar_plantilla(tipo, clave):
    """Descarga el archivo Excel de plantilla del proceso/entrada indicado."""
    proceso = _proceso_por_id(tipo)
    if proceso is None:
        abort(404)
    entrada = next((e for e in proceso["entradas"] if e["clave"] == clave), None)
    if entrada is None:
        abort(404)
    archivo = entrada["archivo"]
    if not os.path.exists(os.path.join(PLANTILLAS_DIR, archivo)):
        abort(404)
    return send_from_directory(PLANTILLAS_DIR, archivo, as_attachment=True)


def _mensaje_amigable(exc):
    """Traduce las excepciones más comunes a un mensaje claro para el usuario."""
    texto = str(exc)
    tipo = type(exc).__name__

    if isinstance(exc, KeyError):
        return f"Falta la columna {texto} en el Excel (revisa el encabezado de la hoja)."
    if isinstance(exc, ValueError) and "Worksheet" in texto:
        return f"No se encontró la hoja indicada en el Excel: {texto}."
    if isinstance(exc, IndexError):
        return "Faltan filas de datos en el Excel (revisa que la hoja tenga registros)."
    if isinstance(exc, FileNotFoundError):
        return "No se pudo leer el archivo. Vuelve a subirlo."
    if isinstance(exc, ValueError):
        # Los ValueError propios (validar_empresa, exigir_datos, exigir_referencias...)
        # ya traen un mensaje claro en español: se muestran tal cual, sin prefijo.
        return texto
    return f"{tipo}: {texto}"


# Excepciones previsibles causadas por datos/archivo del usuario (Excel mal armado,
# fecha/empresa equivocada, etc.): se responden como 400 (error del cliente), no 500.
# ``ValueError`` cubre además los mensajes de negocio de ``siesa.exigir_datos`` /
# ``siesa.validar_empresa`` (fecha sin filas, empresa incorrecta, hoja faltante...).
ERRORES_DE_DATOS = (KeyError, ValueError, IndexError, FileNotFoundError)


def _llamar_procesador(modulo, entrada, work_dir, empresa_id, fecha, parametros, datos, hojas=None):
    """Invoca ``modulo.procesar`` pasando solo los argumentos que acepta."""
    params = inspect.signature(modulo.procesar).parameters
    kwargs = {}
    if "empresa_id" in params:
        kwargs["empresa_id"] = empresa_id
    if "fecha" in params:
        kwargs["fecha"] = fecha
    if "parametros" in params:
        kwargs["parametros"] = parametros
    if "datos" in params:
        kwargs["datos"] = datos
    if "hojas" in params:
        kwargs["hojas"] = hojas
    return modulo.procesar(entrada, work_dir, **kwargs)


def _resolver_proceso(modulo, tipo, entrada, empresa_id, fecha, parametros, datos, hojas=None):
    """Ejecuta un procesador y devuelve ``(payload, status_http)``."""
    with tempfile.TemporaryDirectory(prefix="siesa_") as work_dir:
        try:
            resultado = _llamar_procesador(modulo, entrada, work_dir, empresa_id, fecha, parametros, datos, hojas)
        except Exception as exc:  # noqa: BLE001 - se reporta al usuario
            detalle = traceback.format_exc()
            # Datos/archivo del usuario -> 400 (previsible, no es un bug); cualquier
            # otra excepción -> 500 (bug real, se loguea como error para investigar).
            es_error_de_datos = isinstance(exc, ERRORES_DE_DATOS)
            status = 400 if es_error_de_datos else 500
            if es_error_de_datos:
                app.logger.warning("Proceso %s: dato/archivo inválido (status=%s): %s", tipo, status, exc)
            else:
                app.logger.error("Proceso %s: error inesperado (status=%s): %s", tipo, status, detalle)
            payload = {
                "ok": False,
                "mensaje": _mensaje_amigable(exc),
                "tipo_error": type(exc).__name__,
            }
            # El traceback completo solo se expone si APP_DEBUG=1.
            if DEBUG_ERRORES:
                payload["detalle"] = detalle
            return payload, status

    exito = resultado.get("ok", False)
    mensaje = resultado.get("mensaje") or (
        "Proceso ejecutado correctamente." if exito
        else "El servicio de Siesa reportó un error."
    )
    # HTTP siempre 200 aquí (éxito/fallo va en "ok") para que el proxy no oculte el
    # mensaje; el status_code real que devolvió el SOAP de Siesa se loguea aparte.
    if exito:
        app.logger.info("Proceso %s OK (%s registros) [http=200 siesa=%s].", tipo, resultado.get("registros"), resultado.get("status_code"))
    else:
        app.logger.warning("Proceso %s con error [http=200 siesa=%s]: %s", tipo, resultado.get("status_code"), mensaje)

    return {
        "ok": exito,
        "mensaje": mensaje,
        "status_code": resultado.get("status_code"),
        "registros": resultado.get("registros"),
        "respuesta": resultado.get("respuesta"),
        "trama_txt": resultado.get("trama_txt"),
        "trama_nombre": resultado.get("trama_nombre"),
    }, 200


def _ejecutar_proceso(modulo, tipo, entrada, empresa_id, fecha, parametros, datos, hojas=None, limpiar=None):
    """Responde en JSON, o en NDJSON con eventos de progreso si el cliente lo pide.

    El modo stream mantiene la conexión viva (progreso + latidos) mientras Siesa
    responde, así ni el navegador ni el proxy cortan por timeout.
    """
    args = (modulo, tipo, entrada, empresa_id, fecha, parametros, datos, hojas)
    if "application/x-ndjson" not in (request.headers.get("Accept") or ""):
        try:
            payload, status = _resolver_proceso(*args)
        finally:
            if limpiar:
                limpiar()
        return jsonify(payload), status

    eventos = queue.Queue()

    def trabajar():
        siesa.set_progreso(lambda pct, msg: eventos.put({"tipo": "progreso", "pct": pct, "mensaje": msg}))
        try:
            payload, status = _resolver_proceso(*args)
            eventos.put({"tipo": "resultado", "http_status": status, **payload})
        finally:
            siesa.set_progreso(None)
            if limpiar:
                limpiar()

    threading.Thread(target=trabajar, daemon=True).start()

    def generar():
        yield json.dumps({"tipo": "progreso", "pct": 5, "mensaje": "Archivo recibido, procesando…"}) + "\n"
        while True:
            try:
                evento = eventos.get(timeout=10)
            except queue.Empty:
                yield json.dumps({"tipo": "latido"}) + "\n"
                continue
            yield json.dumps(evento, default=str) + "\n"
            if evento["tipo"] == "resultado":
                return

    return Response(stream_with_context(generar()), mimetype="application/x-ndjson",
                    headers={"X-Accel-Buffering": "no", "Cache-Control": "no-cache"})


@app.route("/api/procesar/<tipo>", methods=["POST"])
def procesar(tipo):
    modulo = PROCESADORES.get(tipo)
    proceso = _proceso_por_id(tipo)
    if proceso is None:
        return jsonify({"ok": False, "mensaje": f"Proceso no válido: {tipo}"}), 404
    if modulo is None:
        return jsonify({
            "ok": False,
            "mensaje": f"El proceso '{proceso['nombre']}' aún no está disponible en la web.",
        }), 501

    # Empresa (obligatoria si el proceso la requiere).
    empresa_id = (request.form.get("empresa") or "").strip()
    if proceso.get("requiere_empresa") and not empresa_valida(empresa_id):
        return jsonify({"ok": False, "mensaje": "Selecciona una empresa válida."}), 400

    # Fecha (obligatoria si el proceso la requiere), formato AAAAMMDD.
    fecha = (request.form.get("fecha") or "").strip()
    if proceso.get("requiere_fecha"):
        if len(fecha) != 8 or not fecha.isdigit():
            return jsonify({"ok": False, "mensaje": "Indica la fecha en formato AAAAMMDD."}), 400

    # Modo de parámetros: 'excel' (todo del Excel) o 'manual' (todo escrito a mano).
    parametros = None
    datos = None
    modo = (request.form.get("modo_parametros") or "excel").strip()
    if modo == "manual":
        if not admite_parametros_manuales(tipo):
            return jsonify({"ok": False, "mensaje": "Este proceso no admite datos manuales."}), 400

        # Parámetros escritos a mano.
        parametros = {}
        faltan_campos = []
        for campo in esquema_de(tipo):
            valor = (request.form.get(f"param_{campo['clave']}") or "").strip()
            if not valor:
                faltan_campos.append(campo["etiqueta"])
            parametros[campo["clave"]] = valor
        if faltan_campos:
            return jsonify({
                "ok": False,
                "mensaje": "Faltan parámetros: " + ", ".join(faltan_campos) + ".",
            }), 400

        # Datos escritos a mano: por hojas (varias tablas) o grilla única (CANAL).
        datos = None
        hojas = None
        hojas_esq = hojas_manuales_de(tipo)
        if hojas_esq:
            try:
                hojas_raw = json.loads(request.form.get("hojas") or "{}")
            except ValueError:
                return jsonify({"ok": False, "mensaje": "Las tablas no son válidas."}), 400
            if not isinstance(hojas_raw, dict):
                hojas_raw = {}
            hojas = {}
            for hoja in hojas_esq:
                registros = hojas_raw.get(hoja["clave"], []) or []
                filas = []
                for idx, reg in enumerate(registros, start=1):
                    valores = {
                        c["clave"]: "" if reg.get(c["clave"]) is None else str(reg[c["clave"]]).strip()
                        for c in hoja["columnas"]
                    }
                    if all(v == "" for v in valores.values()):
                        continue  # fila totalmente vacía: se ignora
                    fila = {}
                    for c in hoja["columnas"]:
                        valor = valores[c["clave"]]
                        if valor == "":
                            if c.get("opcional"):
                                fila[c["clave"]] = None
                                continue
                            return jsonify({"ok": False, "mensaje": f"{hoja['nombre']} · fila {idx}: falta '{c['etiqueta']}'."}), 400
                        if c["tipo"] == "number":
                            try:
                                valor = float(valor)
                            except ValueError:
                                return jsonify({"ok": False, "mensaje": f"{hoja['nombre']} · fila {idx}: '{c['etiqueta']}' debe ser numérico."}), 400
                        fila[c["clave"]] = valor
                    filas.append(fila)
                hojas[hoja["clave"]] = filas
            if not hojas.get(hojas_esq[0]["clave"]):
                return jsonify({"ok": False, "mensaje": f"Agrega al menos una fila en '{hojas_esq[0]['nombre']}'."}), 400
        else:
            esquema_datos = datos_esquema_de(tipo)
            try:
                registros = json.loads(request.form.get("datos") or "[]")
            except ValueError:
                return jsonify({"ok": False, "mensaje": "Los registros de datos no son válidos."}), 400
            if not isinstance(registros, list) or not registros:
                return jsonify({"ok": False, "mensaje": "Agrega al menos un registro de datos."}), 400

            datos = []
            for idx, reg in enumerate(registros, start=1):
                fila = {}
                for campo in esquema_datos:
                    valor = str(reg.get(campo["clave"], "")).strip()
                    if valor == "":
                        # Solo son obligatorias las columnas que el proceso usa/envía.
                        if campo.get("usado"):
                            return jsonify({"ok": False, "mensaje": f"Registro {idx}: falta '{campo['etiqueta']}'."}), 400
                        continue  # columna opcional vacía: se omite
                    if campo["tipo"] == "number":
                        try:
                            valor = float(valor)
                        except ValueError:
                            return jsonify({"ok": False, "mensaje": f"Registro {idx}: '{campo['etiqueta']}' debe ser numérico."}), 400
                    fila[campo["clave"]] = valor
                datos.append(fila)

    # En modo manual no se sube Excel: se procesa directamente con los datos.
    if modo == "manual":
        return _ejecutar_proceso(modulo, tipo, None, empresa_id, fecha, parametros, datos, hojas)

    entradas = proceso["entradas"]

    # Valida que se hayan recibido todos los archivos requeridos por el proceso.
    faltantes = [e for e in entradas
                 if e["clave"] not in request.files or not request.files[e["clave"]].filename]
    if faltantes:
        nombres = ", ".join(e["etiqueta"] for e in faltantes)
        return jsonify({"ok": False, "mensaje": f"Falta cargar: {nombres}."}), 400

    for entrada in entradas:
        archivo = request.files[entrada["clave"]]
        if not _extension_valida(archivo.filename):
            return jsonify({
                "ok": False,
                "mensaje": f"'{entrada['etiqueta']}': formato no permitido. Sube un Excel (.xlsx, .xlsm, .xls).",
            }), 400

    up_dir = tempfile.mkdtemp(prefix="siesa_upload_")
    rutas = {}
    for entrada in entradas:
        archivo = request.files[entrada["clave"]]
        nombre_seguro = secure_filename(archivo.filename)
        ruta = os.path.join(up_dir, f"{entrada['clave']}_{nombre_seguro}")
        archivo.save(ruta)
        rutas[entrada["clave"]] = ruta

    # Procesos de un solo archivo reciben la ruta directa; los de varios, el diccionario.
    entrada_proc = rutas[entradas[0]["clave"]] if len(entradas) == 1 else rutas
    return _ejecutar_proceso(modulo, tipo, entrada_proc, empresa_id, fecha, parametros, datos,
                             limpiar=lambda: shutil.rmtree(up_dir, ignore_errors=True))


@app.get("/api/taller/configuracion")
def taller_configuracion():
    empresa = request.args.get("empresa")
    if empresa is not None and not empresa_valida(empresa):
        return jsonify(ok=False, mensaje="Selecciona una empresa válida."), 400
    faltantes = taller_siesa.configuracion(empresa)
    proveedor = taller_siesa.proveedor_consultas()
    respuesta = jsonify(ok=True, disponible=not faltantes, faltantes=faltantes,
                        proveedor=proveedor,
                        solo_hoy=proveedor == "rest", fecha_hoy=taller_siesa.fecha_hoy())
    respuesta.headers["Cache-Control"] = "no-store"
    return respuesta


@app.get("/api/taller/catalogo/<recurso>")
def taller_catalogo(recurso):
    try:
        resultado = taller_siesa.consultar(recurso, request.args)
        respuesta = jsonify(ok=True, datos=resultado)
        respuesta.headers["Cache-Control"] = "no-store"
        return respuesta
    except ValueError as exc:
        return jsonify(ok=False, mensaje=str(exc)), 400
    except taller_siesa.ConsultaNoDisponible as exc:
        return jsonify(ok=False, mensaje=str(exc)), 503


@app.post("/api/taller/<accion>")
def taller_captura(accion):
    if accion not in {"validar", "ejecutar", "exportar"}:
        abort(404)
    payload = request.get_json(silent=True)
    try:
        hojas, parametros, resumen = taller_siesa.preparar_captura(payload)
    except (ValueError, KeyError, TypeError) as exc:
        return jsonify(ok=False, mensaje=str(exc)), 400
    except taller_siesa.ConsultaNoDisponible as exc:
        return jsonify(ok=False, mensaje=str(exc)), 503
    revision = taller_siesa.revision(hojas, parametros, payload["fecha"])
    if accion == "validar":
        return jsonify(ok=True, resumen=resumen, revision=revision)
    if accion == "exportar":
        return send_file(taller_siesa.exportar(hojas, parametros, resumen, payload),
                         mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                         as_attachment=True, download_name=f"Taller-{payload['fecha']}.xlsx")
    if payload.get("revision") != revision:
        return jsonify(ok=False, mensaje="Los datos cambiaron o falta la confirmación. Valida nuevamente antes de importar."), 409
    return _ejecutar_proceso(PROCESADORES["taller"], "taller", None, str(payload["empresa"]),
                             payload["fecha"], parametros, None, hojas)


@app.errorhandler(413)
def archivo_muy_grande(_error):
    return jsonify({"ok": False, "mensaje": "El archivo supera el tamaño máximo permitido (25 MB)."}), 413


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000, debug=True)
