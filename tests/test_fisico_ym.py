import io
import json
import tempfile
import unittest
from decimal import Decimal
from unittest.mock import patch

import pandas as pd
import openpyxl

from procesadores import fisico_ym, siesa
from app import PLANTILLAS_DIR, app


def fila(**cambios):
    valores = {"CIA": "004", "NUMERO": 14, "BODEGA": "00107", "UBICACION": "A01",
               "LOTE": "0001-001", "REFERENCIA": "000123", "TALLA": "01", "CANT": "12.3456"}
    valores.update(cambios)
    return valores


class FisicoYMTests(unittest.TestCase):
    def test_plantilla_descargable_usa_encabezados_de_fabian(self):
        libro = openpyxl.load_workbook(f"{PLANTILLAS_DIR}/FISICO.xlsx", read_only=True, data_only=True)
        try:
            encabezados = [celda.value for celda in next(libro["Hoja1"].iter_rows(min_row=1, max_row=1))]
        finally:
            libro.close()
        self.assertEqual(encabezados, ["CIA", "NUMERO", "BODEGA", "UBICACION", "LOTE",
                                       "REFERENCIA", "TALLA", "CANT"])

    def test_posiciones_de_registro_412_y_conteo_3(self):
        trama = fisico_ym.generar(pd.DataFrame([fila()]), "4")
        self.assertEqual(trama[0], "000000100000001004")
        self.assertEqual(trama[-1], "000000399990001004")
        registro = trama[1]
        self.assertEqual(len(registro), 333)
        self.assertEqual(registro[:26], "00000020412000200400000014")
        self.assertEqual(registro[81:86], "00107")
        self.assertEqual(registro[86:96].strip(), "A01")
        self.assertEqual(registro[96:111].strip(), "0001-001")
        self.assertEqual(Decimal(registro[120:136]), 0)
        self.assertEqual(Decimal(registro[136:152]), 0)
        self.assertEqual(Decimal(registro[152:168]), Decimal("12.3456"))
        self.assertEqual(registro[223:273].strip(), "000123")
        self.assertEqual(registro[293:313].strip(), "01")

    def test_rechaza_empresa_datos_y_anchos_invalidos(self):
        for cambios in ({"CIA": "3"}, {"CIA": None}, {"REFERENCIA": "X" * 51},
                {"LOTE": "X" * 16}, {"NUMERO": 0}, {"CANT": None},
                {"CANT": -1}, {"CANT": "Infinity"}, {"CANT": "100000000000"}):
            with self.subTest(cambios=cambios), self.assertRaises(ValueError):
                fisico_ym.generar(pd.DataFrame([fila(**cambios)]), "4")

    def test_acepta_cero_y_campos_opcionales_vacios(self):
        registro = fisico_ym.generar(pd.DataFrame([fila(LOTE=None, UBICACION=None, TALLA=None,
                                 CANT=0)]), "4")[1]
        self.assertEqual(registro[86:111], " " * 25)
        self.assertEqual(Decimal(registro[152:168]), 0)

    def test_quita_espacios_del_lote_y_conserva_ancho_fijo(self):
        registro = fisico_ym.generar(
            pd.DataFrame([fila(LOTE="  25599-314   ")]), "4",
        )[1]
        self.assertEqual(registro[96:111], "25599-314" + " " * 6)
        self.assertEqual(len(registro), 333)

    def test_acepta_encabezados_anteriores_por_compatibilidad(self):
        antigua = pd.DataFrame([fila()]).rename(columns={"REFERENCIA": "REF", "CANT": "CONTEO I"})
        registro = fisico_ym.generar(antigua, "4")[1]
        self.assertEqual(registro[223:273].strip(), "000123")
        self.assertEqual(Decimal(registro[152:168]), Decimal("12.3456"))

    def test_excel_envia_a_siesa_y_conserva_descarga_trama(self):
        with tempfile.TemporaryDirectory() as work_dir:
            archivo = io.BytesIO()
            pd.DataFrame([fila()]).to_excel(archivo, index=False, sheet_name="Hoja1")
            archivo.seek(0)
            with patch.object(siesa, "consumir_servicio_web", return_value={
                "ok": True, "mensaje": "Importación de prueba registrada.", "status_code": 200,
            }) as servicio:
                resultado = fisico_ym.procesar(archivo, work_dir, "4")
            self.assertTrue(resultado["ok"])
            self.assertIn("Importación de prueba", resultado["mensaje"])
            self.assertEqual(resultado["trama_txt"].splitlines()[1][223:273].strip(), "000123")
            servicio.assert_called_once()
            xml_path = servicio.call_args.args[0]
            with open(xml_path, encoding="utf-8") as xml:
                contenido = xml.read()
            self.assertIn("<IdCia>4</IdCia>", contenido)
            self.assertIn("04120002", contenido)

    def test_api_excel_y_manual_importan_a_siesa_y_descargan_trama(self):
        with app.test_client() as cliente, patch.object(siesa, "consumir_servicio_web", return_value={
            "ok": True, "mensaje": "Importación de prueba registrada.", "status_code": 200,
        }) as servicio:
            excel = io.BytesIO()
            pd.DataFrame([fila()]).to_excel(excel, index=False, sheet_name="Hoja1")
            excel.seek(0)
            respuesta = cliente.post("/api/procesar/inventario_fisico", data={
                "empresa": "4", "archivo": (excel, "FISICO.xlsx"),
            })
            self.assertEqual(respuesta.status_code, 200, respuesta.get_json())
            self.assertTrue(respuesta.get_json()["ok"])
            self.assertIn("Importación de prueba", respuesta.get_json()["mensaje"])
            self.assertEqual(respuesta.get_json()["trama_nombre"], "FISICO.TXT")
            manual = fila(CIA=None)
            respuesta_manual = cliente.post("/api/procesar/inventario_fisico", data={
                "empresa": "4", "modo_parametros": "manual", "hojas": json.dumps({"Hoja1": [manual]}),
            })
            self.assertEqual(respuesta_manual.status_code, 200, respuesta_manual.get_json())
            self.assertEqual(respuesta_manual.get_json()["trama_txt"], respuesta.get_json()["trama_txt"])
            self.assertIn("Inventario físico".encode(), cliente.get("/").data)
            self.assertEqual(servicio.call_count, 2)

    def test_api_rechaza_compania_incorrecta_sin_generar_trama(self):
        with app.test_client() as cliente, patch.object(siesa, "consumir_servicio_web") as servicio:
            archivo = io.BytesIO()
            pd.DataFrame([fila(CIA="3")]).to_excel(archivo, index=False, sheet_name="Hoja1")
            archivo.seek(0)
            respuesta = cliente.post("/api/procesar/inventario_fisico", data={
                "empresa": "4", "archivo": (archivo, "FISICO.xlsx"),
            })
            self.assertEqual(respuesta.status_code, 400)
            self.assertIn("seleccionaste", respuesta.get_json()["mensaje"])
            self.assertNotIn("trama_txt", respuesta.get_json())
            servicio.assert_not_called()

    def test_respuesta_con_rechazo_de_linea_de_siesa_se_propaga(self):
        with tempfile.TemporaryDirectory() as work_dir:
            archivo = io.BytesIO()
            pd.DataFrame([fila()]).to_excel(archivo, index=False, sheet_name="Hoja1")
            archivo.seek(0)
            rechazo = {"ok": False, "error": True, "status_code": 200,
                       "mensaje": "Línea 2: El lote no existe o se encuentra inactivo."}
            with patch.object(siesa, "consumir_servicio_web", return_value=rechazo) as servicio:
                resultado = fisico_ym.procesar(archivo, work_dir, "4")
            self.assertFalse(resultado["ok"])
            self.assertIn("lote no existe", resultado["mensaje"])
            self.assertTrue(resultado["trama_txt"].endswith("\n"))
            servicio.assert_called_once()


if __name__ == "__main__":
    unittest.main()