"""
Pruebas unitarias y de integración del Sistema de Revisión de Costos Unitarios (PI).
Incluye la prueba obligatoria con la estructura exacta de `acu pi.xlsx` contrastada
con `REPORTE_VERIFICACION_ACU(5).xlsx`.
"""

from __future__ import annotations

import io
import sys
import unittest
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from base_loader import cargar_base_oficial
from config import (
    BASE_OFICIAL_PATH,
    ESTADO_CONFORME,
    ESTADO_OBSERVADA,
    ESTADO_PARTIDA_NO_IDENTIFICADA,
    ESTADO_PENDIENTE_REVISION,
    RUTA_REPORTE_DEFAULT,
)
from motor_revision import ejecutar_revision_pi


def _construir_acu_pi_real_bytes() -> bytes:
    """Reconstruye exactamente las 33 partidas y 105 recursos de `acu pi.xlsx` (hoja F 14)."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "F 14"

    ws.append([None] * 9)
    ws.append(["FORMATO N° 14: ANÁLISIS DE COSTOS UNITARIOS"])
    ws.append([])
    ws.append(["PROYECTO DE INVERSIÓN:", None, "CREACION DE LA DEFENSA RIBEREÑA EN LA QUEBRADA CHAUPIMAYO DE LA LOCALIDAD DE MAZUKO DEL DISTRITO DE INAMBARI - PROVINCIA DE TAMBOPATA - DEPARTAMENTO DE MADRE DE DIOS"])
    ws.append(["ORGANISMO PROPONENTE:", None, "MUNICIPALIDAD DISTRITAL DE CHACOCHE"])
    ws.append([])

    def add_partida(cod, nom, u_rend, rend, cu, bloques):
        ws.append([cod, None, nom])
        ws.append([])
        ws.append([u_rend, rend, "EQ.", rend, None, f"Costo unitario directo por : {u_rend.split('/')[0]}", cu])
        ws.append([])
        ws.append(["Descripción Recurso", None, None, "Unidad", "Cuadrilla", "Cantidad", "Precio S/.", "Parcial S/."])
        for tipo, recs in bloques:
            ws.append([None, tipo])
            for r_nom, r_u, r_cuad, r_cant, r_prec, r_parc in recs:
                ws.append([r_nom, None, None, r_u, r_cuad, r_cant, r_prec, r_parc])
            ws.append([None] * 7 + [sum(x[5] for x in recs)])
        ws.append([])

    add_partida("01.01", "ALQUILER DE LOCAL PARA ALMACÉN DE OBRA", "mes/DIA", 1.0, 500.0, [
        ("Subcontratos", [("ALQUILER DE LOCAL", "mes", None, 1.0, 500.0, 500.0)]),
    ])
    add_partida("01.02", "CARTEL DE OBRA DE 3.60X2.40M C/SOPORTE DE MADERA HABILITADA Y DADO DE CONCRETO", "und/DIA", 1.0, 1019.59, [
        ("Mano de Obra", [("OPERARIO", "hh", 1.0, 8.0, 15.16, 121.28), ("PARTICIPANTE", "hh", 4.0, 32.0, 6.25, 200.0)]),
        ("Materiales", [
            ('CLAVOS PARA MADERA CON CABEZA DE 1"', "kg", None, 0.01, 5.0, 0.05),
            ('CLAVOS PARA MADERA CON CABEZA DE 3"', "kg", None, 0.6, 5.0, 3.0),
            ('PIEDRA MEDIANA DE 6"', "m3", None, 0.077, 5.0, 0.385),
            ("HORMIGON", "m3", None, 0.186, 30.0, 5.58),
            ("CEMENTO PORTLAND TIPO I (42.5 kg)", "bol", None, 0.671, 30.0, 20.13),
            ("MADERA TORNILLO", "p2", None, 77.6, 5.5, 426.8),
            ("AGUA", "m3", None, 0.033, 5.0, 0.165),
            ("BANNERS", "m2", None, 8.65, 28.0, 242.2),
        ]),
    ])
    add_partida("01.03", "SEÑALIZACION TEMPORAL DE SEGURIDAD", "und/DIA", 1.0, 932.128, [
        ("Mano de Obra", [("OPERARIO", "hh", 0.1, 0.8, 15.16, 12.128), ("PARTICIPANTE", "hh", 2.0, 16.0, 6.25, 100.0)]),
        ("Materiales", [
            ("MALLA DE SEGURIDAD SINTETICO H=1Mx45M", "rll", None, 2.0, 45.0, 90.0),
            ("BARRA RETRACTIL AMARILLO/NEGRO", "und", None, 2.0, 40.0, 80.0),
            ("SEÑALES REGLAMENTARIAS", "und", None, 3.0, 35.0, 105.0),
            ("SEÑALES PREVENTIVAS", "und", None, 3.0, 35.0, 105.0),
            ("SEÑALES DE OBLIGACION", "und", None, 3.0, 35.0, 105.0),
            ("CONO DE SEGURIDAD ANARANJADO H=70 CM", "und", None, 5.0, 45.0, 225.0),
            ("CINTA DE SEGURIDAD ROLLO 200MTS", "rll", None, 2.0, 55.0, 110.0),
        ]),
    ])
    add_partida("01.04", "LETRINA PREFABRICADA DE 1.20M X1.20M (INTERIOR)", "und/DIA", 1.0, 600.0, [
        ("Materiales", [("LETRINA DOMICILIARIA PREFABRICADA DE 1.20 X 1.20", "und", None, 1.0, 600.0, 600.0)]),
    ])
    add_partida("02.01", "LIMPIEZA MANUAL DE TERRENO NORMAL", "m2/DIA", 60.0, 1.8685, [
        ("Mano de Obra", [("OPERARIO", "hh", 0.1, 0.0133, 15.16, 0.2016), ("PARTICIPANTE", "hh", 2.0, 0.2667, 6.25, 1.6669)]),
    ])
    add_partida("02.02", "TRAZO, NIVELACIÓN Y REPLANTEO CON EQUIPO (ESTACIÓN)", "m2/DIA", 750.0, 1.2476, [
        ("Mano de Obra", [("PARTICIPANTE", "hh", 3.0, 0.032, 6.25, 0.2), ("TOPOGRAFO", "hh", 1.0, 0.0107, 18.75, 0.2006)]),
        ("Materiales", [
            ('CLAVOS PARA MADERA CON CABEZA DE 3"', "kg", None, 0.001, 5.0, 0.005),
            ("ESTACAS DE MADERA", "und", None, 0.05, 5.0, 0.25),
            ("PINTURA ESMALTE", "gal", None, 0.001, 45.0, 0.045),
            ("WINCHA", "und", None, 0.001, 25.0, 0.025),
        ]),
        ("Equipos", [
            ("NIVEL TOPOGRAFICO INC. ACCESORIOS", "hm", 0.25, 0.0027, 15.0, 0.0405),
            ("ESTACIÓN TOTAL INC. ACCESORIOS", "hm", 1.0, 0.0107, 45.0, 0.4815),
        ]),
    ])
    add_partida("02.03", "LIMPIEZA FINAL DE OBRA", "m2/DIA", 100.0, 0.6213, [
        ("Mano de Obra", [("OPERARIO", "hh", 0.1, 0.008, 15.16, 0.1213), ("PARTICIPANTE", "hh", 1.0, 0.08, 6.25, 0.5)]),
    ])
    add_partida("02.04", "FABRICACIÓN DE PISON MANUAL", "und/DIA", 6.0, 41.8753, [
        ("Mano de Obra", [("OPERARIO", "hh", 0.5, 0.6667, 15.16, 10.1072), ("PARTICIPANTE", "hh", 1.0, 1.3333, 6.25, 8.3331)]),
        ("Materiales", [
            ('CLAVOS PARA MADERA CON CABEZA DE 4"', "kg", None, 0.12, 5.0, 0.6),
            ("HORMIGON", "m3", None, 0.022, 30.0, 0.66),
            ("CEMENTO PORTLAND TIPO I (42.5 kg)", "bol", None, 0.14, 30.0, 4.2),
            ("LATA DE ACEITE", "und", None, 1.0, 10.0, 10.0),
            ("MADERA TORNILLO", "p2", None, 1.45, 5.5, 7.975),
        ]),
    ])
    add_partida("03.01", "MANTENIMIENTO DE LETRINAS/BAÑOS", "und/DIA", 1.0, 60.0, [
        ("Materiales", [("PAPELERA DE PLASTICO", "und", None, 1.0, 25.0, 25.0), ("GUANTES DE JEBE", "par", None, 1.0, 25.0, 25.0), ("ESCOBAS", "und", None, 1.0, 10.0, 10.0)]),
    ])
    add_partida("03.02", "LIMPIEZA Y DESINFECCIÓN DE LETRINAS/BAÑOS", "mes/DIA", 1.0, 74.0, [
        ("Mano de Obra", [("PARTICIPANTE", "hh", 1.0, 8.0, 6.25, 50.0)]),
        ("Materiales", [("CAL BOLSA 25 kg", "bol", None, 1.0, 10.0, 10.0), ("LEJIA", "gal", None, 0.5, 12.0, 6.0), ("DETERGENTE", "kg", None, 1.0, 8.0, 8.0)]),
    ])
    add_partida("03.03", "SUMINISTRO DE AGUA PARA LA HIGIENE", "mes/DIA", 1.0, 85.0, [
        ("Subcontratos", [("SUMINISTRO DE AGUA PARA HIGIENE", "mes", None, 1.0, 85.0, 85.0)]),
    ])
    add_partida("04.01", "DEMOLICIÓN MANUAL DE CONCRETO SIMPLE", "m3/DIA", 0.6, 186.8797, [
        ("Mano de Obra", [("OPERARIO", "hh", 0.1, 1.3333, 15.16, 20.2128), ("PARTICIPANTE", "hh", 2.0, 26.6667, 6.25, 166.6669)]),
    ])
    add_partida("05.01.01", "NIVELACIÓN, REFINE Y COMPACTACIÓN C/PISÓN MANUAL", "m2/DIA", 60.0, 3.9377, [
        ("Mano de Obra", [("OPERARIO", "hh", 1.0, 0.1333, 15.16, 2.0208), ("PARTICIPANTE", "hh", 2.0, 0.2667, 6.25, 1.6669)]),
        ("Materiales", [("AGUA", "m3", None, 0.05, 5.0, 0.25)]),
    ])
    add_partida("05.02.01", "CORTE MANUAL EN TERRENO NORMAL", "m3/DIA", 3.5, 39.18, [
        ("Mano de Obra", [("OPERARIO", "hh", 0.1, 0.2286, 15.16, 3.4656), ("PARTICIPANTE", "hh", 2.5, 5.7143, 6.25, 35.7144)]),
    ])
    add_partida("05.03.01", "RELLENO COMPACTADO C/MAT. PROPIO C/PLANCHA 7 HP", "m3/DIA", 28.0, 17.2169, [
        ("Mano de Obra", [("OPERARIO", "hh", 1.0, 0.2857, 15.16, 4.3312), ("PARTICIPANTE", "hh", 4.0, 1.1429, 6.25, 7.1431)]),
        ("Materiales", [("AGUA", "m3", None, 0.12, 5.0, 0.6)]),
        ("Equipos", [("COMPACTADOR VIBRATORIO TIPO PLANCHA 7 HP", "hm", 1.0, 0.2857, 18.0, 5.1426)]),
    ])
    add_partida("06.01.01", 'EXTRACCION DE PIEDRA MEDIANA DE 2" A  8"', "m3/DIA", 3.0, 33.3331, [
        ("Mano de Obra", [("PARTICIPANTE", "hh", 2.0, 5.3333, 6.25, 33.3331)]),
    ])
    add_partida("06.02.01", 'CARGUÍO Y TRANSP. DE PIEDRA MEDIANA DE 2"A 8" INC.VOLQUETE DE 15M3', "m3/DIA", 15.0, 62.004, [
        ("Mano de Obra", [("PARTICIPANTE", "hh", 9.0, 4.8, 6.25, 30.0)]),
        ("Equipos", [("CAMION VOLQUETE DE 15 m3", "hm", 0.5, 0.2667, 120.0, 32.004)]),
    ])
    add_partida("06.03.01", "ACARREO Y ACOPIO MANUAL DE MATERIAL EXCEDENTE D>100M", "m3/DIA", 1.0, 50.0, [
        ("Mano de Obra", [("PARTICIPANTE", "hh", 1.0, 8.0, 6.25, 50.0)]),
    ])
    add_partida("06.03.02", "ELIMINACION DE MAT. EXCED. CARGUÍO MANUAL/VOLQUETE DE 6M3 D<=10 KM", "m3/DIA", 25.0, 45.2, [
        ("Mano de Obra", [("PARTICIPANTE", "hh", 9.0, 2.88, 6.25, 18.0)]),
        ("Equipos", [("CAMION VOLQUETE DE 6 m3", "hm", 1.0, 0.32, 85.0, 27.2)]),
    ])
    add_partida("07.01", "GAVIONES - SUMINISTRO E INSTALACIÓN 5.00 X 1.00 X 1.00M", "und/DIA", 4.0, 748.32, [
        ("Mano de Obra", [("OPERARIO", "hh", 1.0, 2.0, 15.16, 30.32), ("OFICIAL", "hh", 1.0, 2.0, 14.0, 28.0), ("PARTICIPANTE", "hh", 10.0, 20.0, 6.25, 125.0)]),
        ("Materiales", [("GAVION CAJA DE 5X1.00X1.00m (ZINC+ALUM)", "und", None, 1.0, 540.0, 540.0), ("PIEDRA GRANDE", "m3", None, 5.0, 5.0, 25.0)]),
    ])
    add_partida("07.02", "GAVIONES - SUMINISTRO E INSTALACIÓN 5.00 X 1.50 X1.00M", "und/DIA", 3.0, 961.9279, [
        ("Mano de Obra", [("OPERARIO", "hh", 1.0, 2.6667, 15.16, 40.4272), ("OFICIAL", "hh", 1.0, 2.6667, 14.0, 37.3338), ("PARTICIPANTE", "hh", 10.0, 26.6667, 6.25, 166.6669)]),
        ("Materiales", [("GAVION CAJA DE 5X1.50X1.00m (ZINC+ALUM)", "und", None, 1.0, 680.0, 680.0), ("PIEDRA GRANDE", "m3", None, 7.5, 5.0, 37.5)]),
    ])
    add_partida("07.03", "GAVIONES TIPO COLCHON - SUMINISTRO E INSTALACIÓN 5.00 X 2.00 X 0.50M", "und/DIA", 4.0, 748.32, [
        ("Mano de Obra", [("OPERARIO", "hh", 1.0, 2.0, 15.16, 30.32), ("OFICIAL", "hh", 1.0, 2.0, 14.0, 28.0), ("PARTICIPANTE", "hh", 10.0, 20.0, 6.25, 125.0)]),
        ("Materiales", [("GAVION CAJA DE 5X2.0X0.50m (ZINC+ALUM)", "und", None, 1.0, 540.0, 540.0), ("PIEDRA GRANDE", "m3", None, 5.0, 5.0, 25.0)]),
    ])
    add_partida("07.04", "SUMINISTRO E INSTALACION DE GEOTEXTIL NT -2000 M", "m2/DIA", 400.0, 9.1982, [
        ("Mano de Obra", [("OPERARIO", "hh", 1.0, 0.02, 15.16, 0.3032), ("OFICIAL", "hh", 1.0, 0.02, 14.0, 0.28), ("PARTICIPANTE", "hh", 9.0, 0.18, 6.25, 1.125)]),
        ("Materiales", [("GEOTEXTIL NT - 2000 m (200 gr/cm2)(A.4 L 120 AREA 480)", "m2", None, 1.07, 7.0, 7.49)]),
    ])
    add_partida("08.01", "DESMONTAJE DEL CARTEL DE OBRA", "und/DIA", 2.0, 80.32, [
        ("Mano de Obra", [("OPERARIO", "hh", 0.5, 2.0, 15.16, 30.32), ("PARTICIPANTE", "hh", 2.0, 8.0, 6.25, 50.0)]),
    ])
    add_partida("09.01", "RIEGO DE AREA PARA EVITAR POLVO", "m2/DIA", 400.0, 0.14, [
        ("Mano de Obra", [("PARTICIPANTE", "hh", 1.0, 0.02, 6.25, 0.125)]),
        ("Materiales", [("AGUA", "m3", None, 0.003, 5.0, 0.015)]),
    ])
    add_partida("09.02", "MANEJO DE RESIDUOS SOLIDOS", "glb/DIA", 1.0, 1150.0, [
        ("Mano de Obra", [("PARTICIPANTE", "hh", 15.0, 120.0, 6.25, 750.0)]),
        ("Materiales", [("CILINDRO VACIO ABIERTO", "und", None, 5.0, 30.0, 150.0), ("BOLSA NEGRA DE BASURA 140 LITROS", "cto", None, 10.0, 25.0, 250.0)]),
    ])
    add_partida("09.03", "SUMINISTRO DE CONTENEDORES 170 L", "und/DIA", 1.0, 180.0, [
        ("Materiales", [("CONTENEDOR DE 170 L", "und", None, 1.0, 180.0, 180.0)]),
    ])
    add_partida("09.04", "DISPOSICION FINAL DE RESIDUOS", "m3/DIA", 30.0, 41.4033, [
        ("Mano de Obra", [("OFICIAL", "hh", 1.0, 0.2667, 14.0, 3.7338), ("PARTICIPANTE", "hh", 9.0, 2.4, 6.25, 15.0)]),
        ("Equipos", [("CAMION VOLQUETE DE 6 m3", "hm", 1.0, 0.2667, 85.0, 22.6695)]),
    ])
    add_partida("09.05", "ACONDICIONAMIENTO DE BLOQUE DE DISPOSICION DE RESIDUOS", "m2/DIA", 150.0, 34.5831, [
        ("Mano de Obra", [("PARTICIPANTE", "hh", 4.0, 0.2133, 6.25, 1.3331)]),
        ("Materiales", [
            ('CLAVOS PARA MADERA CON CABEZA DE 3"', "kg", None, 0.05, 5.0, 0.25),
            ("CINTA DE SEGURIDAD - AMARILLA", "m", None, 100.0, 0.3, 30.0),
            ('POSTE DE MADERA NACIONAL D=2" H=1.50m', "und", None, 0.25, 12.0, 3.0),
        ]),
    ])
    add_partida("10.01", "SUMINISTRO E INSTALACIÓN DE PLACA RECORDATORIA DE METAL Y VIDRIO (SEGÚN DISEÑO DE 70 CM X 42 CM)", "und/DIA", 1.0, 1371.28, [
        ("Mano de Obra", [("OPERARIO", "hh", 1.0, 8.0, 15.16, 121.28), ("PARTICIPANTE", "hh", 3.0, 24.0, 6.25, 150.0)]),
        ("Materiales", [("PLACA RECORDATORIA DE METAL Y VIDRIO (SEGUN DISEÑO DE 70 CM Y 42 CM)", "und", None, 1.0, 1100.0, 1100.0)]),
    ])
    add_partida("11.01", "KIT DE IMPLEMENTOS DE SEGURIDAD APORTE DEL PROGRAMA", "glb/DIA", 1.0, 35511.0, [
        ("Materiales", [("IMPLEMENTO DE SEGURIDAD", "glb", None, 1.0, 35511.0, 35511.0)]),
    ])
    add_partida("11.02", "KIT DE HERRAMIENTAS APORTE DEL PROGRAMA", "glb/DIA", 1.0, 12783.0, [
        ("Materiales", [("HERRAMIENTAS MANUALES", "glb", None, 1.0, 12783.0, 12783.0)]),
    ])
    add_partida("11.03", "KIT DE IMPLEMENTOS SANITARIOS", "glb/DIA", 1.0, 864.38, [
        ("Materiales", [("IMPLEMENTO SANITARIO", "glb", None, 1.0, 864.38, 864.38)]),
    ])

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


class TestVerificadorPI(unittest.TestCase):
    def test_carga_base_oficial(self) -> None:
        self.assertTrue(BASE_OFICIAL_PATH.exists())
        self.assertEqual(BASE_OFICIAL_PATH.parent.name, "data")
        base = cargar_base_oficial()
        self.assertEqual(base["total_partidas"], 1478)
        self.assertEqual(base["total_recursos"], 1352)
        self.assertEqual(base["total_relaciones"], 8308)

    def test_prueba_obligatoria_acu_pi_real(self) -> None:
        xlsx_bytes = _construir_acu_pi_real_bytes()
        res = ejecutar_revision_pi(xlsx_bytes, nombre_archivo="acu pi.xlsx", guardar_en_outputs=True)

        self.assertTrue(res["lectura_exitosa"])
        self.assertTrue(RUTA_REPORTE_DEFAULT.exists())
        self.assertEqual(RUTA_REPORTE_DEFAULT.parent.name, "outputs")
        r = res["resumen"]
        self.assertEqual(r["organismo_proponente"], "MUNICIPALIDAD DISTRITAL DE CHACOCHE")
        self.assertEqual(r["total_partidas_revisadas"], 33)
        self.assertEqual(r["partidas_conformes"], 29)
        self.assertEqual(r["partidas_observadas"], 4)
        self.assertEqual(r["total_recursos_comparados"], 105)
        self.assertEqual(r["recursos_observados"], 3)
        self.assertEqual(r["total_diferencias"], 5)

        wb_out = openpyxl.load_workbook(io.BytesIO(res["reporte_bytes"]), read_only=True)
        self.assertEqual(wb_out.sheetnames, ["RESUMEN", "COMPARACION_VISUAL", "DIFERENCIAS"])
        wb_out.close()

    def test_ejecuciones_consecutivas_sin_contaminacion(self) -> None:
        b1 = _construir_acu_pi_real_bytes()
        wb2 = openpyxl.Workbook()
        ws2 = wb2.active
        ws2.title = "TABLA"
        ws2.append(["CODIGO_PARTIDA", "PARTIDA", "UNIDAD_PARTIDA", "RENDIMIENTO", "TIPO_RECURSO", "RECURSO", "UNIDAD_RECURSO", "CANTIDAD"])
        ws2.append(["74.02", "FLETE TERRESTRE", "kg", 1, "Subcontrato", "FLETE TERRESTRE", "kg", 1.0])
        buf2 = io.BytesIO()
        wb2.save(buf2)

        r1 = ejecutar_revision_pi(b1, nombre_archivo="acu pi.xlsx")
        r2 = ejecutar_revision_pi(buf2.getvalue(), nombre_archivo="FLETE.xlsx")

        self.assertEqual(r1["resumen"]["total_partidas_revisadas"], 33)
        self.assertEqual(r2["resumen"]["total_partidas_revisadas"], 1)
        self.assertNotEqual(r2["resultados_partidas"][0]["ESTADO"], ESTADO_PENDIENTE_REVISION)
        self.assertNotEqual(r2["resultados_partidas"][0]["ESTADO"], ESTADO_PARTIDA_NO_IDENTIFICADA)


if __name__ == "__main__":
    unittest.main()
