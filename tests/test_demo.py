from io import BytesIO
from pathlib import Path
from zipfile import ZipFile
import unittest

from openpyxl import load_workbook
from servicio import detectar_demo, generar_demo, REPORTES
from demo import CORTE


class TestDemo(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.complete = generar_demo()
        cls.partial = generar_demo(cp_faltante=True)

    def test_01_detectar(self):
        r = detectar_demo()
        self.assertEqual(r["corte"], CORTE)
        self.assertEqual(r["insumos"], 5)
        self.assertEqual(r["estado"], "detectado")

    def test_02_corte_completo(self):
        r = self.complete
        self.assertEqual(r["estado"], "completado")
        self.assertEqual(set(r["reportes"]), set(REPORTES))
        self.assertEqual((r["entrevistas"], r["semanales"], r["historicas"], r["nuevas"], r["total"]), (6,6,2,6,8))
        self.assertEqual(r["mapa"], 6)
        self.assertEqual(r["sin_cp"], 0)

    def test_03_parcial_sin_codigo_postal(self):
        r = self.partial
        self.assertEqual(r["estado"], "parcial")
        self.assertEqual(len(r["reportes"]), 4)
        self.assertNotIn("Mapa ITALIKA", r["reportes"])
        self.assertEqual(r["sin_cp"], 2)
        self.assertEqual(r["total"], 8)

    def test_04_zip_solo_excel(self):
        for r in (self.complete, self.partial):
            with ZipFile(BytesIO(r["zip"])) as z:
                self.assertIsNone(z.testzip())
                self.assertEqual(set(z.namelist()), set(r["reportes"].values()))
                self.assertTrue(all(n.endswith(".xlsx") and "/" not in n for n in z.namelist()))

    def test_05_pilares_y_historico(self):
        with ZipFile(BytesIO(self.complete["zip"])) as z:
            with BytesIO(z.read(self.complete["reportes"]["Consolidado Dashboard"])) as b:
                w = load_workbook(b, read_only=True, data_only=True)
                try:
                    filas = list(w["Hoja1"].values)
                    self.assertEqual(len(filas), 9)
                    self.assertEqual([f[0] for f in filas[1:3]], ["FICTICIO-HIST-1","FICTICIO-HIST-2"])
                    self.assertEqual([f[37] for f in filas[3:]], [1,2,3,"Hero","Hero","No encontrado"])
                    self.assertEqual(len({f[0] for f in filas[1:]}), 8)
                finally:
                    w.close()

    def test_06_mapa_primera_coincidencia(self):
        with ZipFile(BytesIO(self.complete["zip"])) as z:
            with BytesIO(z.read(self.complete["reportes"]["Mapa ITALIKA"])) as b:
                w = load_workbook(b, read_only=True, data_only=True)
                try:
                    filas = list(w.active.values)
                    self.assertEqual((len(filas), len(filas[0])), (7,13))
                    self.assertEqual(filas[0][0], "CESIT:")
                    self.assertEqual(filas[0][5], "C.P:")
                    self.assertEqual([f[5] for f in filas[1:]], ["00001","00001","00002","00002","00003","00003"])
                finally:
                    w.close()

    def test_07_formatos(self):
        with ZipFile(BytesIO(self.complete["zip"])) as z:
            with BytesIO(z.read(self.complete["reportes"]["BDD CESIT Acumulada"])) as b:
                w=load_workbook(b,read_only=False)
                try:
                    self.assertIn("Reporte General", w.sheetnames)
                    self.assertIn("D2:G2",w["Reporte General"].merged_cells)
                    self.assertIn("Hoja1", w.sheetnames)
                    self.assertIsNotNone(w["Hoja1"].auto_filter.ref)
                finally:
                    w.close()

    def test_08_ejecuciones_independientes(self):
        r = generar_demo()
        self.assertEqual(r["estado"], "completado")
        self.assertEqual(r["total"],8)
        self.assertEqual(r["reportes"],self.complete["reportes"])
        self.assertNotIn("Mapa ITALIKA", self.partial["reportes"])
        self.assertIn("Mapa ITALIKA", r["reportes"])

    def test_09_sin_carga_real(self):
        app = (Path(__file__).resolve().parents[1]/"app.py").read_text(encoding="utf-8")
        self.assertNotIn("ui.input_file",app)

if __name__=="__main__":
    unittest.main()
