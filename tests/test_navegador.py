from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile
from io import BytesIO
import unittest
from openpyxl import load_workbook
from demo import crear_bases,CORTE
from motor.navegador import detectar,generar,EntradaInvalida,REPORTES,valores_metas

class NavegadorTests(unittest.TestCase):
    def crear(self,root,cp=False):
        entrada=root/'entrada'
        rutas=crear_bases(entrada,cp_faltante=cp)
        return entrada,{k:p.name for k,p in rutas.items()}

    def test_deteccion(self):
        with TemporaryDirectory() as t:
            d,n=self.crear(Path(t))
            self.assertEqual(detectar(d,n)['corte'],CORTE)

    def test_generacion_formato_pilar_y_zip(self):
        with TemporaryDirectory() as t:
            root=Path(t); d,n=self.crear(root)
            metas={'ITALIKA':20,'HERO':5,'BENELLI':3,'MORBIDELLI':2}
            r=generar(d,root/'salida',n,metas)
            self.assertEqual((r['estado'],r['total'],r['mapa']),('completado',8,6))
            self.assertEqual(set(r['reportes']),set(REPORTES))
            with ZipFile(root/'salida/resultado.zip') as z:
                self.assertEqual(set(z.namelist()),set(r['reportes'].values()))
                self.assertIsNone(z.testzip())
                with BytesIO(z.read(r['reportes']['Consolidado Dashboard'])) as b:
                    w=load_workbook(b,read_only=True,data_only=True)
                    try:
                        f=list(w['Hoja1'].values)
                        self.assertEqual([row[37] for row in f[3:]],[1,2,3,'Hero','Hero','No encontrado'])
                        self.assertEqual(len({row[0] for row in f[1:]}),8)
                    finally:w.close()
                with BytesIO(z.read(r['reportes']['BDD CESIT Acumulada'])) as b:
                    w=load_workbook(b)
                    try:
                        self.assertIn('D2:G2',w['Reporte General'].merged_cells)
                        self.assertEqual(w['Reporte General']['C4'].value,20)
                        self.assertIsNotNone(w['Hoja1'].auto_filter.ref)
                    finally:w.close()
            # Una segunda corrida no sobrescribe el destino anterior.
            with self.assertRaises(FileExistsError):generar(d,root/'salida',n,metas)
            self.assertTrue((root/'salida/resultado.zip').exists())

    def test_parcial(self):
        with TemporaryDirectory() as t:
            root=Path(t); d,n=self.crear(root,True);r=generar(d,root/'salida',n)
            self.assertEqual((r['estado'],len(r['reportes']),r['sin_cp']),('parcial',4,2))
            self.assertNotIn('Mapa ITALIKA',r['reportes'])
            self.assertFalse(r['metas_proporcionadas'])

    def test_nombre_invalido(self):
        with TemporaryDirectory() as t:
            root=Path(t); d,n=self.crear(root); n['clientes']='../Base de Clientes.xlsx'
            with self.assertRaises(EntradaInvalida):detectar(d,n)

    def test_rol_incorrecto(self):
        with TemporaryDirectory() as t:
            d,n=self.crear(Path(t));n['entrevistas'],n['estatus']=n['estatus'],n['entrevistas']
            with self.assertRaises(EntradaInvalida):detectar(d,n)

    def test_xlsx_falso(self):
        with TemporaryDirectory() as t:
            d,n=self.crear(Path(t));(d/n['clientes']).write_bytes(b'no-xlsx')
            with self.assertRaises(EntradaInvalida):detectar(d,n)

    def test_xml_peligroso(self):
        with TemporaryDirectory() as t:
            d,n=self.crear(Path(t))
            with ZipFile(d/n['clientes'],'a') as z: z.writestr('xl/peligro.xml','<!DOCTYPE a [<!ENTITY e SYSTEM "file:///tmp/confidencial">]><a>&e;</a>')
            with self.assertRaises(EntradaInvalida):detectar(d,n)

    def test_historico_posterior(self):
        with TemporaryDirectory() as t:
            d,n=self.crear(Path(t)); destino='Consolidado Cesit Dashboard_Abril_2030_Semana 1.xlsx'
            (d/n['dashboard']).rename(d/destino);n['dashboard']=destino
            with self.assertRaises(EntradaInvalida):detectar(d,n)

    def test_metas(self):
        for m in ({'ITALIKA':2},{'ITALIKA':-1,'HERO':2,'BENELLI':2,'MORBIDELLI':2}):
            with self.assertRaises(EntradaInvalida):valores_metas(m)
        self.assertEqual(valores_metas(None),{})

    def test_sin_formulario_red(self):
        raiz=Path(__file__).resolve().parents[1]
        html=(raiz/'www/local/index.html').read_text(); js=(raiz/'www/local/local.js').read_text()
        self.assertIn("connect-src 'none'",html);self.assertIn("form-action 'none'",html)
        self.assertNotIn('<form',html);self.assertNotIn('fetch(',js)
        self.assertNotIn('XMLHttpRequest',js);self.assertIn('new Worker("worker.js",{type:"module"})',js)

if __name__=='__main__':unittest.main()
