"""Genera cinco bases ficticias localmente, sin subirlas a ningún sitio."""
from argparse import ArgumentParser
from pathlib import Path
from demo import crear_bases
if __name__ == "__main__":
    p=ArgumentParser(description=__doc__)
    p.add_argument("--salida",type=Path,default=Path("datos_demo_local"))
    p.add_argument("--sin-cp",action="store_true")
    a=p.parse_args()
    archivos=crear_bases(a.salida,cp_faltante=a.sin_cp)
    for ruta in archivos.values(): print(ruta)
