"""
match_ean_productid.py
----------------------
Hace match entre dos archivos Excel:
  - Archivo 1 (maestro): contiene IdProducto + EAN
  - Archivo 2 (EAN list): contiene solo EANs

Resultado: Archivo 2 con el IdProducto correspondiente en la columna de al lado,
           respetando el orden original del archivo de EANs.

USO:
    python match_ean_productid.py

CONFIGURACIÓN (editar las variables de la sección CONFIG):
    - ARCHIVO_MAESTRO   : ruta al Excel que tiene IdProducto y EAN
    - ARCHIVO_EANS      : ruta al Excel que solo tiene EANs
    - ARCHIVO_SALIDA    : nombre del archivo de resultado
    - COL_EAN_MAESTRO   : nombre de la columna EAN en el archivo maestro
    - COL_ID_MAESTRO    : nombre de la columna IdProducto en el archivo maestro
    - COL_EAN_EANS      : nombre de la columna EAN en el archivo de EANs
    - HOJA_MAESTRO      : nombre/índice de la hoja del archivo maestro (0 = primera)
    - HOJA_EANS         : nombre/índice de la hoja del archivo de EANs (0 = primera)
"""

import pandas as pd
import sys
from pathlib import Path

# ============================================================
#  CONFIG — editar aquí
# ============================================================
ARCHIVO_MAESTRO  = "maestro.xlsx"        # Archivo con IdProducto + EAN
ARCHIVO_EANS     = "eans.xlsx"           # Archivo que solo tiene EANs
ARCHIVO_SALIDA   = "resultado.xlsx"      # Archivo de salida

COL_EAN_MAESTRO  = "EAN"                 # Nombre col EAN en el maestro
COL_ID_MAESTRO   = "IdProducto"          # Nombre col IdProducto en el maestro
COL_EAN_EANS     = "EAN"                 # Nombre col EAN en el archivo de EANs

HOJA_MAESTRO     = 0                     # 0 = primera hoja (o pon el nombre: "Sheet1")
HOJA_EANS        = 0                     # 0 = primera hoja
# ============================================================


def cargar_excel(ruta, hoja, dtype_str_cols):
    """Carga un Excel leyendo las columnas indicadas como string para evitar
    que EANs numéricos pierdan ceros o se conviertan a float."""
    ruta = Path(ruta)
    if not ruta.exists():
        print(f"[ERROR] No se encontró el archivo: {ruta}")
        sys.exit(1)

    df = pd.read_excel(ruta, sheet_name=hoja, dtype={c: str for c in dtype_str_cols})
    # Limpiar espacios en blanco en todas las columnas de texto
    for col in df.select_dtypes(include="object").columns:
        df[col] = df[col].str.strip()
    return df


def main():
    print("Cargando archivos...")

    df_maestro = cargar_excel(ARCHIVO_MAESTRO, HOJA_MAESTRO,
                               dtype_str_cols=[COL_EAN_MAESTRO, COL_ID_MAESTRO])
    df_eans    = cargar_excel(ARCHIVO_EANS,    HOJA_EANS,
                               dtype_str_cols=[COL_EAN_EANS])

    # Verificar que las columnas existen
    for col, archivo in [(COL_EAN_MAESTRO, ARCHIVO_MAESTRO),
                         (COL_ID_MAESTRO,  ARCHIVO_MAESTRO),
                         (COL_EAN_EANS,    ARCHIVO_EANS)]:
        df = df_maestro if archivo == ARCHIVO_MAESTRO else df_eans
        if col not in df.columns:
            print(f"[ERROR] Columna '{col}' no encontrada en '{archivo}'.")
            print(f"        Columnas disponibles: {list(df.columns)}")
            sys.exit(1)

    # Construir diccionario EAN → IdProducto desde el maestro
    # Si hay EANs duplicados en el maestro se conserva el primero
    mapa_ean_id = (
        df_maestro[[COL_EAN_MAESTRO, COL_ID_MAESTRO]]
        .drop_duplicates(subset=COL_EAN_MAESTRO, keep="first")
        .set_index(COL_EAN_MAESTRO)[COL_ID_MAESTRO]
        .to_dict()
    )

    # Hacer el match respetando el orden original del archivo de EANs
    df_resultado = df_eans.copy()
    df_resultado[COL_ID_MAESTRO] = df_resultado[COL_EAN_EANS].map(mapa_ean_id)

    # Reordenar columnas: EAN primero, IdProducto a continuación
    cols = [COL_EAN_EANS, COL_ID_MAESTRO] + [
        c for c in df_resultado.columns
        if c not in (COL_EAN_EANS, COL_ID_MAESTRO)
    ]
    df_resultado = df_resultado[cols]

    # Estadísticas
    total       = len(df_resultado)
    encontrados = df_resultado[COL_ID_MAESTRO].notna().sum()
    sin_match   = total - encontrados

    print(f"\nResultados:")
    print(f"  Total EANs procesados : {total}")
    print(f"  Con IdProducto        : {encontrados}")
    print(f"  Sin match             : {sin_match}")

    if sin_match > 0:
        eans_sin_match = df_resultado.loc[
            df_resultado[COL_ID_MAESTRO].isna(), COL_EAN_EANS
        ].tolist()
        print(f"\n  EANs sin match ({sin_match}):")
        for ean in eans_sin_match[:20]:   # muestra hasta 20
            print(f"    - {ean}")
        if sin_match > 20:
            print(f"    ... y {sin_match - 20} más.")

    # Guardar resultado
    df_resultado.to_excel(ARCHIVO_SALIDA, index=False)
    print(f"\n✅ Archivo guardado: {ARCHIVO_SALIDA}")


if __name__ == "__main__":
    main()
