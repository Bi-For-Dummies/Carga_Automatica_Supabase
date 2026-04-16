import pandas as pd
import re
from supabase import create_client
from datetime import datetime

# ============================================================
#  CONFIGURACIÓN — edita solo esta sección
# ============================================================
SUPABASE_URL  = "https://TU-PROYECTO.supabase.co"   # ← reemplaza
SUPABASE_KEY  = "TU-ANON-KEY"                        # ← reemplaza

RUTA_EXCEL    = r"G:\My Drive\Dataset Python\BD_Power_BI.xlsx"
HOJA_EXCEL    = "Empleados"

TABLA         = "dim_historico_empleados"  # esquema público
COLUMNA_LLAVE = "cedula"                   # llave primaria para upsert
# ============================================================


# ----------------------------------------------------------
# Mapeo EXACTO: nombre original del Excel → nombre en Supabase
# Si tu tabla ya tiene columnas creadas con nombres distintos,
# ajusta aquí el lado derecho del diccionario.
# ----------------------------------------------------------
MAPEO_COLUMNAS = {
    "Contrato"                  : "contrato",
    "Cedula"                    : "cedula",
    "Nombre"                    : "nombre",
    "Primer Nombre"             : "primer_nombre",
    "Segundo Nombre"            : "segundo_nombre",
    "Primer Apellido"           : "primer_apellido",
    "Segundo Apellido"          : "segundo_apellido",
    "Cod.Tipo.Ident"            : "cod_tipo_ident",
    "Tipo.Identificacion"       : "tipo_identificacion",
    "Cod.Ciudad.Expedicion"     : "cod_ciudad_expedicion",
    "Ciudad.Expedicion"         : "ciudad_expedicion",
    "Fecha.Nacimiento"          : "fecha_nacimiento",
    "Cod.Ciudad.Nacim"          : "cod_ciudad_nacim",
    "Ciudad.Nacimiento"         : "ciudad_nacimiento",
    "Telefono.1"                : "telefono_1",
    "Telefono.2"                : "telefono_2",
    "Cod.Ciudad.Resid"          : "cod_ciudad_resid",
    "Ciudad.Residencia"         : "ciudad_residencia",
    "Direccion"                 : "direccion",
    "eMail"                     : "email",
    "Sexo"                      : "sexo",
    "Estado.Civil"              : "estado_civil",
    "Estrato.Social"            : "estrato_social",
    "Grupo.Sanguineo"           : "grupo_sanguineo",
    "Rh"                        : "rh",
    "Fecha.Ingreso"             : "fecha_ingreso",
    "Venc.Contrato"             : "venc_contrato",
    "LiquidarleNomina"          : "liquidarle_nomina",
    "Cod.Tipo.Nomina"           : "cod_tipo_nomina",
    "Tipo.Nomina"               : "tipo_nomina",
    "cod.CC"                    : "cod_cc",
    "Centro.De.Costos"          : "centro_de_costos",
    "Salario"                   : "salario",
    "Salario.Minimo"            : "salario_minimo",
    "Salario.Integral"          : "salario_integral",
    "Prest.Servicios"           : "prest_servicios",
    "Cod.Cargo"                 : "cod_cargo",
    "Cargo"                     : "cargo",
    "Infomación_Cargo"          : "informacion_cargo",
    "Cod.Tipo.Contrato"         : "cod_tipo_contrato",
    "Tipo.De.Contrato"          : "tipo_de_contrato",
    "Cod.Ciudad"                : "cod_ciudad",
    "Ciudad.Labora"             : "ciudad_labora",
    "Sabado.Habil"              : "sabado_habil",
    "Cod.EPS"                   : "cod_eps",
    "Entidad.EPS"               : "entidad_eps",
    "Cod.Pensiones"             : "cod_pensiones",
    "Entidad.Pensiones"         : "entidad_pensiones",
    "Cod.Cesantias"             : "cod_cesantias",
    "Entidad.Cesantidas"        : "entidad_cesantidas",
    "%ARP"                      : "arp",
    "Cod.TipoPago"              : "cod_tipopago",
    "Tipo.De.Pago"              : "tipo_de_pago",
    "Cta.Bancaria"              : "cta_bancaria",
    "Cod.Banco"                 : "cod_banco",
    "Banco"                     : "banco",
    "Tipo.Cta.Banc"             : "tipo_cta_banc",
    "Fecha.Ult.Vacac"           : "fecha_ult_vacac",
    "Fecha.Ult.Cesantias"       : "fecha_ult_cesantias",
    "Fecha.Ult.IntCesantias"    : "fecha_ult_intcesantias",
    "Fecha.Ult.Visita.Domic"    : "fecha_ult_visita_domic",
    "Tipo.De.Cotizante"         : "tipo_de_cotizante",
    "SubTipo.De.Cotizante"      : "subtipo_de_cotizante",
    "Es.Estranjero"             : "es_estranjero",
    "Es.Residente.Exterior"     : "es_residente_exterior",
    "Exoner.Parafiscales"       : "exoner_parafiscales",
    "Retirado"                  : "retirado",
    "Causa.Retiro"              : "causa_retiro",
    "Observaciones"             : "observaciones",
    "Contacto.Emergencia"       : "contacto_emergencia",
}

COLUMNAS_FECHA = [
    "fecha_nacimiento", "fecha_ingreso", "venc_contrato",
    "fecha_ult_vacac", "fecha_ult_cesantias",
    "fecha_ult_intcesantias", "fecha_ult_visita_domic",
]


# ----------------------------------------------------------
# Funciones
# ----------------------------------------------------------

def cargar_y_limpiar_excel(ruta, hoja, mapeo):
    print(f"\n📂 Leyendo: {ruta}  |  Hoja: {hoja}")
    df = pd.read_excel(ruta, sheet_name=hoja, dtype=str)  # todo como texto primero

    # Renombrar con el mapeo exacto
    df = df.rename(columns=mapeo)

    # Eliminar columnas que no están en el mapeo (por si el Excel tiene extras)
    columnas_validas = list(mapeo.values())
    df = df[[c for c in df.columns if c in columnas_validas]]

    # Eliminar filas completamente vacías
    df = df.dropna(how="all")

    print(f"   ✅ {len(df):,} filas  |  {len(df.columns)} columnas cargadas")
    return df


def limpiar_fechas(df, columnas_fecha):
    """Convierte fechas al formato ISO 8601 que acepta Supabase (YYYY-MM-DD)"""
    for col in columnas_fecha:
        if col in df.columns:
            convertida = pd.to_datetime(df[col], errors="coerce")
            # Fechas absurdas como 1899-12-30 → None
            df[col] = convertida.apply(
                lambda x: x.strftime("%Y-%m-%d")
                if pd.notnull(x) and x.year > 1900
                else None
            )
    return df


def limpiar_nulos(df):
    """Convierte NaN / 'nan' / 'NaT' a None para que Supabase los registre como NULL"""
    df = df.replace({"nan": None, "NaT": None, "None": None, "": None})
    df = df.where(pd.notnull(df), None)
    return df


def subir_en_lotes(df, supabase, tabla, llave, tam_lote=500):
    """
    Sube los datos en lotes para evitar timeouts.
    Usa upsert: inserta nuevos y actualiza existentes por la llave primaria.
    """
    registros = df.to_dict(orient="records")
    total = len(registros)
    lotes = [registros[i:i+tam_lote] for i in range(0, total, tam_lote)]

    print(f"\n🚀 Subiendo {total:,} registros en {len(lotes)} lotes de {tam_lote}...")

    exitosos = 0
    for idx, lote in enumerate(lotes, 1):
        try:
            supabase.table(tabla).upsert(lote, on_conflict=llave).execute()
            exitosos += len(lote)
            print(f"   Lote {idx}/{len(lotes)} ✅  ({exitosos:,}/{total:,} registros)")
        except Exception as e:
            print(f"   Lote {idx}/{len(lotes)} ❌  Error: {e}")

    return exitosos


# ----------------------------------------------------------
# Ejecución principal
# ----------------------------------------------------------
if __name__ == "__main__":
    inicio = datetime.now()

    print("\n" + "=" * 65)
    print("  ACTUALIZACIÓN AUTOMÁTICA — BASE DE PERSONAL → SUPABASE")
    print("=" * 65)
    print(f"  Tabla destino : {TABLA}")
    print(f"  Llave primaria: {COLUMNA_LLAVE}")
    print(f"  Inicio        : {inicio.strftime('%Y-%m-%d %H:%M:%S')}")
    print("=" * 65)

    try:
        # PASO 1 — Leer Excel
        df = cargar_y_limpiar_excel(RUTA_EXCEL, HOJA_EXCEL, MAPEO_COLUMNAS)

        # PASO 2 — Limpiar fechas
        print("\n🔄 Procesando fechas...")
        df = limpiar_fechas(df, COLUMNAS_FECHA)
        print("   ✅ Fechas normalizadas a formato YYYY-MM-DD")

        # PASO 3 — Limpiar nulos
        print("\n🔄 Limpiando valores vacíos...")
        df = limpiar_nulos(df)
        print("   ✅ Valores vacíos convertidos a NULL")

        # PASO 4 — Preview
        print("\n📊 Vista previa (primeras 3 filas):")
        print("-" * 65)
        preview_cols = ["cedula", "nombre", "cargo", "centro_de_costos",
                        "fecha_ingreso", "retirado"]
        print(df[[c for c in preview_cols if c in df.columns]].head(3).to_string())
        print("-" * 65)

        # PASO 5 — Conectar y subir
        print("\n🔌 Conectando a Supabase...")
        supabase = create_client(SUPABASE_URL, SUPABASE_KEY)
        print("   ✅ Conexión establecida")

        exitosos = subir_en_lotes(df, supabase, TABLA, COLUMNA_LLAVE)

        # Resumen final
        fin = datetime.now()
        duracion = (fin - inicio).seconds

        print("\n" + "=" * 65)
        print("  ✅ ACTUALIZACIÓN COMPLETADA")
        print("=" * 65)
        print(f"  Registros procesados : {exitosos:,}")
        print(f"  Duración             : {duracion} segundos")
        print(f"  Fin                  : {fin.strftime('%Y-%m-%d %H:%M:%S')}")
        print("=" * 65)

    except FileNotFoundError:
        print(f"\n❌ No se encontró el archivo Excel en:\n   {RUTA_EXCEL}")
        print("   Verifica que la ruta y el nombre del archivo sean correctos.")

    except Exception as e:
        print(f"\n❌ Error inesperado: {e}")
        import traceback
        traceback.print_exc()
