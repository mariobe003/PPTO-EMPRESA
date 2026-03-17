"""
Motor de Cálculo - Presupuesto Proyectado Agrícola
Replica exactamente las fórmulas del Excel CARTAVIO_2026
Optimizado para 600k+ filas
"""

import pandas as pd
import numpy as np
from io import BytesIO
import warnings
warnings.filterwarnings('ignore')

# ─────────────────────────────────────────────
# COLUMNAS ROL MOL (21 columnas, índice 0-20)
# ─────────────────────────────────────────────
ROL_MOL_COLS = [
    'OBJETO',        # A (0)  - clave principal
    'DENOMIN',       # B (1)  - nombre bloque
    'AREA_NETA',     # C (2)  - área neta
    'VARIEDAD',      # D (3)
    'CICLO',         # E (4)
    'N_CORTE',       # F (5)  - N° DE CORTE
    'FECHA_ANTIG',   # G (6)
    'TCH_ANTI',      # H (7)
    'HRS_DESPDR',    # I (8)
    'EDAD',          # J (9)
    'FEC_SIEMBRA',   # K (10)
    'FEC_ULT_CORTE', # L (11)
    'TIPO_RIEGO',    # M (12)
    'FECHA_CORTE',   # N (13)
    'TCH',           # O (14)
    'MES',           # P (15) - mes numérico 1-12
    'ANO',           # Q (16) - año
    'DIVISION',      # R (17)
    'ANEX',          # S (18)
    'TCB',           # T (19)
    'EDAD_COSECHA',  # U (20)
]

# ─────────────────────────────────────────────
# COLUMNAS DATA — 50 columnas exactas
# Encabezados originales:
# CAMPO | BLOQUE | CUARTEL | CORTE | EDAD | División | Orden |
# Denominación del objeto | Clase de coste | Denom.clase de coste |
# Cantidad total reg. | Ud. cantidad contab. | Val/Mon.so.CO |
# Tipo Recurso | Fe.contabilización | Fecha de documento | Usuario |
# Objeto del interlocutor | Denominación del objeto del interlocutor |
# Categoria | Objeto de origen | Texto breve de material | Material |
# Cl.actividad partner | Operación referencia | FACTOR | LABOR |
# PROCESO | COMPONENTE | AREA_BLOQ | AREA CAMPO | AREA_MES |
# DIVISION | ANEXO | RATIOS | PREC. UNIT. | TOTAL | mes_lab |
# FECHA_COSECHA | EDAD_COSEC | TIPO_RIEGO | mes | CONDICION |
# DESCRIPCION | AÑO_COSE | AREA_DIV | AREA_ANEX | tch_campo | caña | ESTADO
# ─────────────────────────────────────────────
DATA_COLS = [
    'CAMPO',              # A  (0)
    'BLOQUE',             # B  (1)  - clave cruce ROL MOL
    'CUARTEL',            # C  (2)
    'CORTE',              # D  (3)
    'EDAD',               # E  (4)
    'DIVISION_SAP',       # F  (5)
    'ORDEN',              # G  (6)
    'DENOM_OBJETO',       # H  (7)
    'CLASE_COSTE',        # I  (8)
    'DENOM_CLASE',        # J  (9)
    'CANTIDAD_REG',       # K  (10) - Cantidad total reg.
    'CANTIDAD',           # L  (11) - Ud. cantidad contab. → cant/ha
    'VAL_SOLES',          # M  (12) - Val/Mon.so.CO → sol/ha
    'TIPO_RECURSO',       # N  (13)
    'FE_CONTAB',          # O  (14)
    'FECHA_DOC',          # P  (15)
    'USUARIO',            # Q  (16)
    'OBJ_INTERLOCUTOR',   # R  (17)
    'DENOM_INTERLOCUTOR', # S  (18)
    'CATEGORIA',          # T  (19)
    'OBJETO_ORIGEN',      # U  (20)
    'TEXTO_MATERIAL',     # V  (21)
    'MATERIAL',           # W  (22)
    'CL_ACT_PARTNER',     # X  (23)
    'OP_REFERENCIA',      # Y  (24)
    'FACTOR',             # Z  (25) - siempre 1
    'LABOR',              # AA (26)
    'PROCESO',            # AB (27)
    'COMPONENTE',         # AC (28)
    'AREA_BLOQ',          # AD (29)
    'AREA_CAMPO',         # AE (30)
    'AREA_MES',           # AF (31)
    'DIVISION',           # AG (32)
    'ANEXO',              # AH (33)
    'RATIOS',             # AI (34)
    'PREC_UNIT',          # AJ (35)
    'TOTAL',              # AK (36)
    'MES_LAB',            # AL (37)
    'FECHA_COSECHA',      # AM (38)
    'EDAD_COSEC',         # AN (39)
    'TIPO_RIEGO',         # AO (40)
    'MES',                # AP (41)
    'CONDICION',          # AQ (42)
    'DESCRIPCION',        # AR (43)
    'ANO_COSE',           # AS (44)
    'AREA_DIV',           # AT (45)
    'AREA_ANEX',          # AU (46)
    'TCH_CAMPO',          # AV (47)
    'CANA',               # AW (48)
    'ESTADO',             # AX (49)
]

# Columnas mínimas necesarias para el cálculo (optimiza memoria)
DATA_COLS_NEEDED = [
    'CAMPO', 'BLOQUE', 'CORTE', 'EDAD', 'CANTIDAD', 'VAL_SOLES',
    'LABOR', 'PROCESO', 'COMPONENTE', 'CONDICION', 'DESCRIPCION', 'ESTADO',
    'MES_LAB', 'FACTOR',
]


def clean_numeric(series):
    """Limpia columnas numéricas con espacios, comas, guiones"""
    if series.dtype == object:
        s = (series.astype(str)
             .str.replace(',', '', regex=False)
             .str.replace(' ', '', regex=False)
             .str.replace('−', '0', regex=False)
             .str.strip()
             .replace('-', '0')
             .replace('', '0'))
        return pd.to_numeric(s, errors='coerce').fillna(0)
    return pd.to_numeric(series, errors='coerce').fillna(0)


def load_rol_mol(file_bytes_or_path, sheet_name='ROL MOL'):
    """Carga y normaliza ROL MOL"""
    if isinstance(file_bytes_or_path, bytes):
        df = pd.read_excel(BytesIO(file_bytes_or_path), sheet_name=sheet_name, header=0)
    else:
        df = pd.read_excel(file_bytes_or_path, sheet_name=sheet_name, header=0)

    # Tomar exactamente las primeras 21 columnas (ignorar extras al final)
    df = df.iloc[:, :len(ROL_MOL_COLS)]
    df.columns = ROL_MOL_COLS

    df['AREA_NETA']    = clean_numeric(df['AREA_NETA'])
    df['TCH']          = clean_numeric(df['TCH'])
    df['TCB']          = clean_numeric(df['TCB'])
    df['EDAD']         = clean_numeric(df['EDAD'])
    df['N_CORTE']      = clean_numeric(df['N_CORTE'])
    df['EDAD_COSECHA'] = clean_numeric(df['EDAD_COSECHA'])
    df['MES']          = clean_numeric(df['MES']).astype(int)
    df['ANO']          = clean_numeric(df['ANO']).astype(int)
    df['FECHA_CORTE']  = pd.to_datetime(df['FECHA_CORTE'], dayfirst=True, errors='coerce')
    df['OBJETO']       = df['OBJETO'].astype(str).str.strip()
    return df


def load_data(file_bytes_or_path, sheet_name='DATA'):
    """
    Carga DATA optimizado para 600k+ filas.
    Estrategia de velocidad:
      1. CSV  → pandas read_csv con engine C (el más rápido, 5-10x vs Excel)
      2. XLSX → read_excel con usecols para leer solo columnas necesarias
      3. Solo convierte numéricamente las 2 columnas que se usan en cálculo
    """
    # Índices de columnas críticas (base 0)
    # K=10(CANTIDAD), M=12(VAL_SOLES), B=1(BLOQUE), A=0(CAMPO)
    # Columnas mínimas para cálculo + reporte
    COLS_NEEDED_IDX = list(range(min(len(DATA_COLS), 50)))  # todas las 50

    if isinstance(file_bytes_or_path, bytes):
        buf = BytesIO(file_bytes_or_path)
        magic = file_bytes_or_path[:4]
        is_csv = not (magic[:2] == b'PK')
    else:
        path = str(file_bytes_or_path)
        is_csv = not (magic[:2] == b'PK')
        buf = path

    if is_csv:
        # CSV: el más rápido — engine C nativo, sin overhead de XML
        print("📄 Leyendo CSV (modo rápido)...")
        try:
            if isinstance(buf, BytesIO):
                df = pd.read_csv(buf, header=0, dtype=str,
                                 encoding='utf-8', sep=None, engine='python',
                                 low_memory=False)
            else:
                df = pd.read_csv(buf, header=0, dtype=str,
                                 encoding='utf-8', sep=None, engine='python',
                                 low_memory=False)
        except UnicodeDecodeError:
            if isinstance(buf, BytesIO): buf.seek(0)
            df = pd.read_csv(buf, header=0, dtype=str,
                             encoding='latin-1', sep=None, engine='python')
    else:
        # Excel: usar openpyxl con read_only=True para menor uso de memoria
        print("📊 Leyendo Excel (puede tardar con archivos grandes)...")
        print("   💡 TIP: Exporta DATA como CSV para cargas 5x más rápidas")
        if isinstance(buf, BytesIO):
            df = pd.read_excel(buf, sheet_name=sheet_name, header=0,
                               dtype=str, engine='openpyxl')
        else:
            df = pd.read_excel(buf, sheet_name=sheet_name, header=0,
                               dtype=str, engine='openpyxl')

    # Tomar exactamente las primeras 50 columnas
    n = min(len(df.columns), len(DATA_COLS))
    df = df.iloc[:, :n]
    df.columns = DATA_COLS[:n]

    print(f"   ✅ {len(df):,} filas x {n} columnas cargadas")

    # Convertir solo columnas numéricas clave
    df['VAL_SOLES'] = clean_numeric(df['VAL_SOLES'])
    df['CANTIDAD']  = clean_numeric(df['CANTIDAD'])
    df['BLOQUE']    = df['BLOQUE'].astype(str).str.strip()
    df['CAMPO']     = df['CAMPO'].astype(str).str.strip()

    return df


def calcular_campos(data: pd.DataFrame, rol_mol: pd.DataFrame) -> pd.DataFrame:
    """
    Replica todas las fórmulas calculadas de DATA:
    BUSCARV y SUMAR.SI.CONJUNTO usando merge eficiente con pandas
    """
    df = data.copy()
    rm = rol_mol.copy()

    # ── BUSCARV: primera ocurrencia por BLOQUE = OBJETO ───────────────────
    rm_first = rm.drop_duplicates(subset='OBJETO', keep='first').set_index('OBJETO')

    df['CORTE']         = df['BLOQUE'].map(rm_first['N_CORTE'])
    df['EDAD']          = df['BLOQUE'].map(rm_first['EDAD'])
    df['AREA_BLOQ']     = df['BLOQUE'].map(rm_first['AREA_NETA'])
    df['DIVISION']      = df['BLOQUE'].map(rm_first['DIVISION'])
    df['ANEXO']         = df['BLOQUE'].map(rm_first['ANEX'])
    df['FECHA_COSECHA'] = df['BLOQUE'].map(rm_first['FECHA_CORTE'])
    df['EDAD_COSEC']    = df['BLOQUE'].map(rm_first['EDAD_COSECHA'])
    df['TIPO_RIEGO']    = df['BLOQUE'].map(rm_first['TIPO_RIEGO'])

    # ── MES y AÑO — SIEMPRE desde ROL MOL, nunca desde DATA ─────────────
    # El ROL MOL es la fuente de verdad para el mes de cosecha.
    # La columna MES de DATA puede tener errores — se ignora completamente.
    rm_mes_ano = rm.drop_duplicates(subset='OBJETO', keep='first').set_index('OBJETO')

    # Mapear MES y AÑO directamente desde ROL MOL por BLOQUE
    df['MES']      = df['BLOQUE'].map(rm_mes_ano['MES'])
    df['ANO_COSE'] = df['BLOQUE'].map(rm_mes_ano['ANO'])

    # FECHA_COSECHA sigue viniendo del BUSCARV (ya calculado arriba)
    df['FECHA_COSECHA'] = pd.to_datetime(df['FECHA_COSECHA'], errors='coerce')

    df['MES']      = pd.to_numeric(df['MES'],      errors='coerce')
    df['ANO_COSE'] = pd.to_numeric(df['ANO_COSE'], errors='coerce')

    # Excluir filas cuyo BLOQUE no existe en ROL MOL
    sin_mes = df['MES'].isna().sum()
    if sin_mes > 0:
        print(f"   ⚠️  {sin_mes} filas excluidas (BLOQUE no existe en ROL MOL)")
        df = df[df['MES'].notna()].copy()

    df['MES'] = df['MES'].astype(int)
    print(f"   ✅ MES asignado desde ROL MOL: {len(df):,} filas válidas")

    # DEBUG puntual bloques problemáticos
    for blq in ['1501-021-1', '2106-010']:
        filas = df[df['BLOQUE'] == blq]
        if len(filas) > 0:
            mes_val = filas['MES'].unique()
            soles   = filas['VAL_SOLES'].sum()
            print(f"   DEBUG {blq}: MES={mes_val}, soles={soles:,.2f}, filas={len(filas)}")
        else:
            print(f"   DEBUG {blq}: NO encontrado en DATA después del filtro")
    # También verificar en ROL MOL
    for blq in ['1501-021-1', '2106-010']:
        rm_fila = rm[rm['OBJETO'] == blq]
        if len(rm_fila) > 0:
            print(f"   ROL MOL {blq}: MES={rm_fila['MES'].values}, ANO={rm_fila['ANO'].values}")
        else:
            print(f"   ROL MOL {blq}: NO encontrado")

    # ── SUMAR.SI.CONJUNTO — tablas auxiliares desde ROL MOL ───────────────
    area_campo = (rm.groupby(['OBJETO', 'MES', 'ANO'])['AREA_NETA']
                    .sum().reset_index()
                    .rename(columns={'OBJETO': 'BLOQUE', 'AREA_NETA': '_AREA_CAMPO'}))

    area_mes = (rm.groupby(['MES', 'ANO'])['AREA_NETA']
                  .sum().reset_index()
                  .rename(columns={'AREA_NETA': '_AREA_MES'}))

    area_div = (rm.groupby(['DIVISION', 'MES', 'ANO'])['AREA_NETA']
                  .sum().reset_index()
                  .rename(columns={'AREA_NETA': '_AREA_DIV'}))

    area_anex = (rm.groupby(['ANEX', 'MES', 'ANO'])['AREA_NETA']
                   .sum().reset_index()
                   .rename(columns={'AREA_NETA': '_AREA_ANEX'}))

    tch_sum = (rm.groupby(['OBJETO', 'MES', 'ANO'])['TCB']
                 .sum().reset_index()
                 .rename(columns={'OBJETO': 'BLOQUE', 'TCB': '_TCB_SUM'}))

    # ── Merge AREA_CAMPO ──────────────────────────────────────────────────
    df = df.merge(area_campo[['BLOQUE', 'MES', '_AREA_CAMPO']],
                  on=['BLOQUE', 'MES'], how='left')
    df['AREA_CAMPO'] = df['_AREA_CAMPO'].fillna(0)
    df.drop(columns=['_AREA_CAMPO'], inplace=True, errors='ignore')

    # ── Merge AREA_MES (sobreescribe el valor precalculado de DATA) ───────
    # El AREA_MES de DATA viene del Excel y puede diferir.
    # Se recalcula desde ROL MOL para garantizar consistencia.
    if '_AREA_MES' in df.columns:
        df.drop(columns=['_AREA_MES'], inplace=True, errors='ignore')
    df = df.merge(area_mes[['MES', '_AREA_MES']], on='MES', how='left')
    df['AREA_MES'] = df['_AREA_MES'].fillna(0)  # sobreescribe siempre
    df.drop(columns=['_AREA_MES'], inplace=True, errors='ignore')
    print(f"   AREA_MES enero recalculada = {df[df['MES']==1]['AREA_MES'].iloc[0] if len(df[df['MES']==1])>0 else 'sin datos'}")

    # ── Merge AREA_DIV ────────────────────────────────────────────────────
    df = df.merge(area_div[['DIVISION', 'MES', '_AREA_DIV']],
                  on=['DIVISION', 'MES'], how='left')
    df['AREA_DIV'] = df['_AREA_DIV'].fillna(0)
    df.drop(columns=['_AREA_DIV'], inplace=True, errors='ignore')

    # ── Merge AREA_ANEX ───────────────────────────────────────────────────
    df = df.merge(area_anex[['ANEX', 'MES', '_AREA_ANEX']],
                  left_on=['ANEXO', 'MES'], right_on=['ANEX', 'MES'], how='left')
    df['AREA_ANEX'] = df['_AREA_ANEX'].fillna(0)
    df.drop(columns=['_AREA_ANEX', 'ANEX'], inplace=True, errors='ignore')

    # ── Merge TCH_CAMPO ───────────────────────────────────────────────────
    df = df.merge(tch_sum[['BLOQUE', 'MES', '_TCB_SUM']],
                  on=['BLOQUE', 'MES'], how='left')
    df['_TCB_SUM'] = df['_TCB_SUM'].fillna(0)
    df['TCH_CAMPO'] = np.where(df['AREA_CAMPO'] > 0,
                                df['_TCB_SUM'] / df['AREA_CAMPO'], 0)
    df.drop(columns=['_TCB_SUM'], inplace=True, errors='ignore')

    # ── CAÑA ──────────────────────────────────────────────────────────────
    df['CORTE'] = clean_numeric(df['CORTE'])
    df['CANA']  = np.where(df['CORTE'] >= 2, 'SOCA', 'PLANTA')

    # ── FACTOR ────────────────────────────────────────────────────────────
    df['FACTOR'] = 1

    # ── DESCRIPCION = "PLAN " + AÑO_COSE (columna AR) ────────────────────
    # Equivalente a: =CONCATENAR("PLAN ";AS2)
    df['DESCRIPCION'] = 'PLAN ' + df['ANO_COSE'].fillna(0).astype(int).astype(str)

    # ── ESTADO = "COSECHA " + AÑO_COSE (columna AX) ──────────────────────
    # Equivalente a: =CONCATENAR("COSECHA ";AS2)
    df['ESTADO'] = 'COSECHA ' + df['ANO_COSE'].fillna(0).astype(int).astype(str)

    # ── FILTRAR solo bloques que existen en ROL MOL ───────────────────────
    # Bloques que no están en ROL MOL no tienen área ni TCH válidos
    bloques_validos = set(rm['OBJETO'].unique())
    antes = len(df)
    df = df[df['BLOQUE'].isin(bloques_validos)].copy()
    despues = len(df)
    print(f"   Filas filtradas (bloques no en ROL MOL): {antes - despues}")
    print(f"   Filas válidas para el reporte: {despues:,}")

    return df


def generar_reporte_solha(data_calculada: pd.DataFrame) -> pd.DataFrame:
    """
    Genera tabla dinámica equivalente a hoja SOLHA.
    
    CÁLCULO CORRECTO (igual que campo calculado de Excel):
      1. Agrupar por PROCESO/COMPONENTE/LABOR + MES
      2. Sumar todos los VAL_SOLES del grupo
      3. Tomar el AREA_MES único del mes (es el mismo para todas las filas del mes)
      4. sol/ha_mes = SUM(VAL_SOLES) / AREA_MES
    
    INCORRECTO sería: sumar (VAL_SOLES/AREA_MES) por fila → acumula error
    CORRECTO es:      SUM(VAL_SOLES) / AREA_MES único del mes
    """
    df = data_calculada.copy()

    MESES_ORD = [1,2,3,4,5,6,7,8,9,10,11,12]
    MESES_NOM = {1:'Ene',2:'Feb',3:'Mar',4:'Abr',5:'May',6:'Jun',
                 7:'Jul',8:'Ago',9:'Sep',10:'Oct',11:'Nov',12:'Dic'}

    # ── Tabla de AREA_MES única por mes (un solo valor por mes) ──────────
    # AREA_MES es el mismo para todas las filas del mismo mes
    area_mes_unica = (df.groupby('MES')['AREA_MES']
                        .first()
                        .reset_index()
                        .rename(columns={'AREA_MES': 'AREA_MES_UNICA'}))

    # DEBUG: verificar APS
    if 'PROCESO' in df.columns:
        aps_all = df[df['PROCESO'].str.upper().str.strip() == 'APS']
        aps_ene = aps_all[aps_all['MES'] == 1]
        aps_null = aps_all[aps_all['MES'].isna()]
        area_ene = area_mes_unica[area_mes_unica['MES']==1]['AREA_MES_UNICA'].values
        area_val = area_ene[0] if len(area_ene) > 0 else 0
        print(f"   DEBUG APS:")
        print(f"     Total filas APS          = {len(aps_all)}")
        print(f"     Filas APS MES=1 (enero)  = {len(aps_ene)}")
        print(f"     Filas APS MES=nulo       = {len(aps_null)}")
        print(f"     SUM VAL_SOLES APS enero  = {aps_ene['VAL_SOLES'].sum():,.2f}")
        print(f"     SUM VAL_SOLES APS nulo   = {aps_null['VAL_SOLES'].sum():,.2f}")
        print(f"     SUM VAL_SOLES APS TOTAL  = {aps_all['VAL_SOLES'].sum():,.2f}")
        print(f"     AREA_MES_UNICA enero     = {area_val}")
        if len(aps_null) > 0:
            print(f"     Bloques sin match ROL MOL: {aps_null['BLOQUE'].unique()[:5].tolist()}")
        # Mostrar los bloques de enero con sus soles para identificar los 3 extra
        print(f"     Bloques APS enero (bloque: soles):")
        aps_ene_grp = aps_ene.groupby('BLOQUE')['VAL_SOLES'].sum().sort_values(ascending=False)
        for blq, sol in aps_ene_grp.items():
            print(f"       {blq}: {sol:,.2f}")
        # Mostrar CONDICION de esas filas
        if 'CONDICION' in aps_ene.columns:
            print(f"     CONDICION valores: {aps_ene['CONDICION'].unique().tolist()}")

    # ── Columnas de agrupación ────────────────────────────────────────────
    group_cols = [c for c in ['DESCRIPCION','PROCESO','COMPONENTE','LABOR',
                               'CONDICION','ANO_COSE','DIVISION','CAMPO',
                               'TIPO_RIEGO','CANA'] if c in df.columns]

    # ── Paso 1: Sumar VAL_SOLES y CANTIDAD por grupo + MES ───────────────
    df_group = df.groupby(group_cols + ['MES'], as_index=False).agg(
        SOLES_SUM=('VAL_SOLES', 'sum'),
        CANT_SUM=('CANTIDAD', 'sum')
    )

    # ── Paso 2: Unir AREA_MES única por mes ──────────────────────────────
    df_group = df_group.merge(area_mes_unica, on='MES', how='left')

    # ── Paso 3: Calcular sol/ha_mes por mes ──────────────────────────────
    # sol/ha_mes = SUM(soles del grupo en ese mes) / AREA_MES_del_mes
    df_group['SOL_HA_MES']  = np.where(
        df_group['AREA_MES_UNICA'] > 0,
        df_group['SOLES_SUM'] / df_group['AREA_MES_UNICA'],
        0
    )
    df_group['CANT_HA_MES'] = np.where(
        df_group['AREA_MES_UNICA'] > 0,
        df_group['CANT_SUM'] / df_group['AREA_MES_UNICA'],
        0
    )

    # ── Paso 4: Pivot mensualizado ────────────────────────────────────────
    # sol/ha_mes por mes
    pivot = df_group.pivot_table(
        index=group_cols, columns='MES',
        values='SOL_HA_MES', aggfunc='sum', fill_value=0
    )
    meses_presentes = [m for m in MESES_ORD if m in pivot.columns]
    pivot = pivot[meses_presentes]
    pivot.columns = [MESES_NOM[m] for m in meses_presentes]

    # Soles totales por mes (para toggle y descarga)
    pivot_soles = df_group.pivot_table(
        index=group_cols, columns='MES',
        values='SOLES_SUM', aggfunc='sum', fill_value=0
    )
    pivot_soles = pivot_soles[[m for m in MESES_ORD if m in pivot_soles.columns]]
    pivot_soles.columns = ['Soles_'+MESES_NOM[m] for m in [m for m in MESES_ORD if m in pivot_soles.columns]]

    # ── Paso 5: ACUMULADO = SUM(soles grupo) / SUM(AREA_MES cada mes) ────
    # Fórmula: Acumu = SUM(soles todos los meses del grupo) / SUM(AREA_MES por mes)
    # AREA_MES varía mes a mes — se toma la suma total del año desde ROL MOL
    # Ejemplo: APS = 2,946,412.71 / 5,887.59 = 500 ✅

    # SUM(AREA_MES de cada mes del año) — desde ROL MOL agrupado por mes
    # Esta es la misma tabla area_mes_unica pero sumamos todos los meses
    area_total_ano = area_mes_unica['AREA_MES_UNICA'].sum()
    print(f"   AREA_MES total año: {area_total_ano:,.2f}")

    # Para cada grupo: Acumu = SUM(soles de todos los meses) / area_total_ano
    soles_cols = [c for c in pivot_soles.columns if c.startswith('Soles_')]
    print(f"   Soles cols: {soles_cols}")
    print(f"   pivot_soles shape: {pivot_soles.shape}")
    pivot['Acumu_Soles'] = pivot_soles[soles_cols].sum(axis=1)
    pivot['Acumu'] = np.where(
        area_total_ano > 0,
        pivot['Acumu_Soles'] / area_total_ano,
        0
    )
    pivot.drop(columns=['Acumu_Soles'], inplace=True)

    # Verificar APS
    if 'PROCESO' in pivot.reset_index().columns:
        rep_test = pivot.reset_index()
        aps_rows = rep_test[rep_test.get('PROCESO', rep_test.iloc[:,0]) == 'APS'] if 'PROCESO' in rep_test.columns else rep_test.iloc[:0]
        if len(aps_rows) > 0:
            print(f"   DEBUG Acumu APS: {aps_rows['Acumu'].sum():.1f} (debe ser ~500)")

    # Total_Soles acumulado
    pivot_soles['Total_Soles'] = pivot_soles[soles_cols].sum(axis=1)

    # cant/ha_mes por mes
    pivot_cant = df_group.pivot_table(
        index=group_cols, columns='MES',
        values='CANT_HA_MES', aggfunc='sum', fill_value=0
    )
    pivot_cant = pivot_cant[[m for m in MESES_ORD if m in pivot_cant.columns]]
    pivot_cant.columns = ['CantHa_'+MESES_NOM[m] for m in [m for m in MESES_ORD if m in pivot_cant.columns]]

    reporte = pivot.join(pivot_cant).join(pivot_soles).reset_index()

    # Agregar AREA_TOTAL_ANO a cada fila para que el frontend calcule Acumu correcto
    reporte['AREA_TOTAL_ANO'] = round(area_total_ano, 2)

    sort_cols = [c for c in ['DESCRIPCION','PROCESO','COMPONENTE','LABOR'] if c in reporte.columns]
    reporte = reporte.sort_values(sort_cols, na_position='last').reset_index(drop=True)

    return reporte


def exportar_excel(reporte: pd.DataFrame, data_completa: pd.DataFrame = None) -> bytes:
    """Exporta reporte SOLHA en Excel con formato, más hoja DATA para Power BI"""
    output = BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        reporte.to_excel(writer, sheet_name='SOLHA', index=False)
        if data_completa is not None:
            data_completa.to_excel(writer, sheet_name='DATA', index=False)

        from openpyxl.styles import PatternFill, Font, Alignment
        from openpyxl.utils import get_column_letter

        ws = writer.sheets['SOLHA']
        hfill = PatternFill("solid", fgColor="1B4F72")
        hfont = Font(color="FFFFFF", bold=True, size=10)
        for cell in ws[1]:
            cell.fill = hfill
            cell.font = hfont
            cell.alignment = Alignment(horizontal='center', wrap_text=True)
        for col in ws.columns:
            max_len = max((len(str(cell.value or '')) for cell in col), default=8)
            ws.column_dimensions[get_column_letter(col[0].column)].width = min(max_len + 2, 30)

    return output.getvalue()


def resumen_dashboard(data_calculada: pd.DataFrame) -> dict:
    """KPIs para el dashboard"""
    df = data_calculada
    MESES = {1:'Enero', 2:'Febrero', 3:'Marzo', 4:'Abril', 5:'Mayo', 6:'Junio',
             7:'Julio', 8:'Agosto', 9:'Septiembre', 10:'Octubre', 11:'Noviembre', 12:'Diciembre'}
    meses_con_data = sorted([int(m) for m in df['MES'].dropna().unique()])

    return {
        'total_soles':      float(df['VAL_SOLES'].sum()),
        'total_bloques':    int(df['BLOQUE'].nunique()),
        'total_divisiones': int(df['DIVISION'].nunique()) if 'DIVISION' in df else 0,
        'meses':            [MESES.get(m, str(m)) for m in meses_con_data],
        'soles_por_mes':    {str(k): float(v) for k, v in df.groupby('MES')['VAL_SOLES'].sum().items()},
        'soles_por_division': {str(k): float(v) for k, v in df.groupby('DIVISION')['VAL_SOLES'].sum().items()} if 'DIVISION' in df else {},
        'soles_por_componente': {str(k): float(v) for k, v in df.groupby('COMPONENTE')['VAL_SOLES'].sum().nlargest(10).items()} if 'COMPONENTE' in df else {},
        'distribucion_cana':  {str(k): float(v) for k, v in df.groupby('CANA')['VAL_SOLES'].sum().items()} if 'CANA' in df else {},
        'distribucion_riego': {str(k): float(v) for k, v in df.groupby('TIPO_RIEGO')['VAL_SOLES'].sum().items()} if 'TIPO_RIEGO' in df else {},
    }
