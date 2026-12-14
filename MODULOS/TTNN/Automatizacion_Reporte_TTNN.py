import os
import sys
import time
import queue
import shutil
import threading
import importlib.util
import re
import unicodedata
import zipfile
import tempfile
from datetime import datetime
from pathlib import Path
from contextlib import redirect_stdout, redirect_stderr

import tkinter as tk
from tkinter import scrolledtext, messagebox, filedialog
from tkinter import font as tkfont
import pandas as pd


if getattr(sys, 'frozen', False):
    CARPETA = Path(sys.executable).resolve().parent
else:
    CARPETA = Path(__file__).resolve().parent

CARPETA = next(
    (
        carpeta
        for carpeta in (CARPETA, *CARPETA.parents)
        if (carpeta / 'REPORTES').is_dir()
        and (carpeta / 'LOGS').is_dir()
        and (carpeta / 'MODULOS').is_dir()
    ),
    CARPETA.parent.parent
)

PROCESOS = {
    'VL06F': 'prueba_sap.py',
    'RECO': 'prueba_reco.py'
}

PESO_MINIMO_TN = 15

ETIQUETA_VERSION = 'v1.1 | GAQV'

BASE_ANCHO = 1080
BASE_ALTO = 760

EXTENSIONES_EXCEL = ('.xlsx', '.xlsm', '.xls')
MAX_LINEAS_CONSOLA = 3000
MAX_EVENTOS_POR_CICLO = 250

COLUMNAS_VL06F = {
    'Documento compras',
    'Peso total',
    'Centro',
    'Destinatario mcía.'
}

COLUMNAS_RECO = {'Pedido'}

DIRECTORIO_EXPORTACION = Path(r'C:\TEMP')
DIRECTORIOS_EXPORTACION = tuple(dict.fromkeys(
    ruta
    for ruta in (
        DIRECTORIO_EXPORTACION,
        Path.home() / 'Downloads',
        Path.home() / 'Descargas',
        Path.home() / 'OneDrive' / 'Downloads',
        Path.home() / 'OneDrive' / 'Descargas',
        Path(os.environ.get('USERPROFILE', str(Path.home()))) / 'Downloads',
        Path(os.environ.get('USERPROFILE', str(Path.home()))) / 'Descargas',
        Path(os.environ.get('OneDrive', '')) / 'Downloads'
            if os.environ.get('OneDrive') else None,
        Path(os.environ.get('OneDrive', '')) / 'Descargas'
            if os.environ.get('OneDrive') else None
    )
    if ruta is not None
))

DIRECTORIO_VL06F = CARPETA / 'REPORTES' / 'VL06F'
DIRECTORIO_RECO = CARPETA / 'REPORTES' / 'RECO'
DIRECTORIO_CLASIFICADOS = CARPETA / 'REPORTES' / 'CLASIFICADOS'


def normalizar_documento(valor):

    if pd.isna(valor):
        return ''

    texto = str(valor).strip()

    if texto.endswith('.0'):
        texto = texto[:-2]

    return texto


def obtener_archivos_excel():

    archivos = []
    rutas_vistas = set()

    for directorio in DIRECTORIOS_EXPORTACION:

        if not directorio.is_dir():
            continue

        try:
            candidatos = directorio.glob('EXPORT_*')
        except OSError:
            continue

        for ruta in candidatos:

            try:
                if (
                    ruta.is_file()
                    and ruta.suffix.lower() in EXTENSIONES_EXCEL
                    and not ruta.name.startswith('~$')
                ):
                    clave = str(ruta.resolve()).casefold()

                    if clave not in rutas_vistas:
                        rutas_vistas.add(clave)
                        archivos.append(ruta)

            except OSError:
                continue

    return archivos


def descripcion_directorios_exportacion():

    return ' | '.join(
        str(ruta)
        for ruta in DIRECTORIOS_EXPORTACION
    )


def tomar_snapshot_excel():

    snapshot = {}

    for ruta in obtener_archivos_excel():

        try:
            stat = ruta.stat()

            snapshot[str(ruta.resolve())] = (
                stat.st_mtime_ns,
                stat.st_size
            )

        except OSError:
            pass

    return snapshot


def detectar_exportacion(snapshot, tipo, timeout=90):

    columnas_esperadas = (
        COLUMNAS_VL06F
        if tipo == 'VL06F'
        else COLUMNAS_RECO
    )

    estados = {}
    conteos_estables = {}
    validaciones = {}

    limite = time.monotonic() + timeout
    ultimo_error = None

    while time.monotonic() < limite:

        candidatos = []

        for ruta in obtener_archivos_excel():

            try:
                clave = str(ruta.resolve())
                stat = ruta.stat()

                estado_actual = (
                    stat.st_mtime_ns,
                    stat.st_size
                )

                if snapshot.get(clave) == estado_actual:
                    continue

                if stat.st_size == 0:
                    continue

                estado_anterior = estados.get(clave)

                if estado_anterior == estado_actual:

                    conteos_estables[clave] = (
                        conteos_estables.get(clave, 1) + 1
                    )

                else:

                    estados[clave] = estado_actual
                    conteos_estables[clave] = 1

                veces_estable = conteos_estables.get(clave, 0)

                if veces_estable < 2:
                    continue

                candidatos.append((
                    stat.st_mtime_ns,
                    ruta
                ))

            except OSError:
                continue

        candidatos.sort(
            key=lambda elemento: elemento[0],
            reverse=True
        )

        for marca_tiempo, ruta in candidatos:

            try:
                clave = str(ruta.resolve())
                stat = ruta.stat()
                estado = (stat.st_mtime_ns, stat.st_size)
                clave_validacion = (clave, estado)

                coincide = validaciones.get(clave_validacion)

                if coincide is None:
                    encabezados = set(
                        pd.read_excel(
                            ruta,
                            nrows=0
                        ).columns.astype(str).str.strip()
                    )
                    coincide = columnas_esperadas.issubset(encabezados)
                    validaciones[clave_validacion] = coincide

                if coincide:
                    return ruta

            except Exception as error:
                ultimo_error = error

        time.sleep(1)

    detalle = (
        f' Último error de lectura: {ultimo_error}'
        if ultimo_error
        else ''
    )

    raise FileNotFoundError(
        f'No se pudo detectar la exportación {tipo}. Se revisaron estas '
        f'carpetas: {descripcion_directorios_exportacion()}. '
        f'Se buscaron archivos nuevos o modificados con nombre EXPORT_* '
        f'y extensión Excel, validando los encabezados esperados.{detalle}'
    )


def guardar_exportacion(ruta_origen, tipo, intentos=15):

    ruta_origen = Path(ruta_origen)

    if tipo == 'VL06F':
        directorio_destino = DIRECTORIO_VL06F
        columnas_esperadas = COLUMNAS_VL06F

    elif tipo == 'RECO':
        directorio_destino = DIRECTORIO_RECO
        columnas_esperadas = COLUMNAS_RECO

    else:
        raise ValueError(f'Tipo de exportación no reconocido: {tipo}')

    directorio_destino.mkdir(
        parents=True,
        exist_ok=True
    )

    if not ruta_origen.is_file():
        raise FileNotFoundError(
            f'No existe el archivo original de {tipo}: {ruta_origen}'
        )

    print(f'Preparando copia de seguridad de {tipo}...')
    print(f'Archivo original: {ruta_origen}')

    ultimo_estado = None
    conteo_estable = 0
    archivo_guardado = None
    ultimo_error = None

    for intento in range(1, intentos + 1):

        ruta_destino = None

        try:

            if not ruta_origen.exists():
                raise FileNotFoundError(
                    f'El archivo original dejó de estar disponible: '
                    f'{ruta_origen}'
                )

            stat = ruta_origen.stat()

            estado_actual = (
                stat.st_size,
                stat.st_mtime_ns
            )

            if stat.st_size == 0:
                raise RuntimeError(
                    'El archivo de SAP todavía está vacío.'
                )

            if estado_actual == ultimo_estado:
                conteo_estable += 1
            else:
                ultimo_estado = estado_actual
                conteo_estable = 1

            if conteo_estable < 3:
                print(
                    f'Esperando estabilidad del archivo {tipo} '
                    f'({conteo_estable}/3)...'
                )
                time.sleep(1)
                continue

            marca_tiempo = datetime.now().strftime(
                '%H-%M-%S_%d-%m-%Y'
            )

            nombre_destino = (
                f'{tipo}_{marca_tiempo}{ruta_origen.suffix.lower()}'
            )

            ruta_destino = directorio_destino / nombre_destino

            if ruta_destino.exists():
                marca_tiempo = datetime.now().strftime(
                    '%H-%M-%S_%d-%m-%Y_%f'
                )

                nombre_destino = (
                    f'{tipo}_{marca_tiempo}'
                    f'{ruta_origen.suffix.lower()}'
                )

                ruta_destino = directorio_destino / nombre_destino

            print(
                f'Copiando archivo {tipo} '
                f'({intento}/{intentos})...'
            )

            shutil.copy2(
                ruta_origen,
                ruta_destino
            )

            if not ruta_destino.is_file():
                raise IOError(
                    'No se encontró el archivo copiado.'
                )

            if ruta_destino.stat().st_size != ruta_origen.stat().st_size:
                raise IOError(
                    'El tamaño de la copia no coincide con el original.'
                )

            encabezados = set(
                pd.read_excel(
                    ruta_destino,
                    nrows=0
                ).columns.astype(str).str.strip()
            )

            if not columnas_esperadas.issubset(encabezados):
                raise ValueError(
                    f'La copia no contiene las columnas esperadas de {tipo}.'
                )

            archivo_guardado = ruta_destino
            break

        except Exception as error:

            ultimo_error = error

            if (
                ruta_destino is not None
                and ruta_destino.exists()
                and archivo_guardado is None
            ):
                try:
                    ruta_destino.unlink()
                except OSError:
                    pass

            print(
                f'Intento {intento}/{intentos} de guardado {tipo} '
                f'no completado: {error}'
            )

            time.sleep(2)

    if archivo_guardado is None:

        raise IOError(
            f'No se pudo guardar correctamente la exportación {tipo}. '
            f'Último error: {ultimo_error}'
        )

    print(f'{tipo} guardado correctamente.')
    print(f'Ubicación: {archivo_guardado}')

    return archivo_guardado


def crear_tabla_dinamica(ruta_archivo):

    import pythoncom
    import win32com.client

    pythoncom.CoInitialize()

    excel = None
    libro = None

    try:

        ruta_archivo = str(Path(ruta_archivo).resolve())

        excel = win32com.client.DispatchEx('Excel.Application')
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.ScreenUpdating = False
        excel.EnableEvents = False

        libro = excel.Workbooks.Open(
            ruta_archivo,
            UpdateLinks=0,
            ReadOnly=False
        )

        hoja_resumen = libro.Worksheets('Resumen')
        hoja_cuadro = libro.Worksheets('Cuadro General')

        ultima_fila = hoja_resumen.Cells(
            hoja_resumen.Rows.Count,
            1
        ).End(-4162).Row

        ultima_columna = hoja_resumen.Cells(
            1,
            hoja_resumen.Columns.Count
        ).End(-4159).Column

        if ultima_fila < 2:
            raise ValueError(
                'No existen registros en la pestaña Resumen para crear el Cuadro General.'
            )

        encabezados_resumen = hoja_resumen.Range(
            hoja_resumen.Cells(1, 1),
            hoja_resumen.Cells(1, ultima_columna)
        ).Value
        encabezados_resumen = [str(x).strip() for x in encabezados_resumen[0]]
        indices = {nombre: indice for indice, nombre in enumerate(encabezados_resumen)}

        columnas_requeridas = {
            'Centro',
            'Destinatario mcía.',
            'Peso pendiente TN',
            'Motivo'
        }
        faltantes = columnas_requeridas.difference(indices)
        if faltantes:
            raise ValueError(
                f'La pestaña Resumen no contiene las columnas necesarias: {sorted(faltantes)}'
            )

        datos_resumen = hoja_resumen.Range(
            hoja_resumen.Cells(2, 1),
            hoja_resumen.Cells(ultima_fila, ultima_columna)
        ).Value
        if not isinstance(datos_resumen, tuple):
            datos_resumen = ((datos_resumen,),)

        nombres_centros = {
            '1000': 'Piura',
            '1001': 'Paita',
            '1002': 'Chiclayo',
            '1003': 'Trujillo',
            '1004': 'Tarapoto',
            '1005': 'Pucallpa',
            '1006': 'Iquitos',
            '1007': 'Arequipa',
            '1008': 'Cusco',
            '1010': 'Huachipa',
            '1011': 'Fideería Lima',
            '1012': 'Copsa',
            '1013': 'Maquilas Perú',
            '1014': 'Gal e Ins',
            '1015': 'Mol Callao',
            '1016': 'Mol Faucet',
            '1019': 'Ransa',
            '1023': 'Molino Arequipa',
            '1024': 'Det y Jab',
            '1033': 'Det Intrdvco Lurín',
            '1036': 'Planta 1 Intrdvco',
            '1037': 'Intracloro',
            '1040': 'Cajamarquilla',
            '1051': 'Juliaca',
            '1052': 'Huánuco',
            '1053': 'Latam 1',
            '1054': 'Latam 400',
            '1057': 'Ransa AS',
            '1058': 'Multicategoría Lima',
            '1059': 'Cross Trujillo',
            '1060': 'Panetones',
            '1061': 'Lego 2',
            '1062': 'Latam Callao',
            '1506': 'APT Planta 1',
            '1602': 'Planta MB Ñaña',
            '1063': 'Alvarez Bohl',
        }

        def normalizar_codigo_centro(valor):
            if valor is None:
                return ''
            codigo = str(valor).strip()
            if codigo.lower() in ('nan', 'none', ''):
                return ''
            if codigo.endswith('.0'):
                codigo = codigo[:-2]
            return codigo

        filas_fuente = []
        orden_rutas = []
        rutas_registradas = set()
        rutas_resumen = set()

        for fila in datos_resumen:
            origen = normalizar_codigo_centro(fila[indices['Centro']])
            destino = normalizar_codigo_centro(fila[indices['Destinatario mcía.']])
            motivo = str(fila[indices['Motivo']] or '').strip()
            peso = fila[indices['Peso pendiente TN']]

            if not origen or not destino or not motivo:
                continue

            nombre_origen = nombres_centros.get(origen, origen)
            nombre_destino = nombres_centros.get(destino, destino)

            origen_normalizado = ' '.join(nombre_origen.casefold().split())
            destino_normalizado = ' '.join(nombre_destino.casefold().split())
            if origen.casefold() == destino.casefold() or origen_normalizado == destino_normalizado:
                continue

            try:
                peso_tn = float(str(peso).replace(',', '.'))
            except (TypeError, ValueError):
                peso_tn = 0.0

            ruta = f'{nombre_origen} → {nombre_destino}'
            clave_ruta = (origen, destino)
            if clave_ruta in rutas_resumen:
                raise ValueError(
                    f'Resumen contiene más de una fila para la ruta {ruta}. '
                    'No se puede garantizar una única clasificación por ruta.'
                )
            rutas_resumen.add(clave_ruta)

            if ruta not in rutas_registradas:
                rutas_registradas.add(ruta)
                orden_rutas.append(ruta)

            filas_fuente.append((ruta, motivo, peso_tn))

        if not filas_fuente:
            raise ValueError(
                'No existen rutas válidas en Resumen para crear el Cuadro General.'
            )

        hoja_cuadro.Cells.Clear()
        hoja_cuadro.Range('A1').Value = 'CUADRO GENERAL DE ENTREGAS PENDIENTES'
        hoja_cuadro.Range('A1').Font.Bold = True
        hoja_cuadro.Range('A1').Font.Size = 16
        hoja_cuadro.Range('A2').Value = (
            'Toneladas por ruta y motivo. Fuente: pestaña Resumen; pesos expresados a dos decimales.'
        )

        try:
            hoja_fuente = libro.Worksheets('Fuente Cuadro')
            hoja_fuente.Delete()
        except Exception:
            pass

        hoja_fuente = libro.Worksheets.Add(
            After=libro.Worksheets(libro.Worksheets.Count)
        )
        hoja_fuente.Name = 'Fuente Cuadro'

        encabezados_fuente = ('Centro → Destino', 'Motivo', 'Peso TN')
        hoja_fuente.Range('A1:C1').Value = (encabezados_fuente,)
        hoja_fuente.Range(
            hoja_fuente.Cells(2, 1),
            hoja_fuente.Cells(len(filas_fuente) + 1, 3)
        ).Value = tuple(filas_fuente)

        rango_fuente = hoja_fuente.Range(
            hoja_fuente.Cells(1, 1),
            hoja_fuente.Cells(len(filas_fuente) + 1, 3)
        )
        tabla_fuente = hoja_fuente.ListObjects.Add(1, rango_fuente, None, 1)
        tabla_fuente.Name = 'TablaCuadroGeneral'
        hoja_fuente.Visible = 2

        cache = libro.PivotCaches().Create(
            SourceType=1,
            SourceData='TablaCuadroGeneral',
            Version=6
        )
        cache.RefreshOnFileOpen = True

        tabla_dinamica = cache.CreatePivotTable(
            TableDestination=hoja_cuadro.Range('A4'),
            TableName='TablaDinamicaGeneral'
        )
        tabla_dinamica.ManualUpdate = True

        campo_ruta = tabla_dinamica.PivotFields('Centro → Destino')
        campo_ruta.Orientation = 1
        campo_ruta.Position = 1
        campo_ruta.Subtotals = (False,) * 12

        campo_motivo = tabla_dinamica.PivotFields('Motivo')
        campo_motivo.Orientation = 2
        campo_motivo.Position = 1

        tabla_dinamica.AddDataField(
            tabla_dinamica.PivotFields('Peso TN'),
            'Total TN',
            -4157
        )
        tabla_dinamica.PreserveFormatting = True
        tabla_dinamica.RowAxisLayout(1)
        tabla_dinamica.RowGrand = True
        tabla_dinamica.ColumnGrand = True
        tabla_dinamica.DisplayErrorString = True
        tabla_dinamica.ErrorString = '-'
        tabla_dinamica.DisplayNullString = True
        tabla_dinamica.NullString = '-'
        tabla_dinamica.TableStyle2 = 'PivotStyleMedium9'

        try:
            campo_motivo.PivotItems('Falta de Unidad').Position = 1
            campo_motivo.PivotItems('No prioritario').Position = 2
            campo_motivo.PivotItems('Por consolidación').Position = 3
        except Exception:
            pass

        tabla_dinamica.ManualUpdate = False
        tabla_dinamica.RefreshTable()

        try:
            campo_ruta.AutoSort(-4135, 'Centro → Destino')
            for posicion, nombre_ruta in enumerate(orden_rutas, start=1):
                try:
                    campo_ruta.PivotItems(nombre_ruta).Position = posicion
                except Exception:
                    continue
        except Exception as error_orden:
            print(f'No se pudo aplicar completamente el orden de Resumen: {error_orden}')

        tabla_dinamica.RefreshTable()
        tabla_dinamica.PreserveFormatting = True

        hoja_cuadro.Columns.AutoFit()
        hoja_cuadro.Columns('A:A').ColumnWidth = 22
        hoja_cuadro.Rows(1).RowHeight = 27

        libro.Save()

        print('Cuadro General creado correctamente desde la pestaña Resumen.')
        print(f'Registros agrupados recibidos desde Resumen: {len(datos_resumen)}')
        print(f'Rutas válidas incluidas en la tabla dinámica: {len(filas_fuente)}')
        print('La fuente usa Peso pendiente TN, ya redondeado a dos decimales en Resumen.')
        print('Las rutas con origen y destino iguales se excluyen del Cuadro General.')
        print('El orden de las rutas conserva la primera aparición en Resumen.')

    except Exception as error:

        raise RuntimeError(
            f'No se pudo crear el cuadro general de Excel: {error}'
        ) from error

    finally:

        if libro is not None:
            try:
                libro.Close(SaveChanges=True)
            except Exception:
                pass

        if excel is not None:
            try:
                excel.ScreenUpdating = True
                excel.EnableEvents = True
                excel.Quit()
            except Exception:
                pass

        pythoncom.CoUninitialize()


def aplicar_formato_dos_decimales_pivot(ruta_archivo, nombre_campo='Total TN'):

    ruta_archivo = Path(ruta_archivo)
    temporal = None
    encontrados = 0
    patron = re.compile(
        r'(<dataField\b)([^>]*?)(/?>)',
        re.IGNORECASE
    )

    try:
        with zipfile.ZipFile(ruta_archivo, 'r') as original:
            with tempfile.NamedTemporaryFile(
                prefix='ttnn_formato_',
                suffix=ruta_archivo.suffix,
                dir=str(ruta_archivo.parent),
                delete=False
            ) as archivo_temporal:
                temporal = Path(archivo_temporal.name)

            with zipfile.ZipFile(temporal, 'w', zipfile.ZIP_DEFLATED) as nuevo:
                for elemento in original.infolist():
                    contenido = original.read(elemento.filename)

                    if (
                        elemento.filename.startswith('xl/pivotTables/pivotTable')
                        and elemento.filename.endswith('.xml')
                    ):
                        texto_xml = contenido.decode('utf-8')

                        def actualizar_campo(coincidencia):
                            nonlocal encontrados
                            apertura, atributos, cierre = coincidencia.groups()

                            nombre = re.search(
                                r'\bname=["\']([^"\']*)["\']',
                                atributos,
                                re.IGNORECASE
                            )

                            if not nombre or nombre.group(1) != nombre_campo:
                                return coincidencia.group(0)

                            atributos = re.sub(
                                r'\s+numFmtId=["\'][^"\']*["\']',
                                '',
                                atributos,
                                flags=re.IGNORECASE
                            ).rstrip()

                            encontrados += 1
                            return f'{apertura}{atributos} numFmtId="2"{cierre}'

                        texto_xml = patron.sub(actualizar_campo, texto_xml)

                        if texto_xml != contenido.decode('utf-8'):
                            import xml.etree.ElementTree as ET
                            ET.fromstring(texto_xml)
                            contenido = texto_xml.encode('utf-8')

                    nuevo.writestr(elemento, contenido)

        if encontrados == 0:
            raise ValueError(
                f'No se encontró el campo de valores "{nombre_campo}" en el XML de la tabla dinámica.'
            )

        os.replace(temporal, ruta_archivo)
        print('Formato numérico 0.00 aplicado al campo Total TN de la tabla dinámica.')

    except Exception:
        if temporal is not None and temporal.exists():
            try:
                temporal.unlink()
            except OSError:
                pass
        raise


def cargar_y_clasificar(ruta_vl06f, ruta_reco, callback_etapa=None):

    vl06f = pd.read_excel(
        ruta_vl06f,
        dtype=str
    )

    reco = pd.read_excel(
        ruta_reco,
        dtype=str
    )

    faltantes_vl = COLUMNAS_VL06F.difference(vl06f.columns)
    faltantes_reco = COLUMNAS_RECO.difference(reco.columns)

    if faltantes_vl:
        raise ValueError(
            f'Faltan columnas en VL06F: {sorted(faltantes_vl)}'
        )

    if faltantes_reco:
        raise ValueError(
            f'Faltan columnas en RECO: {sorted(faltantes_reco)}'
        )

    vl06f['Documento compras'] = (
        vl06f['Documento compras'].apply(normalizar_documento)
    )

    vl06f['Centro'] = (
        vl06f['Centro'].fillna('').astype(str).str.strip()
    )

    vl06f['Destinatario mcía.'] = (
        vl06f['Destinatario mcía.']
        .fillna('')
        .astype(str)
        .str.strip()
    )

    peso = (
        vl06f['Peso total']
        .astype(str)
        .str.replace(',', '.', regex=False)
    )

    vl06f['Peso total'] = pd.to_numeric(
        peso,
        errors='coerce'
    ).fillna(0)

    vl06f['_PesoTN'] = vl06f['Peso total'] / 1000

    reco['Pedido'] = (
        reco['Pedido'].apply(normalizar_documento)
    )

    reco = reco[
        reco['Pedido'].ne('')
        & ~reco['Pedido'].str.contains(
            r'^Detalle Ruta',
            case=False,
            na=False
        )
    ]

    pedidos_reco = set(
        reco['Pedido'].unique()
    )

    vl06f['Motivo'] = ''

    filas_resumen = []

    grupos = vl06f.groupby(
        ['Centro', 'Destinatario mcía.'],
        dropna=False,
        sort=False
    )

    for (origen, destino), grupo in grupos:

        peso_total = grupo['_PesoTN'].sum()

        peso_por_pedido = grupo.groupby(
            'Documento compras',
            dropna=False
        )['_PesoTN'].sum()

        pedidos_contemplados = peso_por_pedido[
            peso_por_pedido.index.isin(pedidos_reco)
        ]

        peso_contemplado = pedidos_contemplados.sum()

        cobertura = (
            peso_contemplado / peso_total
            if peso_total > 0
            else 0
        )

        # Regla especial para rutas que involucren Latam 1, Latam 400 o Huachipa.
        centros_regla_especial = {'1053', '1054', '1010'}
        ruta_especial = (
            str(origen).strip() in centros_regla_especial
            or str(destino).strip() in centros_regla_especial
        )

        # Para rutas especiales, el 95% se calcula por cobertura de peso RECO.
        # La condición exige además más de 6 TN contempladas en RECO.
        if (
            ruta_especial
            and cobertura >= 0.95
            and peso_contemplado > 6
        ):

            motivo = 'Falta de Unidad'

        elif peso_total < PESO_MINIMO_TN:

            motivo = 'Por consolidación'

        elif peso_contemplado > PESO_MINIMO_TN:

            motivo = 'Falta de Unidad'

        else:

            motivo = 'No prioritario'

        vl06f.loc[grupo.index, 'Motivo'] = motivo

        filas_resumen.append({
            'Centro': origen,
            'Destinatario mcía.': destino,
            'Peso pendiente TN': round(peso_total, 2),
            'Peso contemplado RECO TN': round(
                peso_contemplado,
                2
            ),
            'Cobertura RECO (%)': round(
                cobertura * 100,
                2
            ),
            'Motivo': motivo
        })

    vl06f.drop(
        columns=['_PesoTN'],
        inplace=True
    )

    columnas = [
        columna
        for columna in vl06f.columns
        if columna != 'Motivo'
    ]

    vl06f = vl06f[
        columnas + ['Motivo']
    ]

    resumen = pd.DataFrame(filas_resumen)

    marca_tiempo = datetime.now().strftime(
        '%Y%m%d_%H%M%S'
    )

    DIRECTORIO_CLASIFICADOS.mkdir(
        parents=True,
        exist_ok=True
    )

    ruta_salida = DIRECTORIO_CLASIFICADOS / (
        f'Reporte_Entregas_Clasificado_{marca_tiempo}.xlsx'
    )

    if callback_etapa is not None:
        callback_etapa(4)

    with pd.ExcelWriter(
        ruta_salida,
        engine='openpyxl'
    ) as writer:

        vl06f.to_excel(
            writer,
            sheet_name='VL06F Clasificado',
            index=False
        )

        resumen.to_excel(
            writer,
            sheet_name='Resumen',
            index=False
        )

        pd.DataFrame().to_excel(
            writer,
            sheet_name='Cuadro General',
            index=False
        )

    # Aplicar formato de máximo dos decimales a las columnas numéricas del reporte.
    from openpyxl import load_workbook

    libro_formato = load_workbook(ruta_salida)
    formatos_por_hoja = {
        'VL06F Clasificado': {'Peso total'},
        'Resumen': {
            'Peso pendiente TN',
            'Peso contemplado RECO TN',
            'Cobertura RECO (%)'
        }
    }

    for nombre_hoja, encabezados_numericos in formatos_por_hoja.items():
        hoja_formato = libro_formato[nombre_hoja]
        columnas_numericas = {
            celda.column
            for celda in hoja_formato[1]
            if str(celda.value).strip() in encabezados_numericos
        }

        for numero_fila in range(2, hoja_formato.max_row + 1):
            for numero_columna in columnas_numericas:
                hoja_formato.cell(
                    row=numero_fila,
                    column=numero_columna
                ).number_format = '#,##0.00;[Red]-#,##0.00;-'

    libro_formato.save(ruta_salida)
    libro_formato.close()

    print('Creando tabla dinámica de Excel...')
    crear_tabla_dinamica(ruta_salida)

    print('Construyendo Dashboard Ejecutivo y análisis operativos...')
    crear_dashboard_ejecutivo(ruta_salida)

    print('Aplicando formato de dos decimales a la tabla dinámica...')
    aplicar_formato_dos_decimales_pivot(ruta_salida)

    if not ruta_salida.is_file() or ruta_salida.stat().st_size == 0:
        raise IOError('El reporte final no se generó correctamente.')

    return (
        ruta_salida,
        len(vl06f),
        len(reco),
        len(resumen)
    )


def crear_dashboard_ejecutivo(ruta_archivo):
    from openpyxl import load_workbook
    from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.table import Table, TableStyleInfo
    from openpyxl.formatting.rule import DataBarRule

    nombres_centros = {
        '1000': 'Piura', '1001': 'Paita', '1002': 'Chiclayo',
        '1003': 'Trujillo', '1004': 'Tarapoto', '1005': 'Pucallpa',
        '1006': 'Iquitos', '1007': 'Arequipa', '1008': 'Cusco',
        '1010': 'Huachipa', '1011': 'Fideería Lima', '1012': 'Copsa',
        '1013': 'Maquilas Perú', '1014': 'Gal e Ins', '1015': 'Mol Callao',
        '1016': 'Mol Faucet', '1019': 'Ransa', '1023': 'Molino Arequipa',
        '1024': 'Det y Jab', '1033': 'Det Intrdvco Lurín',
        '1036': 'Planta 1 Intrdvco', '1037': 'Intracloro',
        '1040': 'Cajamarquilla', '1051': 'Juliaca', '1052': 'Huánuco',
        '1053': 'Latam 1', '1054': 'Latam 400', '1057': 'Ransa AS',
        '1058': 'Multicategoría Lima', '1059': 'Cross Trujillo',
        '1060': 'Panetones', '1061': 'Lego 2', '1062': 'Latam Callao',
        '1506': 'APT Planta 1', '1602': 'Planta MB Ñaña',
        '1063': 'Alvarez Bohl'
    }
    motivos_orden = ['Falta de Unidad', 'Por consolidación', 'No prioritario']
    azul = '17365D'
    azul_claro = 'D9EAF7'
    gris = 'E7E6E6'
    blanco = 'FFFFFF'
    verde = '70AD47'
    naranja = 'ED7D31'
    rojo = 'C00000'
    borde = Side(style='thin', color='D9E1F2')

    df = pd.read_excel(ruta_archivo, sheet_name='VL06F Clasificado', dtype=str)
    requeridas = {'Entrega', 'Documento compras', 'Peso total', 'Centro', 'Destinatario mcía.', 'Motivo'}
    faltantes = requeridas.difference(df.columns)
    if faltantes:
        raise ValueError(f'No se puede crear el Dashboard. Faltan columnas: {sorted(faltantes)}')

    filas_leidas = len(df)
    for columna in ['Entrega', 'Documento compras', 'Centro', 'Destinatario mcía.', 'Motivo']:
        df[columna] = df[columna].fillna('').astype(str).str.strip()
    df = df[
        df['Entrega'].ne('')
        & df['Centro'].ne('')
        & df['Destinatario mcía.'].ne('')
    ].copy()
    filas_excluidas = filas_leidas - len(df)
    if df.empty:
        raise ValueError('No hay registros válidos para construir los indicadores TTNN.')

    df['Peso total'] = pd.to_numeric(
        df['Peso total'].astype(str).str.replace(',', '.', regex=False),
        errors='coerce'
    ).fillna(0)
    df['Peso TN'] = df['Peso total'] / 1000
    df['Centro nombre'] = df['Centro'].map(nombres_centros).fillna(df['Centro'])
    df['Destino nombre'] = df['Destinatario mcía.'].map(nombres_centros).fillna(df['Destinatario mcía.'])
    df['Ruta'] = df['Centro nombre'] + ' → ' + df['Destino nombre']

    total_tn = float(df['Peso TN'].sum())
    total_entregas = int(df.loc[df['Entrega'].ne(''), 'Entrega'].nunique())
    total_documentos = int(df.loc[df['Documento compras'].ne(''), 'Documento compras'].nunique())
    total_lineas = int(len(df))

    resumen_motivo = []
    for motivo in motivos_orden:
        parte = df[df['Motivo'].str.casefold() == motivo.casefold()]
        peso = float(parte['Peso TN'].sum())
        entregas = int(parte.loc[parte['Entrega'].ne(''), 'Entrega'].nunique())
        resumen_motivo.append({
            'Motivo': motivo,
            'Entregas': entregas,
            'Peso TN': peso,
            'Participación peso': peso / total_tn if total_tn else 0,
            'Líneas': int(len(parte))
        })

    def agrupar_por(columna_codigo, columna_nombre):
        agrupado = df.groupby([columna_codigo, columna_nombre], dropna=False, sort=False).agg(
            Entregas=('Entrega', lambda x: x[x.ne('')].nunique()),
            Documentos=('Documento compras', lambda x: x[x.ne('')].nunique()),
            Lineas=('Entrega', 'size'),
            **{'Peso total TN': ('Peso TN', 'sum')}
        ).reset_index()
        for motivo in motivos_orden:
            pesos = df[df['Motivo'].str.casefold() == motivo.casefold()].groupby(columna_codigo)['Peso TN'].sum()
            agrupado[f'{motivo} TN'] = agrupado[columna_codigo].map(pesos).fillna(0)
        return agrupado.sort_values('Peso total TN', ascending=False).reset_index(drop=True)

    por_centro = agrupar_por('Centro', 'Centro nombre')
    por_destino = agrupar_por('Destinatario mcía.', 'Destino nombre')

    rutas = df.groupby(['Centro', 'Destinatario mcía.', 'Ruta'], dropna=False, sort=False).agg(
        Entregas=('Entrega', lambda x: x[x.ne('')].nunique()),
        Documentos=('Documento compras', lambda x: x[x.ne('')].nunique()),
        Lineas=('Entrega', 'size'),
        **{'Peso total TN': ('Peso TN', 'sum')}
    ).reset_index()
    for motivo in motivos_orden:
        pesos = df[df['Motivo'].str.casefold() == motivo.casefold()].groupby(['Centro', 'Destinatario mcía.'])['Peso TN'].sum()
        rutas[f'{motivo} TN'] = [float(pesos.get((a, b), 0)) for a, b in zip(rutas['Centro'], rutas['Destinatario mcía.'])]
    rutas['Mismo origen/destino'] = rutas['Centro'].eq(rutas['Destinatario mcía.']).map({True: 'Sí', False: 'No'})
    rutas = rutas.sort_values(['Falta de Unidad TN', 'Peso total TN'], ascending=False).reset_index(drop=True)

    wb = load_workbook(ruta_archivo)
    for nombre in ['Dashboard Ejecutivo', 'Análisis por Centro', 'Análisis por Destino', 'Top Rutas Críticas']:
        if nombre in wb.sheetnames:
            del wb[nombre]

    ws = wb.create_sheet('Dashboard Ejecutivo', 0)
    ws.sheet_view.showGridLines = False
    ws.merge_cells('A1:L1')
    ws['A1'] = 'CONTROL TOWER | REPORTE TTNN'
    ws['A1'].font = Font(name='Aptos Display', size=20, bold=True, color=blanco)
    ws['A1'].fill = PatternFill('solid', fgColor=azul)
    ws['A1'].alignment = Alignment(vertical='center')
    ws.row_dimensions[1].height = 38
    ws.merge_cells('A2:L2')
    ws['A2'] = f"Resumen ejecutivo de entregas pendientes | Generado: {datetime.now():%d/%m/%Y %H:%M}"
    ws['A2'].font = Font(size=10, italic=True, color='666666')

    kpis = [
        ('A4:D4', 'A5:D6', 'ENTREGAS PENDIENTES', total_entregas, '0'),
        ('E4:H4', 'E5:H6', 'PESO PENDIENTE (TN)', total_tn, '#,##0.00'),
        ('I4:L4', 'I5:L6', 'DOCUMENTOS DE COMPRA', total_documentos, '0'),
    ]
    for rango_titulo, rango_valor, titulo, valor, formato in kpis:
        ws.merge_cells(rango_titulo)
        ws.merge_cells(rango_valor)
        c = ws[rango_titulo.split(':')[0]]
        c.value = titulo
        c.font = Font(bold=True, color=blanco, size=9)
        c.fill = PatternFill('solid', fgColor=azul)
        c.alignment = Alignment(horizontal='center', vertical='center')
        v = ws[rango_valor.split(':')[0]]
        v.value = valor
        v.number_format = formato
        v.font = Font(bold=True, color=azul, size=19)
        v.fill = PatternFill('solid', fgColor=azul_claro)
        v.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[4].height = 23
    ws.row_dimensions[5].height = 25
    ws.row_dimensions[6].height = 20

    ws.merge_cells('A8:E8')
    ws['A8'] = 'DISTRIBUCIÓN POR MOTIVO'
    ws['A8'].font = Font(bold=True, color=blanco)
    ws['A8'].fill = PatternFill('solid', fgColor=azul)
    headers = ['Motivo', 'Entregas', 'Peso TN', '% del peso', 'Líneas']
    for col, h in enumerate(headers, 1):
        cell = ws.cell(9, col, h)
        cell.font = Font(bold=True, color=blanco)
        cell.fill = PatternFill('solid', fgColor='4472C4')
        cell.alignment = Alignment(horizontal='center', wrap_text=True)
    for fila, dato in enumerate(resumen_motivo, 10):
        valores = [dato['Motivo'], dato['Entregas'], dato['Peso TN'], dato['Participación peso'], dato['Líneas']]
        for col, valor in enumerate(valores, 1):
            celda = ws.cell(fila, col, valor)
            celda.border = Border(bottom=borde)
            if col == 3: celda.number_format = '#,##0.00'
            if col == 4: celda.number_format = '0.00%'

    ws.merge_cells('H8:L8')
    ws['H8'] = 'LECTURA OPERATIVA'
    ws['H8'].font = Font(bold=True, color=blanco)
    ws['H8'].fill = PatternFill('solid', fgColor=azul)
    falta = next(x for x in resumen_motivo if x['Motivo'] == 'Falta de Unidad')
    consolidacion = next(x for x in resumen_motivo if x['Motivo'] == 'Por consolidación')
    no_prioritario = next(x for x in resumen_motivo if x['Motivo'] == 'No prioritario')
    mayor_centro = por_centro.iloc[0] if len(por_centro) else None
    mayor_destino = por_destino.iloc[0] if len(por_destino) else None
    mayor_ruta = rutas.iloc[0] if len(rutas) else None
    observaciones = [
        f"{falta['Participación peso']:.1%} del peso está clasificado como Falta de Unidad.",
        f"{consolidacion['Peso TN']:,.2f} TN requieren consolidación.",
        f"{no_prioritario['Peso TN']:,.2f} TN corresponden a No prioritario.",
        f"Centro con mayor peso: {mayor_centro['Centro nombre']} ({mayor_centro['Peso total TN']:,.2f} TN)." if mayor_centro is not None else 'Sin datos de centros.',
        f"Destino con mayor peso: {mayor_destino['Destino nombre']} ({mayor_destino['Peso total TN']:,.2f} TN)." if mayor_destino is not None else 'Sin datos de destinos.',
        f"Ruta con mayor Falta de Unidad: {mayor_ruta['Ruta']} ({mayor_ruta['Falta de Unidad TN']:,.2f} TN)." if mayor_ruta is not None else 'Sin datos de rutas.'
    ]
    for i, texto in enumerate(observaciones, 9):
        ws.merge_cells(start_row=i, start_column=8, end_row=i, end_column=12)
        c = ws.cell(i, 8, '• ' + texto)
        c.alignment = Alignment(wrap_text=True, vertical='center')
        c.border = Border(bottom=borde)
        ws.row_dimensions[i].height = 29

    ws.merge_cells('A16:L16')
    ws['A16'] = f'Base: {total_lineas:,} líneas válidas VL06F | {total_entregas:,} entregas distintas | {total_documentos:,} documentos de compra | {filas_excluidas:,} filas sin identificadores excluidas.'
    ws['A16'].font = Font(italic=True, color='666666', size=9)
    ws.merge_cells('A17:L17')
    ws['A17'] = 'KPIs calculados desde líneas válidas, excluyendo filas de total general sin Entrega/Centro/Destino. Incluye rutas origen=destino; el Cuadro General las excluye.'
    ws['A17'].font = Font(italic=True, color='666666', size=9)
    for col in range(1, 13):
        ws.column_dimensions[get_column_letter(col)].width = 15
    ws.column_dimensions['A'].width = 24
    ws.freeze_panes = 'A9'
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.page_setup.orientation = 'landscape'
    ws.print_area = 'A1:L17'

    def escribir_tabla(nombre, dataframe, titulo, nota):
        sh = wb.create_sheet(nombre)
        sh.sheet_view.showGridLines = False
        cantidad_columnas = max(1, len(dataframe.columns))
        sh.merge_cells(start_row=1, start_column=1, end_row=1, end_column=cantidad_columnas)
        sh.cell(1, 1, titulo)
        sh.cell(1, 1).font = Font(size=16, bold=True, color=blanco)
        sh.cell(1, 1).fill = PatternFill('solid', fgColor=azul)
        sh.row_dimensions[1].height = 30
        sh.merge_cells(start_row=2, start_column=1, end_row=2, end_column=cantidad_columnas)
        sh.cell(2, 1, nota)
        sh.cell(2, 1).font = Font(italic=True, color='666666', size=9)
        for col, encabezado in enumerate(dataframe.columns, 1):
            c = sh.cell(4, col, str(encabezado))
            c.font = Font(bold=True, color=blanco)
            c.fill = PatternFill('solid', fgColor='4472C4')
            c.alignment = Alignment(horizontal='center', wrap_text=True)
        for r, fila in enumerate(dataframe.itertuples(index=False, name=None), 5):
            for col, valor in enumerate(fila, 1):
                if hasattr(valor, 'item'):
                    valor = valor.item()
                c = sh.cell(r, col, valor)
                c.border = Border(bottom=borde)
                if isinstance(valor, (int, float)) and not isinstance(valor, bool):
                    c.number_format = '#,##0.00;[Red]-#,##0.00;-'
        if len(dataframe):
            ref = f'A4:{get_column_letter(cantidad_columnas)}{4 + len(dataframe)}'
            nombre_base = unicodedata.normalize('NFKD', nombre)
            nombre_base = ''.join(
                caracter for caracter in nombre_base
                if not unicodedata.combining(caracter)
            )
            nombre_base = re.sub(r'[^A-Za-z0-9_]', '', nombre_base)
            nombre_tabla = ('T' + nombre_base)[:240]
            if not nombre_tabla or not nombre_tabla[0].isalpha():
                nombre_tabla = 'TReporte' + nombre_tabla
            tabla = Table(displayName=nombre_tabla, ref=ref)
            tabla.tableStyleInfo = TableStyleInfo(name='TableStyleMedium2', showRowStripes=True, showColumnStripes=False)
            sh.add_table(tabla)
        for col, encabezado in enumerate(dataframe.columns, 1):
            valores = [len(str(encabezado))]
            valores.extend(len(str(x)) for x in dataframe.iloc[:150, col - 1].tolist())
            sh.column_dimensions[get_column_letter(col)].width = min(max(max(valores, default=12) + 2, 13), 34)
        sh.freeze_panes = 'A5'
        sh.sheet_properties.pageSetUpPr.fitToPage = True
        sh.page_setup.fitToWidth = 1
        sh.page_setup.orientation = 'landscape'
        return sh

    columnas_agrupacion = ['Centro', 'Centro nombre', 'Entregas', 'Documentos', 'Lineas', 'Peso total TN'] + [f'{m} TN' for m in motivos_orden]
    escribir_tabla(
        'Análisis por Centro', por_centro[columnas_agrupacion],
        'ANÁLISIS DE ENTREGAS POR CENTRO',
        'Incluye todas las líneas y rutas, incluso cuando el origen y destino son iguales.'
    )
    columnas_destino = ['Destinatario mcía.', 'Destino nombre', 'Entregas', 'Documentos', 'Lineas', 'Peso total TN'] + [f'{m} TN' for m in motivos_orden]
    escribir_tabla(
        'Análisis por Destino', por_destino[columnas_destino],
        'ANÁLISIS DE ENTREGAS POR DESTINO',
        'Ranking de destinos por peso pendiente; los motivos se expresan en toneladas.'
    )
    rutas_top = rutas[['Ruta', 'Centro', 'Destinatario mcía.', 'Entregas', 'Documentos', 'Lineas', 'Peso total TN'] + [f'{m} TN' for m in motivos_orden] + ['Mismo origen/destino']].copy()
    escribir_tabla(
        'Top Rutas Críticas', rutas_top,
        'RUTAS CRÍTICAS Y DEMANDA DE TRANSPORTE',
        'Ordenado por toneladas Falta de Unidad y luego por peso total. Las rutas iguales se identifican, no se eliminan.'
    )

    wb.save(ruta_archivo)
    wb.close()
    print('Dashboard Ejecutivo sin gráficos, Análisis por Centro, Análisis por Destino y Top Rutas Críticas generados.')


PASOS = {

    'VL06F': [
        'Conectando con SAP GUI',
        'Obteniendo conexión SAP',
        'Creando una nueva sesión',
        'Leyendo sesiones existentes',
        'Solicitando una sesión SAP nueva',
        'Nueva sesión identificada',
        'Abriendo VL06F',
        'Abriendo catálogo de variantes',
        'Buscando variante',
        'Ejecutando variante',
        'Abriendo Vista de posición',
        'Abriendo configuración de layout',
        'Aplicando filtro /NACIONAL',
        'Layout correcto encontrado',
        'Preparando exportación a Excel',
        'Seleccionando formato Excel',
        'Preparando confirmación y vigilancia del permiso',
        'Vigilancia iniciada',
        'Permiso de exportación concedido',
        'Exportación procesada por SAP'
    ],

    'RECO': [
        'Conectando con SAP GUI',
        'Abriendo la transacción ZP2MR016',
        'Abriendo el selector de variantes',
        'Ingresando fecha de ejecución',
        'Ejecutando la consulta RECO',
        'Iniciando exportación a Excel',
        'Seleccionando formato Excel',
        'Preparando confirmación y vigilancia del permiso',
        'Vigilancia iniciada',
        'Autorización confirmada',
        'Permiso concedido',
        'Exportación RECO completada'
    ],

    'CLASIFICACION': [
        'Archivo VL06F identificado',
        'Archivo RECO identificado',
        'Cruce de pedidos completado',
        'Motivos asignados',
        'Reporte final generado'
    ]
}


class CapturadorSalida:

    def __init__(self, callback):
        self.callback = callback
        self.buffer = ''

    def write(self, contenido):

        self.buffer += contenido

        while '\n' in self.buffer:

            linea, self.buffer = self.buffer.split('\n', 1)
            self.callback(linea.rstrip('\r'))

        return len(contenido)

    def flush(self):

        if self.buffer:
            self.callback(self.buffer.rstrip('\r'))
            self.buffer = ''


class GeneradorReporteEntregasPendientes:

    def __init__(self, root):

        self.root = root
        self.root.title('TMS | REPORTE TTNN')
        self.configurar_ventana()
        self.root.configure(bg='#101820')

        self.eventos = queue.Queue()

        self.ejecutando = False
        self.modo_actual = None

        self.pasos_completados = set()
        self.total_pasos = 1

        self.inicio_ejecucion = None
        self.tiempo_final = 0.0
        self.etapas_ui = []

        self.getobject_original = None
        self.sap_gui_compartido = None
        self.sesion_compartida = None

        self.reporte_actual = None
        self.ruta_manual_reco = None
        self.ruta_manual_vl06f = None

        self.crear_interfaz()

        self.cargar_ultimo_reporte()

        self.actualizar_indicador(
            0,
            'En espera de ejecución'
        )

        self.root.after(
            100,
            self.procesar_eventos
        )

    def configurar_ventana(self):

        self.fuentes = {}
        self.job_ajuste = None
        self.columnas_etapas = None
        self.modo_estrecho = None
        self.salida_oculta = False

        ancho_pantalla = self.root.winfo_screenwidth()
        alto_pantalla = self.root.winfo_screenheight()

        ancho = min(int(ancho_pantalla * 0.86), 1400)
        alto = min(int(alto_pantalla * 0.86), 920)

        ancho = max(640, min(ancho, ancho_pantalla))
        alto = max(480, min(alto, alto_pantalla - 40))

        x = max(0, (ancho_pantalla - ancho) // 2)
        y = max(0, (alto_pantalla - alto) // 2 - 20)

        self.root.geometry(f'{ancho}x{alto}+{x}+{y}')

        self.root.minsize(
            min(760, ancho),
            min(640, alto)
        )

        self.escala = self.calcular_escala(ancho, alto)

    def calcular_escala(self, ancho, alto):

        return max(
            0.8,
            min(
                1.6,
                min(
                    ancho / BASE_ANCHO,
                    alto / BASE_ALTO
                )
            )
        )

    def tam_fuente(self, base):

        return max(7, int(round(base * self.escala)))

    def fuente(self, tam, peso='normal', familia='Segoe UI'):

        clave = (familia, tam, peso)

        if clave not in self.fuentes:

            self.fuentes[clave] = tkfont.Font(
                root=self.root,
                family=familia,
                size=self.tam_fuente(tam),
                weight=peso
            )

        return self.fuentes[clave]

    def crear_etiqueta(
        self,
        padre,
        texto,
        tam,
        peso='normal',
        fg=None,
        bg=None,
        familia='Segoe UI',
        **extra
    ):

        return tk.Label(
            padre,
            text=texto,
            font=self.fuente(tam, peso, familia),
            fg=fg or self.color_texto,
            bg=bg or self.color_fondo,
            **extra
        )

    def al_redimensionar(self, evento):

        if evento.widget is not self.root:
            return

        if self.job_ajuste is not None:
            self.root.after_cancel(self.job_ajuste)

        self.job_ajuste = self.root.after(
            60,
            self.reajustar
        )

    def reajustar(self):

        self.job_ajuste = None

        ancho = self.root.winfo_width()
        alto = self.root.winfo_height()

        if ancho < 200 or alto < 200:
            return

        nueva = self.calcular_escala(ancho, alto)

        if abs(nueva - self.escala) >= 0.02:

            self.escala = nueva

            for (familia, tam, peso), fuente in self.fuentes.items():
                fuente.configure(size=self.tam_fuente(tam))

        ancho_panel = max(210, min(360, int(ancho * 0.235)))

        self.panel_avance.configure(width=ancho_panel)
        self.detalle_avance.configure(wraplength=ancho_panel - 36)
        self.tarjeta_tiempo.configure(width=int(150 * self.escala))

        self.reacomodar_etapas(4 if ancho >= 700 else 2)
        self.reacomodar_panel(ancho < 940)

        ocultar_salida = alto < 720

        if ocultar_salida != self.salida_oculta:

            self.salida_oculta = ocultar_salida

            if ocultar_salida:
                self.bloque_salida.pack_forget()
            else:
                self.bloque_salida.pack(
                    side='bottom',
                    fill='x',
                    before=self.detalle_avance
                )

    def reacomodar_etapas(self, columnas):

        if columnas == self.columnas_etapas:
            return

        self.columnas_etapas = columnas

        for indice in range(4):

            self.flujo.columnconfigure(
                indice,
                weight=1 if indice < columnas else 0,
                uniform='etapa' if indice < columnas else ''
            )

        for indice, etapa in enumerate(self.etapas_ui):

            fila, columna = divmod(indice, columnas)

            etapa['frame'].grid(
                row=fila,
                column=columna,
                sticky='nsew',
                padx=(
                    0 if columna == 0 else 5,
                    0 if columna == columnas - 1 else 5
                ),
                pady=0 if columnas == 4 else 4
            )

    def reacomodar_panel(self, estrecho):

        if estrecho == self.modo_estrecho:
            return

        self.modo_estrecho = estrecho

        self.texto_ejecucion.pack_forget()
        self.acciones.pack_forget()

        self.boton_proceso.pack_configure(pady=8 if estrecho else 18)
        self.boton_abrir_reporte.pack_configure(pady=8 if estrecho else 18)
        self.tarjeta_tiempo.pack_configure(pady=4 if estrecho else 13)

        if estrecho:

            self.texto_ejecucion.pack(
                side='top',
                fill='x',
                padx=20,
                pady=(12, 2)
            )

            self.acciones.pack(
                side='top',
                fill='x',
                padx=12,
                pady=(0, 8)
            )

        else:

            self.texto_ejecucion.pack(
                side='left',
                fill='both',
                expand=True,
                padx=20,
                pady=17
            )

            self.acciones.pack(
                side='right',
                fill='y',
                padx=(0, 12)
            )

    def dibujar_indicador(self, evento=None):

        ancho = self.indicador.winfo_width()
        alto = self.indicador.winfo_height()
        lado = min(ancho, alto)

        if lado < 40:
            return

        grosor = max(8, int(lado * 0.075))
        margen = grosor // 2 + 4

        centro_x = ancho / 2
        centro_y = alto / 2
        radio = lado / 2 - margen

        caja = (
            centro_x - radio,
            centro_y - radio,
            centro_x + radio,
            centro_y + radio
        )

        for elemento in (self.anillo, self.arco):

            self.indicador.coords(elemento, *caja)

            self.indicador.itemconfigure(
                elemento,
                width=grosor
            )

        self.indicador.coords(
            self.texto_porcentaje,
            centro_x,
            centro_y
        )

        self.fuente_porcentaje.configure(
            size=-max(12, int(radio * 0.5))
        )

    def alternar_pantalla_completa(self, evento=None):

        try:

            actual = bool(
                self.root.attributes('-fullscreen')
            )

            self.root.attributes(
                '-fullscreen',
                not actual
            )

        except tk.TclError:
            pass

    def salir_pantalla_completa(self, evento=None):

        try:
            self.root.attributes('-fullscreen', False)
        except tk.TclError:
            pass

    def crear_interfaz(self):

        self.color_fondo = '#0B1220'
        self.color_panel = '#121E2E'
        self.color_panel_secundario = '#17263A'
        self.color_borde = '#263A52'
        self.color_texto = '#F3F7FC'
        self.color_secundario = '#91A4BA'
        self.color_acento = '#25C2A0'
        self.color_acento_hover = '#35D9B5'

        self.root.configure(bg=self.color_fondo)
        self.root.title('TMS | REPORTE TTNN')

        etq = self.crear_etiqueta

        # Pie fijo: se reserva primero para que siempre quede visible.
        pie = tk.Frame(
            self.root,
            bg=self.color_fondo
        )

        pie.pack(
            side='bottom',
            fill='x',
            padx=28,
            pady=(0, 10)
        )

        etq(
            pie,
            ETIQUETA_VERSION,
            8,
            'bold',
            fg='#7E93AB'
        ).pack(side='left')

        etq(
            pie,
            'TMS AUTOMATION  ·  EJECUCIÓN SECUENCIAL  ·  SAP GUI',
            8,
            fg='#60758D'
        ).pack(side='right')

        contenedor = tk.Frame(
            self.root,
            bg=self.color_fondo
        )

        contenedor.pack(
            fill='both',
            expand=True,
            padx=28,
            pady=(18, 6)
        )

        # Encabezado
        fila_superior = tk.Frame(
            contenedor,
            bg=self.color_fondo
        )

        fila_superior.pack(fill='x')

        titulo_frame = tk.Frame(
            fila_superior,
            bg=self.color_fondo
        )

        titulo_frame.pack(
            side='left',
            fill='x',
            expand=True
        )

        etq(
            titulo_frame,
            'CONTROL TOWER  /  AUTOMATIZACIÓN',
            9,
            'bold',
            fg=self.color_acento
        ).pack(anchor='w')

        etq(
            titulo_frame,
            'REPORTE TTNN',
            25,
            'bold'
        ).pack(anchor='w', pady=(5, 0))

        etq(
            titulo_frame,
            'Entregas pendientes · VL06F + RECO · Clasificación automática',
            10,
            fg=self.color_secundario
        ).pack(anchor='w', pady=(4, 0))

        insignia = tk.Frame(
            fila_superior,
            bg='#123D3B',
            highlightbackground='#1D665D',
            highlightthickness=1
        )

        insignia.pack(
            side='right',
            anchor='ne',
            padx=(15, 0),
            pady=8
        )

        etq(
            insignia,
            '●  SAP WORKFLOW',
            9,
            'bold',
            fg='#65E6C5',
            bg='#123D3B'
        ).pack(padx=14, pady=9)

        tk.Frame(
            contenedor,
            bg=self.color_borde,
            height=1
        ).pack(
            fill='x',
            pady=(18, 16)
        )

        # Panel de ejecución
        self.panel_ejecucion = tk.Frame(
            contenedor,
            bg=self.color_panel,
            highlightbackground=self.color_borde,
            highlightthickness=1
        )

        self.panel_ejecucion.pack(fill='x')

        self.texto_ejecucion = tk.Frame(
            self.panel_ejecucion,
            bg=self.color_panel
        )

        etq(
            self.texto_ejecucion,
            'EJECUCIÓN INTEGRAL',
            9,
            'bold',
            fg=self.color_acento,
            bg=self.color_panel
        ).pack(anchor='w')

        etq(
            self.texto_ejecucion,
            'Descargar, cruzar y clasificar',
            14,
            'bold',
            bg=self.color_panel
        ).pack(anchor='w', pady=(4, 2))

        self.descripcion_ejecucion = etq(
            self.texto_ejecucion,
            'El sistema ejecutará las cuatro etapas en orden, sin intervención entre ellas.',
            9,
            fg=self.color_secundario,
            bg=self.color_panel,
            justify='left'
        )

        self.descripcion_ejecucion.pack(anchor='w')

        self.texto_ejecucion.bind(
            '<Configure>',
            lambda evento: self.descripcion_ejecucion.configure(
                wraplength=max(140, evento.width - 8)
            )
        )

        self.acciones = tk.Frame(
            self.panel_ejecucion,
            bg=self.color_panel
        )

        self.boton_proceso = tk.Button(
            self.acciones,
            text='▶  EJECUTAR PROCESO',
            command=lambda: self.iniciar('AMBOS'),
            font=self.fuente(11, 'bold'),
            bg=self.color_acento,
            fg='#06251F',
            activebackground=self.color_acento_hover,
            activeforeground='#06251F',
            relief='flat',
            bd=0,
            cursor='hand2',
            padx=24,
            pady=16
        )

        self.boton_proceso.pack(
            side='right',
            padx=(8, 8),
            pady=18
        )

        self.boton_abrir_reporte = tk.Button(
            self.acciones,
            text='↗  ABRIR REPORTE FINAL',
            command=self.abrir_reporte_final,
            font=self.fuente(9, 'bold'),
            bg='#263A52',
            fg='#71849A',
            activebackground='#314B67',
            activeforeground='#FFFFFF',
            disabledforeground='#71849A',
            relief='flat',
            bd=0,
            cursor='arrow',
            padx=16,
            pady=16,
            state='disabled'
        )

        self.boton_abrir_reporte.pack(
            side='right',
            padx=8,
            pady=18
        )

        self.tarjeta_tiempo = tk.Frame(
            self.acciones,
            bg=self.color_panel_secundario,
            highlightbackground=self.color_borde,
            highlightthickness=1,
            width=int(150 * self.escala)
        )

        self.tarjeta_tiempo.pack(
            side='right',
            padx=8,
            pady=13,
            fill='y'
        )

        self.tarjeta_tiempo.pack_propagate(False)

        etq(
            self.tarjeta_tiempo,
            'TIEMPO TOTAL',
            8,
            'bold',
            fg=self.color_secundario,
            bg=self.color_panel_secundario
        ).pack(pady=(10, 1))

        self.texto_tiempo = etq(
            self.tarjeta_tiempo,
            '00:00:00',
            16,
            'bold',
            fg=self.color_acento,
            bg=self.color_panel_secundario,
            familia='Cascadia Code'
        )

        self.texto_tiempo.pack(pady=(1, 7))

        self.reacomodar_panel(False)

        self.boton_proceso.bind(
            '<Enter>',
            lambda evento: self.boton_proceso.configure(
                bg=self.color_acento_hover
            ) if self.boton_proceso['state'] == 'normal' else None
        )

        self.boton_proceso.bind(
            '<Leave>',
            lambda evento: self.boton_proceso.configure(
                bg=self.color_acento
            ) if self.boton_proceso['state'] == 'normal' else None
        )

        self.boton_abrir_reporte.bind(
            '<Enter>',
            lambda evento: self.boton_abrir_reporte.configure(
                bg='#228A75'
            ) if self.boton_abrir_reporte['state'] == 'normal' else None
        )

        self.boton_abrir_reporte.bind(
            '<Leave>',
            lambda evento: self.boton_abrir_reporte.configure(
                bg='#1B6657'
            ) if self.boton_abrir_reporte['state'] == 'normal' else None
        )

        # Carga manual de los descargables RECO y VL06F
        self.panel_manual = tk.Frame(
            contenedor,
            bg=self.color_panel,
            highlightbackground=self.color_borde,
            highlightthickness=1
        )
        self.panel_manual.pack(fill='x', pady=(12, 0))

        tk.Label(
            self.panel_manual, text='CARGA MANUAL DE DESCARGABLES',
            font=self.fuente(9, 'bold'), fg=self.color_acento,
            bg=self.color_panel
        ).pack(anchor='w', padx=18, pady=(12, 3))

        tk.Label(
            self.panel_manual,
            text='Selecciona los archivos RECO y VL06F para generar el reporte sin ingresar a SAP.',
            font=self.fuente(9), fg=self.color_secundario, bg=self.color_panel
        ).pack(anchor='w', padx=18, pady=(0, 8))

        fila_archivos = tk.Frame(self.panel_manual, bg=self.color_panel)
        fila_archivos.pack(fill='x', padx=18, pady=(0, 12))

        bloque_reco = tk.Frame(fila_archivos, bg=self.color_panel_secundario)
        bloque_reco.pack(side='left', fill='x', expand=True, padx=(0, 6))
        tk.Label(
            bloque_reco, text='ARCHIVO RECO', font=self.fuente(8, 'bold'),
            fg='#BDA7FF', bg=self.color_panel_secundario
        ).pack(anchor='w', padx=12, pady=(9, 2))
        self.texto_archivo_reco = tk.Label(
            bloque_reco, text='Ningún archivo seleccionado',
            font=self.fuente(8), fg=self.color_secundario,
            bg=self.color_panel_secundario, anchor='w'
        )
        self.texto_archivo_reco.pack(fill='x', padx=12, pady=(0, 6))
        self.boton_reco = tk.Button(
            bloque_reco, text='SELECCIONAR RECO', command=self.seleccionar_reco,
            font=self.fuente(8, 'bold'), bg='#263A52', fg=self.color_texto,
            activebackground='#34516F', activeforeground=self.color_texto,
            relief='flat', bd=0, cursor='hand2', padx=12, pady=7
        )
        self.boton_reco.pack(anchor='w', padx=12, pady=(0, 10))

        bloque_vl06f = tk.Frame(fila_archivos, bg=self.color_panel_secundario)
        bloque_vl06f.pack(side='left', fill='x', expand=True, padx=(6, 0))
        tk.Label(
            bloque_vl06f, text='ARCHIVO VL06F', font=self.fuente(8, 'bold'),
            fg='#78B7FF', bg=self.color_panel_secundario
        ).pack(anchor='w', padx=12, pady=(9, 2))
        self.texto_archivo_vl06f = tk.Label(
            bloque_vl06f, text='Ningún archivo seleccionado',
            font=self.fuente(8), fg=self.color_secundario,
            bg=self.color_panel_secundario, anchor='w'
        )
        self.texto_archivo_vl06f.pack(fill='x', padx=12, pady=(0, 6))
        self.boton_vl06f = tk.Button(
            bloque_vl06f, text='SELECCIONAR VL06F', command=self.seleccionar_vl06f,
            font=self.fuente(8, 'bold'), bg='#263A52', fg=self.color_texto,
            activebackground='#34516F', activeforeground=self.color_texto,
            relief='flat', bd=0, cursor='hand2', padx=12, pady=7
        )
        self.boton_vl06f.pack(anchor='w', padx=12, pady=(0, 10))

        self.boton_manual = tk.Button(
            fila_archivos, text='PROCESAR ARCHIVOS', command=self.iniciar_manual,
            font=self.fuente(9, 'bold'), bg='#405365', fg='#AAB8C6',
            activebackground=self.color_acento_hover, activeforeground='#06251F',
            relief='flat', bd=0, cursor='arrow', padx=18, pady=12, state='disabled'
        )
        self.boton_manual.pack(side='right', padx=(12, 0), pady=4)

        # Etapas del flujo (4 columnas; 2x2 en ventanas angostas)
        self.flujo = tk.Frame(
            contenedor,
            bg=self.color_fondo
        )

        self.flujo.pack(
            fill='x',
            pady=(16, 16)
        )

        etapas = [
            ('01', 'DESCARGA VL06F', 'Pendientes SAP', '#3B82F6'),
            ('02', 'DESCARGA RECO', 'Viajes planificados', '#A78BFA'),
            ('03', 'CLASIFICACIÓN', 'Cruce y motivos', '#F0B45B'),
            ('04', 'GENERACIÓN', 'Excel + tabla dinámica', '#25C2A0')
        ]

        for numero, titulo, detalle, color in etapas:

            tarjeta = tk.Frame(
                self.flujo,
                bg=self.color_panel,
                highlightbackground=self.color_borde,
                highlightthickness=1
            )

            etq(
                tarjeta,
                numero,
                9,
                'bold',
                fg=color,
                bg=self.color_panel
            ).pack(
                anchor='w',
                padx=12,
                pady=(9, 2)
            )

            etq(
                tarjeta,
                titulo,
                8,
                'bold',
                bg=self.color_panel
            ).pack(anchor='w', padx=12)

            etq(
                tarjeta,
                detalle,
                8,
                fg=self.color_secundario,
                bg=self.color_panel
            ).pack(
                anchor='w',
                padx=12,
                pady=(2, 5)
            )

            estado_etapa = etq(
                tarjeta,
                'PENDIENTE',
                7,
                'bold',
                fg='#71849A',
                bg=self.color_panel
            )

            estado_etapa.pack(
                anchor='w',
                padx=12,
                pady=(0, 9)
            )

            self.etapas_ui.append({
                'frame': tarjeta,
                'estado': estado_etapa,
                'color': color
            })

        self.reacomodar_etapas(4)

        # Estado del proceso
        estado_cabecera = tk.Frame(
            contenedor,
            bg=self.color_fondo
        )

        estado_cabecera.pack(
            fill='x',
            pady=(0, 9)
        )

        etq(
            estado_cabecera,
            'ESTADO DEL PROCESO',
            9,
            'bold',
            fg=self.color_secundario
        ).pack(side='left')

        self.estado = etq(
            estado_cabecera,
            '●  En espera de ejecución',
            10,
            'bold',
            fg=self.color_acento
        )

        self.estado.pack(side='right')

        registro_frame = tk.Frame(
            contenedor,
            bg=self.color_fondo
        )

        registro_frame.pack(
            fill='both',
            expand=True
        )

        # Panel de avance (el anillo crece o se reduce según el espacio)
        self.panel_avance = tk.Frame(
            registro_frame,
            bg=self.color_panel,
            highlightbackground=self.color_borde,
            highlightthickness=1,
            width=255
        )

        self.panel_avance.pack(
            side='left',
            fill='y',
            padx=(0, 10)
        )

        self.panel_avance.pack_propagate(False)

        etq(
            self.panel_avance,
            'AVANCE GENERAL',
            9,
            'bold',
            fg=self.color_secundario,
            bg=self.color_panel
        ).pack(side='top', pady=(18, 8))

        # Se empaqueta de abajo hacia arriba para que nunca se recorten.
        self.bloque_salida = tk.Frame(
            self.panel_avance,
            bg=self.color_panel
        )

        self.bloque_salida.pack(
            side='bottom',
            fill='x'
        )

        tk.Frame(
            self.bloque_salida,
            bg=self.color_borde,
            height=1
        ).pack(
            fill='x',
            padx=18,
            pady=(8, 10)
        )

        etq(
            self.bloque_salida,
            'SALIDA DEL REPORTE',
            8,
            'bold',
            fg=self.color_secundario,
            bg=self.color_panel
        ).pack(
            anchor='w',
            padx=18
        )

        etq(
            self.bloque_salida,
            'REPORTES\\CLASIFICADOS',
            9,
            'bold',
            fg=self.color_acento,
            bg=self.color_panel
        ).pack(
            anchor='w',
            padx=18,
            pady=(5, 14)
        )

        self.detalle_avance = etq(
            self.panel_avance,
            'En espera de ejecución',
            9,
            'bold',
            fg=self.color_acento,
            bg=self.color_panel,
            wraplength=215,
            justify='center'
        )

        self.detalle_avance.pack(
            side='bottom',
            fill='x',
            padx=14
        )

        etq(
            self.panel_avance,
            'Progreso de ejecución',
            9,
            fg=self.color_secundario,
            bg=self.color_panel
        ).pack(
            side='bottom',
            pady=(0, 6)
        )

        self.indicador = tk.Canvas(
            self.panel_avance,
            width=110,
            height=110,
            bg=self.color_panel,
            highlightthickness=0
        )

        self.indicador.pack(
            side='top',
            fill='both',
            expand=True,
            padx=14,
            pady=(0, 8)
        )

        self.fuente_porcentaje = tkfont.Font(
            root=self.root,
            family='Segoe UI',
            size=-40,
            weight='bold'
        )

        self.anillo = self.indicador.create_oval(
            15, 15, 175, 175,
            outline='#263A52',
            width=13
        )

        self.arco = self.indicador.create_arc(
            15, 15, 175, 175,
            start=90,
            extent=0,
            style='arc',
            outline=self.color_acento,
            width=13
        )

        self.texto_porcentaje = self.indicador.create_text(
            95, 95,
            text='0%',
            fill=self.color_texto,
            font=self.fuente_porcentaje
        )

        self.indicador.bind(
            '<Configure>',
            self.dibujar_indicador
        )

        # Consola
        panel_consola = tk.Frame(
            registro_frame,
            bg=self.color_panel,
            highlightbackground=self.color_borde,
            highlightthickness=1
        )

        panel_consola.pack(
            side='left',
            fill='both',
            expand=True
        )

        cabecera_consola = tk.Frame(
            panel_consola,
            bg=self.color_panel
        )

        cabecera_consola.pack(
            fill='x',
            padx=15,
            pady=(13, 10)
        )

        etq(
            cabecera_consola,
            'DETALLE DE ACTIVIDAD',
            9,
            'bold',
            bg=self.color_panel
        ).pack(side='left')

        etq(
            cabecera_consola,
            'LIVE LOG',
            8,
            'bold',
            fg=self.color_acento,
            bg=self.color_panel
        ).pack(side='right')

        self.consola = scrolledtext.ScrolledText(
            panel_consola,
            bg='#080F19',
            fg='#C7D5E5',
            insertbackground=self.color_texto,
            selectbackground='#24415D',
            font=self.fuente(9, 'normal', 'Cascadia Code'),
            relief='flat',
            borderwidth=0,
            wrap='word',
            padx=12,
            pady=10,
            height=4,
            state='disabled'
        )

        self.consola.tag_configure('error', foreground='#FF7185')
        self.consola.tag_configure('ok', foreground='#65E6C5')

        self.consola.pack(
            fill='both',
            expand=True,
            padx=10,
            pady=(0, 10)
        )

        # Adaptación a la pantalla
        self.root.bind('<Configure>', self.al_redimensionar)
        self.root.bind('<F11>', self.alternar_pantalla_completa)
        self.root.bind('<Escape>', self.salir_pantalla_completa)

        self.root.after(80, self.reajustar)

    def cargar_ultimo_reporte(self):

        try:

            DIRECTORIO_CLASIFICADOS.mkdir(
                parents=True,
                exist_ok=True
            )

            reportes = list(
                DIRECTORIO_CLASIFICADOS.glob(
                    'Reporte_Entregas_Clasificado_*.xlsx'
                )
            )

            reportes = [
                ruta
                for ruta in reportes
                if ruta.is_file()
                and ruta.stat().st_size > 0
            ]

            if not reportes:

                self.reporte_actual = None

                self.boton_abrir_reporte.configure(
                    state='disabled',
                    bg='#263A52',
                    fg='#71849A',
                    cursor='arrow'
                )

                return False

            reporte = max(
                reportes,
                key=lambda ruta: ruta.stat().st_mtime
            )

            encabezados = pd.read_excel(
                reporte,
                sheet_name='VL06F Clasificado',
                nrows=0
            )

            if 'Motivo' not in encabezados.columns:
                raise ValueError(
                    'El archivo no contiene la estructura de un reporte clasificado.'
                )

            self.reporte_actual = reporte

            self.boton_abrir_reporte.configure(
                state='normal',
                bg='#1B6657',
                fg='#FFFFFF',
                cursor='hand2'
            )

            self.escribir(
                f'Último reporte válido encontrado: {reporte.name}'
            )

            return True

        except Exception as error:

            self.reporte_actual = None

            self.boton_abrir_reporte.configure(
                state='disabled',
                bg='#263A52',
                fg='#71849A',
                cursor='arrow'
            )

            self.escribir(
                f'No se pudo cargar el último reporte: {error}'
            )

            return False

    def abrir_reporte_final(self):

        if self.ejecutando:
            return

        if self.reporte_actual is None:
            self.cargar_ultimo_reporte()

        if (
            self.reporte_actual is None
            or not self.reporte_actual.is_file()
        ):

            self.reporte_actual = None

            self.boton_abrir_reporte.configure(
                state='disabled',
                bg='#263A52',
                fg='#71849A',
                cursor='arrow'
            )

            self.escribir(
                'No existe un reporte final válido para abrir.'
            )

            return

        try:

            os.startfile(
                str(self.reporte_actual.resolve())
            )

            self.escribir(
                f'Abriendo reporte final: {self.reporte_actual.name}'
            )

        except Exception as error:

            self.escribir(
                f'No se pudo abrir el reporte final: {error}'
            )

            messagebox.showerror(
                'Error al abrir reporte',
                f'No se pudo abrir el archivo:\n\n{error}'
            )

    def escribir(self, mensaje):

        texto = str(mensaje)
        minusculas = texto.lower()

        etiqueta = ()

        if (
            'error' in minusculas
            or 'no se pudo' in minusculas
            or 'interrump' in minusculas
        ):
            etiqueta = ('error',)

        elif (
            'completad' in minusculas
            or 'validado' in minusculas
            or 'válido encontrado' in minusculas
        ):
            etiqueta = ('ok',)

        self.consola.configure(state='normal')
        self.consola.insert('end', texto + '\n', etiqueta)

        lineas_actuales = int(
            self.consola.index('end-1c').split('.')[0]
        )

        if lineas_actuales > MAX_LINEAS_CONSOLA:
            self.consola.delete('1.0', '501.0')

        self.consola.see('end')
        self.consola.configure(state='disabled')

    def cambiar_estado(self, mensaje, color='#54C6A9'):

        self.estado.configure(
            text=mensaje,
            fg=color
        )

    def actualizar_indicador(self, porcentaje, detalle):

        porcentaje = max(
            0,
            min(100, porcentaje)
        )

        self.indicador.itemconfigure(
            self.arco,
            extent=-(360 * porcentaje / 100),
            outline=self.color_acento
        )

        self.indicador.itemconfigure(
            self.texto_porcentaje,
            text=f'{porcentaje}%'
        )

        self.detalle_avance.configure(
            text=detalle,
            fg=self.color_acento
        )

    def actualizar_etapas(self, etapa_actual=0, completadas=False):

        for indice, etapa in enumerate(self.etapas_ui, start=1):

            if completadas or indice < etapa_actual:
                texto = '✓  COMPLETADA'
                color = self.color_acento
                fondo = '#123D3B'
                borde = '#1D665D'

            elif indice == etapa_actual:
                texto = '●  EN EJECUCIÓN'
                color = '#F0B45B'
                fondo = '#382F20'
                borde = '#8B6A32'

            else:
                texto = 'PENDIENTE'
                color = '#71849A'
                fondo = self.color_panel
                borde = self.color_borde

            etapa['estado'].configure(
                text=texto,
                fg=color,
                bg=fondo
            )

            etapa['frame'].configure(
                bg=fondo,
                highlightbackground=borde
            )

            for widget in etapa['frame'].winfo_children():
                if widget is not etapa['estado']:
                    widget.configure(bg=fondo)

    def actualizar_cronometro(self):

        if self.inicio_ejecucion is not None:
            transcurrido = time.perf_counter() - self.inicio_ejecucion
        else:
            transcurrido = self.tiempo_final

        total = int(transcurrido)
        horas, resto = divmod(total, 3600)
        minutos, segundos = divmod(resto, 60)

        self.texto_tiempo.configure(
            text=f'{horas:02d}:{minutos:02d}:{segundos:02d}'
        )

        if self.ejecutando and self.inicio_ejecucion is not None:
            self.root.after(250, self.actualizar_cronometro)

    def seleccionar_reco(self):

        ruta = filedialog.askopenfilename(
            title='Seleccionar descargable RECO',
            filetypes=[('Archivos Excel', '*.xlsx *.xlsm *.xls'), ('Todos los archivos', '*.*')]
        )
        if ruta:
            self.ruta_manual_reco = Path(ruta)
            self.texto_archivo_reco.configure(text=self.ruta_manual_reco.name, fg=self.color_texto)
            self.actualizar_boton_manual()

    def seleccionar_vl06f(self):

        ruta = filedialog.askopenfilename(
            title='Seleccionar descargable VL06F',
            filetypes=[('Archivos Excel', '*.xlsx *.xlsm *.xls'), ('Todos los archivos', '*.*')]
        )
        if ruta:
            self.ruta_manual_vl06f = Path(ruta)
            self.texto_archivo_vl06f.configure(text=self.ruta_manual_vl06f.name, fg=self.color_texto)
            self.actualizar_boton_manual()

    def actualizar_boton_manual(self):

        disponibles = (
            self.ruta_manual_reco is not None
            and self.ruta_manual_vl06f is not None
            and self.ruta_manual_reco.is_file()
            and self.ruta_manual_vl06f.is_file()
        )
        habilitado = disponibles and not self.ejecutando
        self.boton_manual.configure(
            state='normal' if habilitado else 'disabled',
            bg=self.color_acento if habilitado else '#405365',
            fg='#06251F' if habilitado else '#AAB8C6',
            cursor='hand2' if habilitado else 'arrow'
        )

    def iniciar_manual(self):

        if not self.ruta_manual_reco or not self.ruta_manual_vl06f:
            return
        if not self.ruta_manual_reco.is_file() or not self.ruta_manual_vl06f.is_file():
            messagebox.showerror('Archivos no encontrados', 'Verifica que los archivos RECO y VL06F sigan disponibles.')
            return
        self.iniciar('MANUAL')

    def bloquear_botones(self, bloquear):

        estado = 'disabled' if bloquear else 'normal'

        self.boton_proceso.configure(
            state=estado,
            bg='#405365' if bloquear else self.color_acento,
            fg='#AAB8C6' if bloquear else '#06251F',
            text=(
                '⏳  PROCESO EN EJECUCIÓN'
                if bloquear
                else '▶  EJECUTAR PROCESO'
            )
        )

        for boton in (getattr(self, 'boton_reco', None), getattr(self, 'boton_vl06f', None)):
            if boton is not None:
                boton.configure(state=estado)

        if hasattr(self, 'boton_manual'):
            self.actualizar_boton_manual()

        if bloquear:

            self.boton_abrir_reporte.configure(
                state='disabled',
                bg='#263A52',
                fg='#71849A',
                cursor='arrow'
            )

        elif (
            self.reporte_actual is not None
            and self.reporte_actual.is_file()
        ):

            self.boton_abrir_reporte.configure(
                state='normal',
                bg='#1B6657',
                fg='#FFFFFF',
                cursor='hand2'
            )

        else:

            self.boton_abrir_reporte.configure(
                state='disabled',
                bg='#263A52',
                fg='#71849A',
                cursor='arrow'
            )

    def iniciar(self, modo):

        if self.ejecutando:
            return

        self.ejecutando = True
        self.modo_actual = modo
        self.pasos_completados = set()
        self.inicio_ejecucion = time.perf_counter()
        self.tiempo_final = 0.0

        self.actualizar_etapas(0)
        self.actualizar_cronometro()

        if modo == 'MANUAL':

            self.total_pasos = 4

        elif modo == 'AMBOS':

            self.total_pasos = (
                len(PASOS['VL06F'])
                + len(PASOS['RECO'])
                + len(PASOS['CLASIFICACION'])
            )

        else:

            self.total_pasos = len(PASOS[modo])

        self.sap_gui_compartido = None
        self.sesion_compartida = None
        self.getobject_original = None

        self.bloquear_botones(True)

        self.consola.configure(state='normal')
        self.consola.delete('1.0', 'end')
        self.consola.configure(state='disabled')

        self.actualizar_indicador(
            0,
            'Preparando ejecución'
        )

        self.cambiar_estado(
            '●  Preparando ejecución...',
            '#F0B45B'
        )

        self.escribir('=' * 55)
        self.escribir('GENERADOR DE REPORTE ENTREGAS PENDIENTES')
        self.escribir('=' * 55)

        threading.Thread(
            target=self.ejecutar,
            args=(modo,),
            daemon=True
        ).start()

    def registrar_linea(self, linea, etiqueta):

        self.eventos.put(('log', linea))

        if not linea.strip():
            return

        for paso in PASOS[etiqueta]:

            if paso.lower() in linea.lower():

                clave = (etiqueta, paso)

                if clave not in self.pasos_completados:

                    self.pasos_completados.add(clave)

                    avance = (
                        len(self.pasos_completados)
                        / self.total_pasos
                        * 100
                    )

                    self.eventos.put((
                        'progreso',
                        avance,
                        f'{etiqueta}: {paso}'
                    ))

                break

    def registrar_paso_manual(self, paso):

        clave = ('CLASIFICACION', paso)

        if clave not in self.pasos_completados:

            self.pasos_completados.add(clave)

            avance = (
                len(self.pasos_completados)
                / self.total_pasos
                * 100
            )

            self.eventos.put((
                'progreso',
                avance,
                f'CLASIFICACIÓN: {paso}'
            ))

    def cargar_modulo(self, etiqueta):

        ruta = CARPETA / "MODULOS" / "TTNN" / PROCESOS[etiqueta]

        if not ruta.is_file():

            raise FileNotFoundError(
                f'No se encontró {PROCESOS[etiqueta]}'
            )

        nombre = f'ejecucion_{etiqueta.lower()}'

        especificacion = importlib.util.spec_from_file_location(
            nombre,
            ruta
        )

        if (
            especificacion is None
            or especificacion.loader is None
        ):

            raise ImportError(
                f'No se pudo cargar {PROCESOS[etiqueta]}'
            )

        modulo = importlib.util.module_from_spec(
            especificacion
        )

        especificacion.loader.exec_module(modulo)

        return modulo

    def obtener_sap_gui_compartido(self, *args, **kwargs):

        if self.sap_gui_compartido is None:

            if self.getobject_original is None:

                raise RuntimeError(
                    'No se inicializó el acceso original a SAP GUI.'
                )

            self.eventos.put((
                'log',
                'Solicitando acceso inicial a SAP GUI...'
            ))

            self.sap_gui_compartido = self.getobject_original(
                *args,
                **kwargs
            )

            self.eventos.put((
                'log',
                'Objeto SAP GUI obtenido. Se reutilizará.'
            ))

        return self.sap_gui_compartido

    def preparar_acceso_sap(self, modulo):

        if self.getobject_original is None:

            self.getobject_original = (
                modulo.win32com.client.GetObject
            )

        modulo.win32com.client.GetObject = (
            self.obtener_sap_gui_compartido
        )

    def ejecutar_vl06f(self, modulo):

        obtener_sesion_original = (
            modulo.obtener_sesion_nueva
        )

        def obtener_y_guardar_sesion(conexion):

            self.eventos.put((
                'log',
                'VL06F: creando la sesión de trabajo compartida.'
            ))

            sesion = obtener_sesion_original(conexion)

            self.sesion_compartida = sesion

            self.eventos.put((
                'log',
                f'Sesión guardada para RECO: {sesion.Id}'
            ))

            return sesion

        modulo.obtener_sesion_nueva = obtener_y_guardar_sesion

        return self.ejecutar_main(
            modulo,
            'VL06F'
        )

    def ejecutar_reco(self, modulo):

        if self.modo_actual == 'AMBOS':

            if self.sesion_compartida is None:

                raise RuntimeError(
                    'VL06F no entregó una sesión SAP para RECO.'
                )

            sesion = self.sesion_compartida

            try:
                identificador = sesion.Id

            except Exception as error:

                raise RuntimeError(
                    'La sesión SAP compartida ya no está disponible.'
                ) from error

            self.eventos.put((
                'log',
                f'RECO reutilizará la sesión: {identificador}'
            ))

            def reutilizar_sesion(conexion):

                self.eventos.put((
                    'log',
                    'No se creará otra sesión SAP.'
                ))

                return sesion

            modulo.obtener_sesion_nueva = reutilizar_sesion

        return self.ejecutar_main(
            modulo,
            'RECO'
        )

    def ejecutar_main(self, modulo, etiqueta):

        salida = CapturadorSalida(
            lambda linea: self.registrar_linea(
                linea,
                etiqueta
            )
        )

        with redirect_stdout(salida), redirect_stderr(salida):
            modulo.main()

        salida.flush()

    def ejecutar_modulo(self, etiqueta):

        self.eventos.put((
            'estado',
            f'Ejecutando {etiqueta}...'
        ))

        self.eventos.put((
            'log',
            f'\nIniciando {etiqueta}'
        ))

        self.eventos.put((
            'log',
            f'Archivo: {PROCESOS[etiqueta]}'
        ))

        try:

            modulo = self.cargar_modulo(etiqueta)

            self.preparar_acceso_sap(modulo)

            if etiqueta == 'VL06F':
                self.ejecutar_vl06f(modulo)

            elif etiqueta == 'RECO':
                self.ejecutar_reco(modulo)

            return True

        except Exception as error:

            self.eventos.put((
                'log',
                f'ERROR al ejecutar {etiqueta}: {error}'
            ))

            return False

    def ejecutar(self, modo):

        ruta_salida = None

        if modo == 'MANUAL':

            try:
                self.eventos.put(('log', '\nMODO MANUAL: PROCESAMIENTO DE DESCARGABLES'))
                self.eventos.put(('estado', 'Validando archivos seleccionados...'))
                self.eventos.put(('etapa', 1))

                if not self.ruta_manual_reco.is_file() or not self.ruta_manual_vl06f.is_file():
                    raise FileNotFoundError('Uno de los archivos seleccionados ya no existe.')

                ruta_reco = guardar_exportacion(self.ruta_manual_reco, 'RECO')
                ruta_vl06f = guardar_exportacion(self.ruta_manual_vl06f, 'VL06F')

                self.eventos.put(('log', f'RECO seleccionado: {ruta_reco}'))
                self.eventos.put(('log', f'VL06F seleccionado: {ruta_vl06f}'))
                self.registrar_paso_manual('Archivos RECO y VL06F validados y respaldados')

                self.eventos.put(('etapa', 2))
                self.eventos.put(('estado', 'Cruzando pedidos y clasificando entregas...'))
                self.eventos.put(('log', '\nCLASIFICACIÓN DE ENTREGAS'))

                ruta_salida, total_vl, total_reco, total_grupos = cargar_y_clasificar(
                    ruta_vl06f, ruta_reco,
                    callback_etapa=lambda numero: self.eventos.put(('etapa', numero))
                )

                self.registrar_paso_manual('Cruce de pedidos completado')
                self.registrar_paso_manual('Motivos asignados')
                self.eventos.put(('log', f'Registros VL06F: {total_vl}'))
                self.eventos.put(('log', f'Registros RECO considerados: {total_reco}'))
                self.eventos.put(('log', f'Grupos origen-destino clasificados: {total_grupos}'))

                if not ruta_salida.is_file() or ruta_salida.stat().st_size == 0:
                    raise IOError('El reporte final no existe o está vacío.')

                self.eventos.put(('log', f'Reporte generado: {ruta_salida}'))
                self.registrar_paso_manual('Reporte final generado')
                correcto = True

            except Exception as error:
                correcto = False
                self.eventos.put(('log', f'ERROR EN EL PROCESO MANUAL: {error}'))

        elif modo == 'AMBOS':

            try:

                self.eventos.put(('etapa', 1))
                self.eventos.put((
                    'log',
                    '\nETAPA 1 DE 4: VL06F'
                ))

                snapshot_inicial = tomar_snapshot_excel()

                self.eventos.put((
                    'log',
                    f'Exportaciones EXPORT_* previas detectadas en las '
                    f'carpetas de SAP: {len(snapshot_inicial)}'
                ))

                correcto = self.ejecutar_modulo('VL06F')

                if not correcto:

                    raise RuntimeError(
                        'La descarga VL06F no se completó.'
                    )

                self.eventos.put((
                    'log',
                    '\nIdentificando exportación de VL06F...'
                ))

                ruta_vl06f_original = detectar_exportacion(
                    snapshot_inicial,
                    'VL06F'
                )

                self.eventos.put((
                    'log',
                    f'VL06F identificado en: {ruta_vl06f_original}'
                ))

                ruta_vl06f = guardar_exportacion(
                    ruta_vl06f_original,
                    'VL06F'
                )

                self.eventos.put((
                    'log',
                    f'VL06F disponible para el cruce: {ruta_vl06f}'
                ))

                self.registrar_paso_manual(
                    'Archivo VL06F identificado'
                )

                snapshot_reco = tomar_snapshot_excel()

                self.eventos.put(('etapa', 2))
                self.eventos.put((
                    'log',
                    '\nETAPA 2 DE 4: RECO'
                ))

                correcto = self.ejecutar_modulo('RECO')

                if not correcto:

                    raise RuntimeError(
                        'La descarga RECO no se completó.'
                    )

                self.eventos.put((
                    'log',
                    '\nIdentificando exportación de RECO...'
                ))

                ruta_reco_original = detectar_exportacion(
                    snapshot_reco,
                    'RECO'
                )

                self.eventos.put((
                    'log',
                    f'RECO identificado en: {ruta_reco_original}'
                ))

                ruta_reco = guardar_exportacion(
                    ruta_reco_original,
                    'RECO'
                )

                self.eventos.put((
                    'log',
                    f'RECO disponible para el cruce: {ruta_reco}'
                ))

                self.registrar_paso_manual(
                    'Archivo RECO identificado'
                )

                self.eventos.put((
                    'estado',
                    'Clasificando entregas pendientes...'
                ))

                self.eventos.put(('etapa', 3))
                self.eventos.put((
                    'log',
                    '\nETAPA 3 DE 4: CLASIFICACIÓN'
                ))

                (
                    ruta_salida,
                    total_vl,
                    total_reco,
                    total_grupos
                ) = cargar_y_clasificar(
                    ruta_vl06f,
                    ruta_reco,
                    callback_etapa=lambda numero: self.eventos.put(('etapa', numero))
                )

                self.registrar_paso_manual(
                    'Cruce de pedidos completado'
                )

                self.registrar_paso_manual(
                    'Motivos asignados'
                )

                self.eventos.put((
                    'log',
                    f'Registros VL06F: {total_vl}'
                ))

                self.eventos.put((
                    'log',
                    f'Registros RECO considerados: {total_reco}'
                ))

                self.eventos.put((
                    'log',
                    f'Grupos origen-destino clasificados: {total_grupos}'
                ))

                self.eventos.put((
                    'log',
                    '\nETAPA 4 DE 4: GENERACIÓN DEL REPORTE'
                ))

                if not ruta_salida.is_file():
                    raise FileNotFoundError(
                        'El archivo final no existe después de la generación.'
                    )

                if ruta_salida.stat().st_size == 0:
                    raise IOError(
                        'El reporte final está vacío.'
                    )

                self.eventos.put((
                    'log',
                    f'Reporte generado: {ruta_salida}'
                ))

                self.eventos.put((
                    'log',
                    f'VL06F guardado en: {ruta_vl06f}'
                ))

                self.eventos.put((
                    'log',
                    f'RECO guardado en: {ruta_reco}'
                ))

                self.registrar_paso_manual(
                    'Reporte final generado'
                )

                correcto = True

            except Exception as error:

                correcto = False

                self.eventos.put((
                    'log',
                    f'ERROR EN EL PROCESO INTEGRAL: {error}'
                ))

        else:

            correcto = self.ejecutar_modulo(modo)

        if correcto:

            if ruta_salida is not None:

                self.eventos.put((
                    'reporte',
                    str(ruta_salida)
                ))

            self.eventos.put((
                'progreso',
                100,
                'Todas las acciones completadas'
            ))

            self.eventos.put((
                'final',
                'PROCESO COMPLETADO'
            ))

        else:

            self.eventos.put((
                'final',
                'PROCESO FINALIZADO CON ERRORES'
            ))

    def procesar_eventos(self):

        procesados = 0

        try:

            while procesados < MAX_EVENTOS_POR_CICLO:

                evento = self.eventos.get_nowait()
                procesados += 1
                tipo = evento[0]

                if tipo == 'log':

                    self.escribir(evento[1])

                elif tipo == 'estado':

                    self.cambiar_estado(
                        '●  ' + evento[1],
                        '#F0B45B'
                    )

                    self.detalle_avance.configure(
                        text=evento[1]
                    )

                elif tipo == 'progreso':

                    self.actualizar_indicador(
                        round(evento[1]),
                        evento[2]
                    )

                elif tipo == 'etapa':

                    self.actualizar_etapas(evento[1])

                elif tipo == 'reporte':

                    ruta = Path(evento[1])

                    if ruta.is_file() and ruta.stat().st_size > 0:

                        self.reporte_actual = ruta

                        self.boton_abrir_reporte.configure(
                            state='normal',
                            bg='#1B6657',
                            fg='#FFFFFF',
                            cursor='hand2'
                        )

                        self.escribir(
                            'Reporte final validado. Botón de apertura habilitado.'
                        )

                    else:

                        self.reporte_actual = None

                        self.boton_abrir_reporte.configure(
                            state='disabled',
                            bg='#263A52',
                            fg='#71849A',
                            cursor='arrow'
                        )

                        self.escribir(
                            'El reporte generado no superó la validación final.'
                        )

                elif tipo == 'final':

                    self.escribir('\n' + '=' * 55)
                    self.escribir(evento[1])
                    self.escribir('=' * 55)

                    if self.inicio_ejecucion is not None:
                        self.tiempo_final = (
                            time.perf_counter()
                            - self.inicio_ejecucion
                        )

                        self.inicio_ejecucion = None
                        self.actualizar_cronometro()

                    self.ejecutando = False

                    self.bloquear_botones(False)

                    if evento[1] == 'PROCESO COMPLETADO':

                        self.actualizar_etapas(
                            4,
                            completadas=True
                        )

                        self.actualizar_indicador(
                            100,
                            'Ejecución completada'
                        )

                        self.cambiar_estado(
                            '●  ' + evento[1],
                            self.color_acento
                        )

                        if (
                            self.reporte_actual is not None
                            and self.reporte_actual.is_file()
                        ):

                            self.escribir(
                                f'Reporte disponible: {self.reporte_actual}'
                            )

                        else:

                            self.escribir(
                                'El proceso terminó, pero no se encontró un reporte final válido.'
                            )

                    else:

                        self.cambiar_estado(
                            '●  ' + evento[1],
                            '#FF7185'
                        )

                        self.detalle_avance.configure(
                            text='Ejecución interrumpida por errores',
                            fg='#FF7185'
                        )

                        if (
                            self.reporte_actual is not None
                            and self.reporte_actual.is_file()
                        ):

                            self.escribir(
                                'Se conserva disponible el último reporte válido.'
                            )

                        else:

                            self.boton_abrir_reporte.configure(
                                state='disabled',
                                bg='#263A52',
                                fg='#71849A',
                                cursor='arrow'
                            )

        except queue.Empty:
            pass

        self.root.after(
            10 if procesados >= MAX_EVENTOS_POR_CICLO else 100,
            self.procesar_eventos
        )


if __name__ == '__main__':

    ventana = tk.Tk()

    aplicacion = GeneradorReporteEntregasPendientes(
        ventana
    )

    ventana.mainloop()