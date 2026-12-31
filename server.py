"""MCP_Table_CPR: crea tablas de planificación en Revit, las exporta a Excel y las audita.

Elaborado por: Ing. Carlos Alberto Caparo Challco
Copyright (C) 2026 Carlos Alberto Caparo Challco. Licencia GPL v3: ver LICENSE.

Con Revit conversa a través de MCP_Table_CPR.extension (pyRevit Routes).

REGLA: no usar print() en este archivo. La salida estándar es el canal por el
que el servidor conversa con Claude; un print() rompe la conexión.
"""
import ast
import csv
import hashlib
import io
import json
import math
import os
import re
import threading
import urllib.error
import urllib.request
from concurrent.futures import ThreadPoolExecutor
from collections import Counter, defaultdict
from datetime import date, datetime
from pathlib import Path
from typing import Literal, TypedDict

from mcp.server import MCPServer
from mcp.server.mcpserver.exceptions import ToolError
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from pydantic import TypeAdapter, ValidationError

CARPETA = Path(os.environ.get("MCP_TABLE_CPR_CARPETA", Path(__file__).parent / "ejemplo")).resolve()
EXTENSIONES = {".csv", ".txt", ".xlsx"}
PUERTO = int(os.environ.get("MCP_TABLE_CPR_PUERTO", "48884"))
VERSIONES = ("2024", "2025", "2026", "2027")
REVIT = os.environ.get("MCP_TABLE_CPR_REVIT", "auto")  # auto: la versión que esté abierta
ARCHIVO_CLAVE = Path.home() / ".mcp_table_cpr" / "clave.txt"
MAX_IDS = 50  # máximo de IDs listados por hallazgo; el conteo siempre es completo

mcp = MCPServer("MCP_Table_CPR")


# ---------------------------------------------------------------- utilidades
def _ruta(archivo: str) -> Path:
    ruta = (CARPETA / archivo).resolve()
    if not ruta.is_relative_to(CARPETA):
        raise ToolError("Ruta fuera de la carpeta autorizada.")
    if ruta.suffix.lower() not in EXTENSIONES:
        raise ToolError("Formato no admitido. Usa CSV, TXT o XLSX.")
    if not ruta.is_file():
        raise ToolError(f"No existe '{archivo}'. Usa listar_archivos para ver los disponibles.")
    return ruta


def _filas_texto(ruta: Path) -> list[list]:
    crudo = ruta.read_bytes()
    if crudo[:2] in (b"\xff\xfe", b"\xfe\xff"):  # exportación nativa de Revit
        texto = crudo.decode("utf-16")
    else:
        try:
            texto = crudo.decode("utf-8-sig")
        except UnicodeDecodeError:
            texto = crudo.decode("cp1252")
    muestra = texto.splitlines()[:20]
    separador = max("\t;,", key=lambda s: sum(linea.count(s) for linea in muestra))
    return list(csv.reader(io.StringIO(texto), delimiter=separador))


def _vacio(valor) -> bool:
    return valor is None or not str(valor).strip()


def _leer(archivo: str, hoja: str = "") -> tuple[list[str], list[dict], str]:
    """Devuelve columnas, filas (con número de fila original) y nombre de hoja."""
    ruta = _ruta(archivo)
    if ruta.suffix.lower() == ".xlsx":
        libro = load_workbook(ruta, read_only=True, data_only=True)
        try:
            if hoja and hoja not in libro.sheetnames:
                raise ToolError(f"No existe la hoja '{hoja}'. Hojas: {libro.sheetnames}")
            ws = libro[hoja] if hoja else libro.worksheets[0]
            hoja, crudas = ws.title, [list(f) for f in ws.iter_rows(values_only=True)]
        finally:
            libro.close()
    else:
        crudas = _filas_texto(ruta)

    # El encabezado es la primera fila con 2 o más celdas llenas (salta el título)
    inicio = next((i for i, f in enumerate(crudas) if sum(not _vacio(c) for c in f) >= 2), None)
    if inicio is None:
        raise ToolError("No se encontró una fila de encabezados con 2 o más columnas.")
    columnas = []
    for i, c in enumerate(crudas[inicio], 1):
        base = f"Columna_{i}" if _vacio(c) else str(c).strip()
        nombre, n = base, 2
        while nombre in columnas:
            nombre, n = f"{base} ({n})", n + 1
        columnas.append(nombre)
    filas = []
    for n, f in enumerate(crudas[inicio + 1:], inicio + 2):
        if all(_vacio(c) for c in f):
            continue
        fila = dict(zip(columnas, list(f) + [None] * (len(columnas) - len(f))))
        fila["__fila"] = n
        filas.append(fila)
    return columnas, filas, hoja


def _exigir(columnas: list[str], pedidas: list[str]) -> None:
    faltan = [c for c in pedidas if c not in columnas]
    if faltan:
        raise ToolError(f"No existen las columnas {faltan}. Columnas del archivo: {columnas}")


def _id(valor) -> str:
    if isinstance(valor, float) and valor.is_integer():
        valor = int(valor)
    return "" if valor is None else str(valor).strip()


def _es_total(fila: dict) -> bool:
    return any(
        re.match(r"\s*(total general|gran total|grand total)\b", str(v), re.I)
        for k, v in fila.items() if k != "__fila" and v is not None
    )


def _alcance(filas: list[dict], columna_id: str) -> tuple[list[dict], dict]:
    """Quita filas de total y filas sin ID, y dice cuántas quitó."""
    totales = [f["__fila"] for f in filas if _es_total(f)]
    quedan = [f for f in filas if not _es_total(f)]
    sin_id = []
    if columna_id:
        sin_id = [f["__fila"] for f in quedan if not _id(f[columna_id])]
        quedan = [f for f in quedan if _id(f[columna_id])]
    return quedan, {
        "filas_leidas": len(filas),
        "filas_de_total_excluidas": totales[:MAX_IDS],
        "cantidad_filas_sin_id_excluidas": len(sin_id),
        "filas_sin_id_excluidas": sin_id[:MAX_IDS],
    }


def _numeros(valores: list, separador: str) -> list[float | None]:
    """Convierte textos como '1,250.40 m³' a número. None si no es numérico."""
    limpios = []
    for v in valores:
        if isinstance(v, (int, float)) and not isinstance(v, bool):
            limpios.append(v)
            continue
        m = re.fullmatch(r"\s*([-+]?\d[\d.,]*)\s*(?:[^\d\s].*)?", "" if v is None else str(v))
        limpios.append(m.group(1).rstrip(".,") if m else None)
    textos = [t for t in limpios if isinstance(t, str)]
    if separador == "auto":
        votos = set()
        for t in textos:
            if "," in t and "." in t:
                votos.add("," if t.rfind(",") > t.rfind(".") else ".")
            elif "," in t and t.count(",") == 1 and len(t.split(",")[1]) != 3:
                votos.add(",")
            elif "." in t and t.count(".") == 1 and len(t.split(".")[1]) != 3:
                votos.add(".")
        if len(votos) > 1:
            raise ToolError("La columna mezcla punto y coma decimal. Corrige la exportación.")
        if not votos and any("," in t for t in textos):
            raise ToolError("Valores ambiguos como '1,234'. Indica separador_decimal: '.' o ','.")
        separador = votos.pop() if votos else "."
    if separador not in (".", ","):
        raise ToolError("separador_decimal debe ser 'auto', '.' o ','.")
    miles = "," if separador == "." else "."
    salida = []
    for t in limpios:
        if isinstance(t, str):
            try:
                t = float(t.replace(miles, "").replace(separador, "."))
            except ValueError:
                t = None
        salida.append(t)
    return salida


# --------------------------------------------------------- conexión con Revit
def _desescapar(dato):
    if isinstance(dato, str):
        plano = re.sub(r"\\u([0-9a-f]{4})", lambda m: chr(int(m.group(1), 16)), dato)
        return plano.encode("utf-16", "surrogatepass").decode("utf-16")
    if isinstance(dato, list):
        return [_desescapar(v) for v in dato]
    if isinstance(dato, dict):
        return {k: _desescapar(v) for k, v in dato.items()}
    return dato


_sesion: dict | None = None  # Revit con el que se está trabajando: puerto, revit y documento
_turno = threading.RLock()


def _enviar(puerto: int, revit: str | None, accion: str, args: dict, espera: float) -> dict:
    if not ARCHIVO_CLAVE.is_file():
        raise ToolError("Falta la clave local. Ejecuta registrar.py.")
    clave = ARCHIVO_CLAVE.read_text(encoding="utf-8").strip()
    pedido = urllib.request.Request(
        f"http://127.0.0.1:{puerto}/mcp-table-cpr/accion/", method="POST",
        data=json.dumps({"clave": clave, "revit": revit, "accion": accion, "args": args}).encode("ascii"),
        headers={"Content-Type": "application/json"})
    abrir = urllib.request.build_opener(urllib.request.ProxyHandler({})).open
    with abrir(pedido, timeout=espera) as r:
        respuesta = json.loads(r.read())
    if not isinstance(respuesta, dict):
        raise ValueError("respuesta no válida")
    return respuesta


def _revits_abiertos() -> tuple[list[dict], list[str]]:
    """Todos los Revit que responden. pyRevit usa puertos consecutivos: se consultan a la vez."""
    def preguntar(puerto):
        try:
            r = _enviar(puerto, None, "presentarse", {}, 8)
        except urllib.error.HTTPError as e:
            return f"El puerto {puerto} respondió {e.code}: falta cargar MCP_Table_CPR en ese Revit."
        except (OSError, ValueError) as e:
            ocupado = isinstance(e, TimeoutError) or isinstance(getattr(e, "reason", None), TimeoutError)
            return f"El puerto {puerto} no respondió a tiempo: Revit puede estar ocupado o con " \
                   "un cuadro de diálogo abierto." if ocupado else None
        if r.get("otra_version"):
            return f"Revit {r['otra_version']} no es una versión admitida ({VERSIONES[0]} a {VERSIONES[-1]})."
        if not r.get("ok"):
            return _desescapar(r.get("error") or "")
        return {"puerto": puerto, **_desescapar(r["datos"])}

    with ThreadPoolExecutor(6) as grupo:
        todo = list(grupo.map(preguntar, range(PUERTO, PUERTO + 6)))
    return [r for r in todo if isinstance(r, dict)], [r for r in todo if isinstance(r, str) and r]


def _elegir_revit(cual: str = "") -> list[dict]:
    """Fija el Revit de trabajo y devuelve los demás. 'cual' es un año o el título del modelo."""
    global _sesion
    _sesion = None
    abiertos, detalle = _revits_abiertos()
    if REVIT != "auto":
        abiertos = [r for r in abiertos if r["revit"] == REVIT]
    nombre = lambda r: f"Revit {r['revit']} ({r['documento'] or 'sin modelo abierto'})"
    validos = [r for r in abiertos if not cual or cual.strip() == r["revit"]
               or _clave(cual) == _clave(r["documento"] or "")]
    if not abiertos:
        version = f"Revit {REVIT}" if REVIT != "auto" else f"ningún Revit {VERSIONES[0]} a {VERSIONES[-1]}"
        raise ToolError(f"No hay conexión con {version}. Verifica que esté abierto, que pyRevit cargue "
                        f"MCP_Table_CPR y que Routes esté activo. {' '.join(detalle)}".strip())
    if not validos:
        raise ToolError(f"No está abierto '{cual}'. Hay: {'; '.join(map(nombre, abiertos))}.")
    if len(validos) > 1:
        raise ToolError(f"Hay varios Revit abiertos: {'; '.join(map(nombre, validos))}. Pregunta al usuario "
                        "con cuál trabajar y llama a revit_estado indicando el año o el título del modelo.")
    _sesion = validos[0]
    return [r for r in abiertos if r is not _sesion]


def _revit(accion: str, **args) -> dict:
    """Un pedido a la vez: las vistas previas usan copias temporales que se revierten, y
    dos pedidos cruzados se invalidan entre sí."""
    with _turno:
        return _pedir(accion, args)


def _pedir(accion: str, args: dict) -> dict:
    """Envía el pedido al Revit de trabajo; si se cerró, busca de nuevo una sola vez."""
    global _sesion
    for intento in range(2):
        if _sesion is None:
            _elegir_revit()
        try:
            respuesta = _enviar(_sesion["puerto"], _sesion["revit"], accion, args, 300)
        except urllib.error.HTTPError as e:
            if e.code == 404 and not intento:  # el puerto pasó a otro Revit
                _sesion = None
                continue
            raise ToolError(f"Revit {_sesion['revit']} respondió {e.code}: "
                            f"{e.read().decode('utf-8', 'replace')[:300]}") from e
        except (OSError, ValueError) as e:
            motivo = getattr(e, "reason", e)
            if isinstance(motivo, ConnectionRefusedError) and not intento:  # no llegó a enviarse
                _sesion = None
                continue
            raise ToolError("Revit no respondió a tiempo o se cortó la conexión. Puede seguir "
                            "trabajando: revisa el modelo antes de repetir el pedido.") from e
        if respuesta.get("otra_version") and not intento:
            _sesion = None
            continue
        if not respuesta.get("ok"):
            raise ToolError(_desescapar(respuesta.get("error", "Respuesta no válida de Revit.")))
        return _desescapar(respuesta["datos"])
    raise ToolError("No hay conexión con Revit.")


class Filtro(TypedDict):
    campo: str
    condicion: Literal["igual", "distinto", "contiene", "no_contiene", "empieza_con",
                       "termina_con", "mayor", "mayor_o_igual", "menor", "menor_o_igual",
                       "con_valor", "sin_valor"]
    valor: str  # vacío con con_valor y sin_valor


class Clasificacion(TypedDict, total=False):
    campo: str
    descendente: bool
    encabezado: bool  # fila de título por grupo
    pie: bool  # fila de subtotal por grupo
    linea_en_blanco: bool
    pie_titulo: bool  # texto del grupo en la fila de subtotal
    pie_conteo: bool  # cantidad de elementos en la fila de subtotal


class Estilo(TypedDict, total=False):
    alineacion: Literal["izquierda", "centro", "derecha"]
    alineacion_vertical: Literal["arriba", "medio", "abajo"]
    negrita: bool
    cursiva: bool
    subrayado: bool
    fuente: str  # por ejemplo Arial
    tamano: float  # tamaño de letra
    color_texto: str  # #RRGGBB
    color_fondo: str  # #RRGGBB
    borde: str  # los 4 lados: nombre de un estilo de línea del modelo, o "ninguno"
    borde_arriba: str  # un solo lado; manda sobre borde
    borde_abajo: str
    borde_izquierda: str
    borde_derecha: str
    restablecer: bool  # True quita primero todo estilo propio y vuelve al tipo de texto


class Columna(Estilo, total=False):
    campo: str
    encabezado: str
    oculto: bool
    total: bool
    ancho_mm: float
    simbolo_unidad: bool  # False quita, por ejemplo, el m³ de los valores
    decimales: int
    calculo: Literal["estandar", "total", "minimo", "maximo", "minimo_y_maximo"]
    encabezado_vertical: bool
    texto_si_varia: str  # lo que muestra una fila agrupada con valores distintos


class GrupoEncabezados(TypedDict):
    titulo: str
    desde: str  # campo de la primera columna del grupo
    hasta: str  # campo de la última


class Parte(TypedDict, total=False):
    campo: str
    prefijo: str
    sufijo: str
    separador: str  # el que va después de esta parte; manda sobre el general


class Combinado(TypedDict, total=False):
    nombre: str
    campos: list[Parte]  # en el orden en que se verán
    separador: str  # general; sin indicar, " - "


class TextoTitulo(TypedDict):
    texto: str  # texto exacto actual
    nuevo: str


class Relleno(TypedDict, total=False):
    parametro: str
    valor: str | float | bool
    donde: dict[str, str]  # columna: valor exacto; "" busca vacíos. Sin indicar, toda la tabla


class Apariencia(TypedDict, total=False):
    mostrar_titulo: bool
    mostrar_encabezados: bool
    lineas_de_cuadricula: bool
    filas_alternadas: bool
    color_filas_alternadas: str  # #RRGGBB
    alto_filas_mm: float  # filas del cuerpo, se ve en láminas
    texto_total_general: str
    conteo_total_general: bool
    texto_titulo: str  # nombre de un tipo de texto del modelo
    texto_encabezados: str
    texto_cuerpo: str


class FilaTitulo(Estilo, total=False):
    texto: str
    posicion: Literal["arriba", "abajo"]  # respecto de la cabecera actual


class EstiloTitulo(Estilo, total=False):
    fila: int  # 1 es la de más arriba; sin indicar, todas
    alto_mm: float


class Formato(TypedDict, total=False):
    """Lo que guarda una plantilla: solo aspecto, nunca filtros ni datos."""
    apariencia: Apariencia
    estilo_titulos: list[EstiloTitulo]
    estilo_encabezados: Estilo
    estilo_cuerpo: Estilo
    columnas: list[Columna]
    agregar_filas_titulo: list[FilaTitulo]


class Nombre(TypedDict):
    tabla: str
    nuevo: str


class Encabezado(TypedDict):
    tabla: str
    columna: str
    nuevo: str


@mcp.tool()
def revit_estado(revit: str = "") -> dict:
    """Verifica la conexión con Revit (2024 a 2027) y devuelve el modelo activo. Si hay varios
    Revit abiertos, fija con cuál trabajar.

    Args:
        revit: Año o título del modelo. Solo hace falta con varios Revit abiertos.
    """
    otros = _elegir_revit(revit)
    r = _revit("estado")
    if otros:
        r["otros_revit_abiertos"] = [{"revit": o["revit"], "documento": o["documento"]} for o in otros]
    return r


@mcp.tool()
def revit_listar_tablas() -> dict:
    """Lista las tablas de planificación del modelo activo y sus columnas."""
    return _revit("listar")


PROPIOS = ("nombre", "id_tabla", "elementos", "filas", "filas_antes", "filas_despues", "avisos", "error")


def _agrupar(r: dict) -> dict:
    """Con más de 5 tablas, dice una sola vez lo que se repite en todas y muestra filas de
    ejemplo solo de la primera de cada grupo. No quita avisos, errores ni cambios."""
    if len(r["tablas"]) <= 5:
        return r
    grupos: dict[str, dict] = {}
    for t in r["tablas"]:
        comun = {k: v for k, v in t.items()
                 if k not in PROPIOS + ("primeras_filas", "documento", "creada") and not _vacio(v)}
        g = grupos.setdefault(json.dumps(comun, sort_keys=True, ensure_ascii=False), {
            "en_comun": comun, "filas_de_ejemplo": (t.get("primeras_filas") or [])[:3], "tablas": []})
        propio = {k: t[k] for k in PROPIOS if t.get(k) not in (None, [], "")}
        if "filas_antes" in propio and propio["filas_antes"] == propio.get("filas_despues"):
            del propio["filas_antes"]
        g["tablas"].append(propio)
    return {**{k: v for k, v in r.items() if k != "tablas"}, "cantidad_tablas": len(r["tablas"]),
            "grupos": [{k: v for k, v in g.items() if v} for g in grupos.values()]}


def _sin_vacios(x, otro=None):
    """Quita los datos sin valor para gastar menos tokens. Con 'otro' (la misma parte antes o
    después del cambio) conserva los que allí sí tienen valor: así se ve lo que se perdió."""
    if isinstance(x, dict):
        par = otro if isinstance(otro, dict) else {}
        if "antes" in x and "despues" in x:
            return {k: _sin_vacios(v, x["despues"] if k == "antes" else x["antes"]
                                   if k == "despues" else None) for k, v in x.items()}
        return {k: _sin_vacios(v, par.get(k)) for k, v in x.items()
                if v is not None or par.get(k) is not None}
    if isinstance(x, list):
        otros = otro if isinstance(otro, list) else []
        if all(isinstance(i, dict) and "campo" in i for i in [*x, *otros]):
            por_campo = {i["campo"]: i for i in otros}
            return [_sin_vacios(i, por_campo.get(i["campo"])) for i in x]
        if len(otros) != len(x):
            otros = [None] * len(x)
        return [_sin_vacios(i, o) for i, o in zip(x, otros)]
    return x


@mcp.tool()
def revit_definicion_tabla(tablas: list[str]) -> dict:
    """Solo lectura. Muestra cómo está configurada cada tabla: campos con su origen
    (tipo, ID, GUID) y formato, filtros, clasificación, apariencia, fase y campos disponibles con nombre repetido. Sirve
    para saber por qué una tabla sale vacía o distinta de otra. Lo que no aparece no tiene
    valor propio.

    Args:
        tablas: Nombres exactos de las tablas.
    """
    if not tablas:
        raise ToolError("Indica al menos una tabla.")
    return _sin_vacios(_revit("definicion", tablas=tablas))


@mcp.tool()
def revit_campos(categoria: str = "", de_materiales: bool = False) -> dict:
    """Lista los campos que admite una tabla de esa categoría. Sin categoría, lista
    las categorías. Usar SIEMPRE antes de crear una tabla, para no suponer nombres.

    Args:
        categoria: Nombre de la categoría tal como aparece en Revit.
        de_materiales: True para cómputo de materiales.
    """
    return _revit("campos", categoria=categoria, de_materiales=de_materiales)


@mcp.tool()
def revit_crear_tabla(
    documento: str, nombre: str, categoria: str = "", campos: list[str] | None = None,
    filtros: list[Filtro] | None = None, ordenar_por: list[str] | None = None,
    totales: list[str] | None = None, detallar_elementos: bool | None = None,
    de_materiales: bool = False, encabezados: dict[str, str] | None = None,
    tabla_base: str = "", parametros: dict[str, str] | None = None,
    confirmar: bool = False,
) -> dict:
    """Crea una tabla de planificación en Revit. Llamar PRIMERO con confirmar=False:
    devuelve una vista previa y no guarda nada. Mostrar esa vista previa al usuario y
    usar confirmar=True solo cuando él la apruebe.

    Args:
        documento: Título del modelo que devuelve revit_estado.
        nombre: Nombre de la tabla nueva. No reemplaza tablas existentes.
        categoria: Categoría tal como la devuelve revit_campos. Con tabla_base puede ir vacía.
        campos: Columnas en orden, con los nombres que devuelve revit_campos.
        filtros: Filtros de texto, nivel o número (en las unidades del proyecto).
        ordenar_por: Campos para ordenar y agrupar.
        totales: Campos con total general. Deben estar en campos.
        detallar_elementos: False agrupa los elementos iguales en una fila. Sin indicar,
            detalla; con tabla_base, hereda lo que tenga la base.
        de_materiales: True para cómputo de materiales.
        encabezados: Título de columna por campo, por ejemplo {"Volume": "PARCIAL"}.
        tabla_base: Tabla existente, de la misma categoría, que se duplica para conservar su
            cabecera, logo, formato y campos calculados. Lo que no se indique (campos,
            filtros, orden) se hereda; los filtros indicados reemplazan a todos los de la
            base y [] los quita. Mostrar al usuario textos_fijos_de_cabecera y parametros_de_vista.
        parametros: Parámetros de texto de la propia tabla, como los que la ubican en el
            Project Browser.
        confirmar: False muestra la vista previa; True crea la tabla.
    """
    r = _revit("crear", documento=documento, nombre=nombre, categoria=categoria, campos=campos or [],
               filtros=filtros, ordenar_por=ordenar_por or [], totales=totales or [],
               detallar_elementos=detallar_elementos, de_materiales=de_materiales,
               encabezados=encabezados or {}, tabla_base=tabla_base,
               parametros=parametros or {}, confirmar=confirmar)
    if not r["creada"]:
        r["siguiente_paso"] = "Vista previa: no se guardó nada. Pide la aprobación del usuario."
    return r


@mcp.tool()
def revit_cambiar_encabezados(documento: str, cambios: list[Encabezado], confirmar: bool = False) -> dict:
    """Cambia el encabezado de columnas en tablas existentes. No cambia campos, filtros
    ni valores. Llamar PRIMERO con confirmar=False, mostrar antes y después al usuario,
    y usar confirmar=True solo cuando él lo apruebe.

    Args:
        documento: Título del modelo que devuelve revit_estado.
        cambios: Tabla, encabezado actual de la columna y encabezado nuevo.
        confirmar: False muestra la vista previa; True aplica el cambio.
    """
    if not cambios:
        raise ToolError("Indica al menos un cambio.")
    r = _revit("encabezados", documento=documento, cambios=cambios, confirmar=confirmar)
    if not r["aplicado"]:
        r["siguiente_paso"] = "Vista previa: no se cambió nada. Pide la aprobación del usuario."
    return r


# ------------------------------------------------------- plantillas de formato
def _ruta_plantilla(nombre: str) -> Path:
    nombre = nombre.strip()
    if not re.fullmatch(r"[\w .()-]{1,80}", nombre) or not nombre.strip(". "):
        raise ToolError("Nombre de plantilla no válido. Usa letras, números, espacios, '-', '_' y puntos.")
    return CARPETA / "Plantillas_formato" / f"{nombre}.json"


def _validar_formato(formato: dict, origen: str) -> dict:
    try:
        limpio = TypeAdapter(Formato).validate_python(formato)
    except ValidationError as e:
        fallas = "; ".join(f"{'.'.join(map(str, x['loc']))}: {x['msg']}" for x in e.errors()[:5])
        raise ToolError(f"{origen}: formato no válido. {fallas}") from e
    if any(not c.get("campo") for c in limpio.get("columnas", [])) or any(
            not (f.get("texto") or "").strip() for f in limpio.get("agregar_filas_titulo", [])):
        raise ToolError(f"{origen}: cada columna necesita su campo y cada fila de título, su texto.")
    return limpio


def _leer_plantilla(nombre: str) -> dict:
    ruta = _ruta_plantilla(nombre)
    if not ruta.is_file():
        raise ToolError(f"No existe la plantilla '{nombre}'. Usa listar_plantillas_formato.")
    try:
        datos = json.loads(ruta.read_text(encoding="utf-8-sig"))
        return _validar_formato(datos["formato"], f"Plantilla '{nombre}'")
    except (ValueError, KeyError, TypeError) as e:
        raise ToolError(f"La plantilla '{nombre}' está dañada.") from e


def _con_valor(datos: dict, claves) -> dict:
    return {k: datos[k] for k in claves if datos.get(k) is not None}


def _formato_de_tabla(documento: str, tabla: str) -> dict:
    """Saca de una tabla solo su aspecto."""
    r = _revit("definicion", tablas=[tabla])
    if r["documento"] != documento:
        raise ToolError(f"El modelo activo es '{r['documento']}', no '{documento}'.")
    t, estilo = r["tablas"][0], list(Estilo.__annotations__)
    formato = {
        "apariencia": _con_valor(t["apariencia"], Apariencia.__annotations__),
        "estilo_titulos": [_con_valor(f, [*estilo, "fila", "alto_mm"]) for f in t["estilo_titulos"]],
        "columnas": [_con_valor(c, [*estilo, "campo", "encabezado", "ancho_mm",
                                    "simbolo_unidad", "decimales", "encabezado_vertical",
                                    "texto_si_varia"])
                     for c in t["campos"] if not c["oculto"]]}
    if t["estilo_encabezados"]:
        formato["estilo_encabezados"] = _con_valor(t["estilo_encabezados"], estilo)
    # Filas de texto fijo por encima y por debajo de la primera fila vinculada (el título)
    propias = [f["texto_fijo"] for f in t["estilo_titulos"]]
    titulo = next((i for i, x in enumerate(propias) if not x), None)
    if titulo is not None:
        formato["agregar_filas_titulo"] = (
            [{"texto": x, "posicion": "arriba"} for x in reversed(propias[:titulo])]
            + [{"texto": x, "posicion": "abajo"} for x in propias[titulo + 1:] if x])
    return formato


@mcp.tool()
def guardar_plantilla_formato(nombre: str, formato: Formato | None = None, documento: str = "",
                              desde_tabla: str = "", reemplazar: bool = False) -> dict:
    """Guarda una plantilla de formato (colores, letra, anchos, filas de título) para
    aplicarla a otras tablas o en otros modelos con revit_modificar_tablas. No guarda
    filtros, clasificación ni datos, y no cambia el modelo.

    Args:
        nombre: Nombre de la plantilla.
        formato: Formato descrito a mano. Con desde_tabla, manda sobre lo leído.
        documento: Título del modelo; necesario con desde_tabla.
        desde_tabla: Tabla de Revit de la que se copia el formato (opcional).
        reemplazar: True solo si el usuario acepta sobrescribir una plantilla existente.
    """
    ruta = _ruta_plantilla(nombre)
    if ruta.exists() and not reemplazar:
        raise ToolError(f"Ya existe la plantilla '{nombre}'. Usa otro nombre o confirma el reemplazo.")
    if not formato and not desde_tabla:
        raise ToolError("Indica un formato o una tabla de la cual copiarlo.")
    datos = _formato_de_tabla(documento, desde_tabla) if desde_tabla else {}
    datos = _validar_formato({**datos, **(formato or {})}, "Plantilla nueva")
    ruta.parent.mkdir(exist_ok=True)
    ruta.write_text(json.dumps({"origen": desde_tabla or "descripción", "formato": datos},
                               ensure_ascii=False, indent=2), encoding="utf-8")
    return {"plantilla": nombre.strip(), "archivo": str(ruta), "formato": datos}


@mcp.tool()
def listar_plantillas_formato() -> dict:
    """Lista las plantillas de formato guardadas y lo que contiene cada una."""
    salida = []
    for ruta in sorted((CARPETA / "Plantillas_formato").glob("*.json")):
        try:
            salida.append({"plantilla": ruta.stem, "formato": _leer_plantilla(ruta.stem)})
        except ToolError as e:
            salida.append({"plantilla": ruta.stem, "error": str(e)})
    return {"cantidad": len(salida), "plantillas": salida}


@mcp.tool()
def revit_modificar_tablas(
    documento: str, tablas: list[str], agregar_campos: list[str] | None = None,
    quitar_campos: list[str] | None = None, orden_campos: list[str] | None = None,
    columnas: list[Columna] | None = None, filtros: list[Filtro] | None = None,
    clasificacion: list[Clasificacion] | None = None, detallar_elementos: bool | None = None,
    total_general: bool | None = None, apariencia: Apariencia | None = None,
    parametros: dict[str, str] | None = None,
    plantilla: str = "", estilo_titulos: list[EstiloTitulo] | None = None,
    estilo_encabezados: Estilo | None = None, estilo_cuerpo: Estilo | None = None,
    agregar_filas_titulo: list[FilaTitulo] | None = None,
    quitar_filas_titulo: list[str] | None = None,
    editar_filas_titulo: list[TextoTitulo] | None = None,
    agrupar_encabezados: list[GrupoEncabezados] | None = None,
    desagrupar_encabezados: list[str] | None = None, incluir_vinculos: bool | None = None,
    fase: str = "", filtro_fase: str = "",
    combinar_campos: list[Combinado] | None = None, confirmar: bool = False,
) -> dict:
    """Modifica tablas existentes: campos, filtros, clasificación/agrupación, formato,
    bordes, apariencia y parámetros de la propia tabla. No cambia valores de los elementos
    (para eso, revit_rellenar_tabla).
    Leer antes la configuración con revit_definicion_tabla. Llamar PRIMERO con
    confirmar=False, mostrar los cambios al usuario y usar confirmar=True solo cuando él
    lo apruebe. Lo que no se indica no cambia. Con varias tablas se aplica a todas o a
    ninguna.

    Args:
        documento: Título del modelo que devuelve revit_estado.
        tablas: Nombres de las tablas que reciben los mismos cambios. Máximo 40.
        agregar_campos: Campos nuevos, visibles.
        quitar_campos: Campos por quitar. Para conservarlos sin verlos, usar oculto en columnas.
        orden_campos: Campos en el orden deseado; los demás quedan detrás.
        columnas: Formato por campo: encabezado, oculto, total, ancho, símbolo de unidad,
            decimales, cálculo, encabezado vertical, texto si varía, bordes y estilo.
        filtros: Reemplaza TODOS los filtros; incluir los que deban conservarse. [] los quita.
        clasificacion: Reemplaza toda la clasificación/agrupación. [] la quita.
        detallar_elementos: False agrupa los elementos iguales en una fila.
        total_general: Muestra u oculta la fila de total general.
        apariencia: Título, encabezados, cuadrícula, filas alternadas, alto de filas, texto
            del total general y tipos de texto.
        parametros: Parámetros de texto de la tabla, como los del Project Browser.
        plantilla: Nombre de una plantilla de formato guardada. Se aplica primero; lo demás
            que se indique manda sobre ella.
        estilo_titulos: Estilo y alto de las filas de la cabecera.
        estilo_encabezados: Estilo de la fila de títulos de columna.
        estilo_cuerpo: Estilo de todas las columnas visibles; "columnas" manda sobre él.
        agregar_filas_titulo: Filas de texto en la cabecera, de todo el ancho; por defecto arriba.
        quitar_filas_titulo: Textos exactos de filas de título agregadas a mano.
        editar_filas_titulo: Cambia textos escritos a mano en la cabecera.
        agrupar_encabezados: Pone un título común sobre columnas vecinas.
        desagrupar_encabezados: Títulos de grupo por quitar.
        incluir_vinculos: Incluye o no los elementos de modelos vinculados.
        combinar_campos: Une varios parámetros en una sola columna, por ejemplo "P1 - 01". Si ya
            existe un combinado con ese nombre, cambia sus partes. Para ubicarlo, ordenarlo o
            darle formato, usar su nombre en orden_campos, clasificacion o columnas.
        fase, filtro_fase: Nombres tal como están en el modelo.
        confirmar: False muestra la vista previa; True aplica los cambios.
    """
    if not tablas or len(tablas) > 40:
        raise ToolError("Indica entre 1 y 40 tablas.")
    cambios = {"agregar_campos": agregar_campos, "quitar_campos": quitar_campos,
               "orden_campos": orden_campos, "columnas": columnas, "filtros": filtros,
               "clasificacion": clasificacion, "detallar_elementos": detallar_elementos,
               "total_general": total_general, "apariencia": apariencia, "parametros": parametros,
               "plantilla": _leer_plantilla(plantilla) if plantilla else None,
               "estilo_titulos": estilo_titulos, "estilo_cuerpo": estilo_cuerpo,
               "estilo_encabezados": estilo_encabezados,
               "agregar_filas_titulo": agregar_filas_titulo,
               "quitar_filas_titulo": quitar_filas_titulo,
               "editar_filas_titulo": editar_filas_titulo,
               "agrupar_encabezados": agrupar_encabezados,
               "desagrupar_encabezados": desagrupar_encabezados,
               "incluir_vinculos": incluir_vinculos, "fase": fase or None,
               "combinar_campos": combinar_campos,
               "filtro_fase": filtro_fase or None}
    if all(v is None for v in cambios.values()):
        raise ToolError("Indica al menos un cambio.")
    if any(not c.get("campo") for c in [*(columnas or []), *(clasificacion or [])]):
        raise ToolError("Cada columna y cada clasificación necesita su campo.")
    if any(_vacio(c.get("nombre")) or len(c.get("campos") or []) < 2
           or any(_vacio(p.get("campo")) for p in c["campos"]) for c in combinar_campos or []):
        raise ToolError("Cada campo combinado necesita su nombre y al menos dos campos.")
    if any(not (f.get("texto") or "").strip() for f in agregar_filas_titulo or []):
        raise ToolError("Cada fila de título necesita su texto.")
    r = _revit("modificar", documento=documento, tablas=tablas, confirmar=confirmar, **cambios)
    if not r["aplicado"]:
        r["siguiente_paso"] = "Vista previa: no se cambió nada. Pide la aprobación del usuario."
    return _agrupar(_sin_vacios(r))


@mcp.tool()
def revit_renombrar_tablas(documento: str, cambios: list[Nombre], confirmar: bool = False) -> dict:
    """Cambia el nombre de tablas existentes. Llamar PRIMERO con confirmar=False, mostrar
    antes y después al usuario, y usar confirmar=True solo cuando él lo apruebe.

    Args:
        documento: Título del modelo que devuelve revit_estado.
        cambios: Nombre actual y nombre nuevo de cada tabla.
        confirmar: False muestra la vista previa; True aplica el cambio.
    """
    if not cambios:
        raise ToolError("Indica al menos un cambio.")
    r = _revit("renombrar", documento=documento, cambios=cambios, confirmar=confirmar)
    if not r["aplicado"]:
        r["siguiente_paso"] = "Vista previa: no se cambió nada. Pide la aprobación del usuario."
    return r


@mcp.tool()
def revit_eliminar_tablas(documento: str, tablas: list[str], ids: list[str] | None = None,
                          confirmar: bool = False) -> dict:
    """Elimina tablas de planificación del modelo; no elimina elementos. Llamar PRIMERO con
    confirmar=False y mostrar al usuario nombre, ID y láminas donde está cada tabla. Usar
    confirmar=True, con esos ids, solo cuando él apruebe esa lista. Nunca eliminar tablas
    que el usuario no haya nombrado.

    Args:
        documento: Título del modelo que devuelve revit_estado.
        tablas: Nombres exactos. Máximo 20 por pedido.
        ids: Los id_tabla de la vista previa. Obligatorios al confirmar.
        confirmar: False muestra la vista previa; True elimina.
    """
    if not tablas or len(tablas) > 20:
        raise ToolError("Indica entre 1 y 20 tablas por su nombre exacto.")
    r = _revit("eliminar", documento=documento, tablas=tablas, ids=ids or [], confirmar=confirmar)
    if not r["eliminadas"]:
        r["siguiente_paso"] = "Vista previa: no se eliminó nada. Pide la aprobación del usuario."
    return r


# ------------------------------------------------------- tablas desde un Excel
HOJAS = {
    "TABLAS": ["Tabla", "Categoría", "Detallar elementos", "De materiales"],
    "CAMPOS": ["Tabla", "Campo", "Encabezado", "Oculto", "Total", "Orden"],
    "FILTROS": ["Tabla", "Campo", "Condición", "Valor"],
}
OPCIONALES = {  # no están en los Excel hechos con la plantilla anterior
    "TABLAS": ["Tabla base"],
    "PARAMETROS": ["Tabla", "Parámetro", "Valor"],
}
CONDICIONES = Filtro.__annotations__["condicion"].__args__


def _clave(texto) -> str:
    return " ".join(_id(texto).lower().split())


def _si(fila: dict, columna: str, defecto: bool | None, donde: str) -> bool | None:
    v = _clave(fila[columna])
    if v in ("", "si", "sí", "no"):
        return defecto if not v else v != "no"
    raise ToolError(f"{donde}, fila {fila['__fila']}: '{columna}' debe ser SI o NO.")


def _tablas_de_excel(archivo: str) -> list[dict]:
    """Lee las hojas TABLAS, CAMPOS y FILTROS y arma un pedido por tabla."""
    hojas = {}
    libro = load_workbook(_ruta(archivo), read_only=True)
    hay_parametros = "PARAMETROS" in libro.sheetnames
    libro.close()
    for hoja, columnas in {**HOJAS, **({"PARAMETROS": OPCIONALES["PARAMETROS"]}
                                       if hay_parametros else {})}.items():
        presentes, filas, _ = _leer(archivo, hoja)
        _exigir(presentes, columnas)
        hojas[hoja] = filas
    pedidos, orden = {}, defaultdict(list)
    for f in hojas["TABLAS"]:
        donde, k = f"TABLAS, fila {f['__fila']}", _clave(f["Tabla"])
        base = _id(f.get("Tabla base"))
        if not k or not (_clave(f["Categoría"]) or base):
            raise ToolError(f"{donde}: falta Tabla, o falta Categoría o Tabla base.")
        if k in pedidos:
            raise ToolError(f"{donde}: la tabla '{_id(f['Tabla'])}' está repetida.")
        pedidos[k] = {
            "nombre": _id(f["Tabla"]), "categoria": _id(f["Categoría"]),
            "tabla_base": base, "parametros": {},
            "detallar_elementos": _si(f, "Detallar elementos", None if base else True, "TABLAS"),
            "de_materiales": _si(f, "De materiales", False, "TABLAS"),
            "campos": [], "ocultos": [], "encabezados": {}, "totales": [], "filtros": None}
    for hoja in ("CAMPOS", "FILTROS"):
        for f in hojas[hoja]:
            donde, p, campo = f"{hoja}, fila {f['__fila']}", pedidos.get(_clave(f["Tabla"])), _id(f["Campo"])
            if p is None:
                raise ToolError(f"{donde}: '{_id(f['Tabla'])}' no está en la hoja TABLAS.")
            if not campo:
                raise ToolError(f"{donde}: falta el Campo.")
            if hoja == "FILTROS":
                condicion, valor = _clave(f["Condición"]).replace(" ", "_"), _id(f["Valor"])
                if condicion not in CONDICIONES:
                    raise ToolError(f"{donde}: condición no válida. Usa: {', '.join(CONDICIONES)}.")
                if not valor and condicion not in ("con_valor", "sin_valor"):
                    raise ToolError(f"{donde}: falta el Valor.")
                p["filtros"] = p["filtros"] or []
                p["filtros"].append({"campo": campo, "condicion": condicion, "valor": valor})
                continue
            if campo in p["campos"] + p["ocultos"]:
                raise ToolError(f"{donde}: el campo '{campo}' está repetido en esa tabla.")
            oculto = _si(f, "Oculto", False, hoja)
            p["ocultos" if oculto else "campos"].append(campo)
            if _id(f["Encabezado"]):
                p["encabezados"][campo] = _id(f["Encabezado"])
            if _si(f, "Total", False, hoja):
                if oculto:
                    raise ToolError(f"{donde}: un campo oculto no puede llevar total.")
                p["totales"].append(campo)
            if _id(f["Orden"]):
                if not _id(f["Orden"]).isdigit():
                    raise ToolError(f"{donde}: Orden debe ser 1, 2, 3...")
                orden[_clave(f["Tabla"])].append((int(_id(f["Orden"])), campo))
    for f in hojas.get("PARAMETROS", []):
        donde, p, nombre = f"PARAMETROS, fila {f['__fila']}", pedidos.get(_clave(f["Tabla"])), _id(f["Parámetro"])
        if p is None or not nombre:
            raise ToolError(f"{donde}: falta el Parámetro, o la tabla no está en la hoja TABLAS.")
        if nombre in p["parametros"]:
            raise ToolError(f"{donde}: '{nombre}' está repetido en esa tabla.")
        p["parametros"][nombre] = _id(f["Valor"])
    if not pedidos:
        raise ToolError("La hoja TABLAS está vacía.")
    for k, p in pedidos.items():
        if not p["campos"] and not p["tabla_base"]:
            raise ToolError(f"La tabla '{p['nombre']}' no tiene campos visibles en la hoja CAMPOS.")
        p["ordenar_por"] = [c for _, c in sorted(orden[k], key=lambda o: o[0])]
    return list(pedidos.values())


@mcp.tool()
def crear_plantilla_tablas(archivo: str = "Plantilla_tablas_Revit.xlsx") -> dict:
    """Crea en la carpeta autorizada el Excel modelo que lee
    revit_crear_tablas_desde_excel, con un ejemplo. No reemplaza archivos.

    Args:
        archivo: Nombre del Excel nuevo.
    """
    ruta = (CARPETA / archivo.strip()).resolve()
    if not ruta.is_relative_to(CARPETA) or not ruta.parent.is_dir() or ruta.suffix.lower() != ".xlsx":
        raise ToolError("Indica un nombre .xlsx dentro de la carpeta autorizada.")
    if ruta.exists():
        raise ToolError(f"Ya existe '{ruta.name}'. Usa otro nombre.")
    tabla = "EJEMPLO - CONCRETO DE SARDINEL"
    ejemplo = {
        "TABLAS": [[tabla, "Walls", "SI", "NO", ""]],
        "CAMPOS": [
            [tabla, "Assembly Description", "DESCRIPCIÓN", "NO", "NO", ""],
            [tabla, "NIVEL", "", "NO", "NO", "1"],
            [tabla, "EJES", "", "NO", "NO", "2"],
            [tabla, "Volume", "PARCIAL", "NO", "SI", ""],
            [tabla, "UNIDAD", "", "NO", "NO", ""],
            [tabla, "ID DE ELEMENTO", "", "NO", "NO", ""]],
        "FILTROS": [[tabla, "Assembly Code", "igual", "C.10.01.16.01"],
                    [tabla, "EMPRESA", "igual", "RNG"]],
        "PARAMETROS": [],
    }
    libro = Workbook()
    ayuda = libro.active
    ayuda.title = "INSTRUCCIONES"
    for fila in [
        ["Hoja", "Qué va en cada fila"],
        ["TABLAS", "Una tabla nueva: nombre, categoría de Revit, si detalla cada elemento (SI/NO) y si es cómputo de materiales (SI/NO)."],
        ["CAMPOS", "Una columna de la tabla, en el orden en que debe salir. Campo es el nombre exacto en Revit (respeta mayúsculas)."],
        ["CAMPOS", "Encabezado: título de la columna; vacío deja el nombre del campo. Total: SI suma la columna. Orden: 1, 2, 3... para ordenar o agrupar."],
        ["FILTROS", "Una condición. Si hay varias para una tabla, se deben cumplir todas."],
        ["FILTROS", "Condiciones: " + ", ".join(CONDICIONES) + ". Los números van en las unidades del proyecto."],
        ["TABLAS", "Tabla base (opcional): tabla existente de la misma categoría que se copia con su cabecera, logo, formato y campos calculados. Lo que no indiques en CAMPOS, FILTROS y Orden se hereda de ella."],
        ["PARAMETROS", "Opcional. Parámetros de texto de la propia tabla, como los que la ubican en el Project Browser."],
        ["Nombre", "La columna Tabla debe decir lo mismo en todas las hojas. No se reemplazan tablas que ya existen en Revit."],
        ["Ejemplo", "Borra o cambia las filas de EJEMPLO antes de usar el archivo."],
    ]:
        ayuda.append(fila)
    ayuda.column_dimensions["A"].width, ayuda.column_dimensions["B"].width = 14, 110
    for hoja in [*HOJAS, "PARAMETROS"]:
        columnas = HOJAS.get(hoja, []) + OPCIONALES.get(hoja, [])
        ws = libro.create_sheet(hoja)
        ws.append(columnas)
        for fila in ejemplo[hoja]:
            ws.append(fila)
        for c, titulo in enumerate(columnas, 1):
            letra = get_column_letter(c)
            ws.column_dimensions[letra].width = 45 if titulo in ("Tabla", "Tabla base") else 24
            for f in range(2, 501):
                ws.cell(f, c).number_format = "@"  # texto: conserva "01" y los códigos
            lista = {"Condición": ",".join(CONDICIONES)}.get(
                titulo, "SI,NO" if titulo in ("Detallar elementos", "De materiales", "Oculto", "Total") else "")
            if lista:
                regla = DataValidation(type="list", formula1=f'"{lista}"', allow_blank=True)
                ws.add_data_validation(regla)
                regla.add(f"{letra}2:{letra}500")
        ws.freeze_panes = "A2"
    for ws in libro.worksheets:
        for celda in ws[1]:
            celda.font = Font(bold=True, color="FFFFFF")
            celda.fill = PatternFill("solid", fgColor="1F3864")
    libro.save(ruta)
    return {"archivo": str(ruta), "hojas": libro.sheetnames}


@mcp.tool()
def revit_crear_tablas_desde_excel(documento: str, archivo: str, huella: str = "",
                                   confirmar: bool = False) -> dict:
    """Crea en Revit las tablas descritas en un Excel con las hojas TABLAS, CAMPOS y
    FILTROS (ver crear_plantilla_tablas). Llamar PRIMERO con confirmar=False: revisa
    todas y no guarda nada. Mostrar el resultado al usuario y usar confirmar=True, con
    la huella devuelta, solo cuando él lo apruebe. Se crean todas o ninguna.

    Args:
        documento: Título del modelo que devuelve revit_estado.
        archivo: Ruta tal como la devuelve listar_archivos.
        huella: La que devolvió la vista previa. Obligatoria al confirmar.
        confirmar: False muestra la vista previa; True crea las tablas.
    """
    pedidos = _tablas_de_excel(archivo)
    actual = hashlib.sha256(json.dumps([documento, pedidos], sort_keys=True).encode()).hexdigest()[:12]
    if confirmar and huella != actual:
        raise ToolError("El Excel no coincide con la vista previa aprobada. Repite la vista previa.")
    r = _revit("crear_varias", documento=documento, tablas=pedidos, confirmar=confirmar)
    if not confirmar:
        r["huella"] = actual
        r["siguiente_paso"] = (
            "Hay errores: corrige el Excel y repite la vista previa." if r["con_error"]
            else "Vista previa: no se guardó nada. Pide la aprobación del usuario.")
    return _agrupar(r)


def _celda(ws, fila: int, col: int, valor, numerico: bool, decimal: str) -> bool:
    """Escribe la celda. Devuelve False si debía ser número y quedó como texto."""
    if _vacio(valor):
        return True
    celda = ws.cell(fila, col)
    if isinstance(valor, (int, float)) and not isinstance(valor, bool):  # valor exacto de Revit
        celda.value, celda.number_format = valor, "#,##0.00####"
        return True
    if numerico:
        m = re.fullmatch(r"\s*([-+]?\d[\d.,'\s]*)(.*?)\s*", str(valor))
        if m:
            miles = "." if decimal == "," else ","
            limpio = re.sub(r"[\s'" + re.escape(miles) + "]", "", m.group(1)).replace(decimal, ".")
            try:
                celda.value = float(limpio) if "." in limpio else int(limpio)
                decimales = len(limpio.split(".")[1]) if "." in limpio else 0
                unidad = m.group(2).replace('"', "")
                celda.number_format = ("#,##0" + ("." + "0" * decimales if decimales else "")
                                       + (f' "{unidad}"' if unidad else ""))
                return True
            except ValueError:
                pass
    celda.value = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", str(valor))
    celda.data_type = "s"  # un texto que empieza con "=" no debe volverse fórmula
    return not numerico


def _hoja(libro, nombre: str, encabezados: list, numericos: list, filas: list, decimal: str) -> int:
    limpio = re.sub(r"[\[\]:*?/\\]", "-", nombre).strip("' ") or "Tabla"
    usados = {h.lower() for h in libro.sheetnames}
    titulo, n = limpio[:31], 2
    while titulo.lower() in usados:
        titulo, n = f"{limpio[:26]} ({n})", n + 1
    ws = libro.create_sheet(titulo)
    for c, e in enumerate(encabezados, 1):
        _celda(ws, 1, c, e, False, decimal)
        ws.cell(1, c).font = Font(bold=True, color="FFFFFF")
        ws.cell(1, c).fill = PatternFill("solid", fgColor="1F3864")
    textos = 0
    for f, fila in enumerate(filas, 2):
        for c, v in enumerate(fila, 1):
            textos += not _celda(ws, f, c, v, c <= len(numericos) and numericos[c - 1], decimal)
    for c, e in enumerate(encabezados, 1):
        largo = max([len(str(e))] + [len(str(f[c - 1] or "")) for f in filas[:300] if c <= len(f)])
        ws.column_dimensions[get_column_letter(c)].width = min(largo + 3, 50)
    ws.freeze_panes = "A2"
    if filas:
        ws.auto_filter.ref = ws.dimensions
    return textos


@mcp.tool()
def revit_exportar_tablas(tablas: list[str], archivo: str, reemplazar: bool = False) -> dict:
    """Exporta tablas de planificación del modelo activo a un Excel (.xlsx). Por cada
    tabla crea una hoja igual a la de Revit y otra 'IDs' con una fila por elemento.

    Args:
        tablas: Nombres exactos de las tablas.
        archivo: Nombre del Excel. Se guarda en la carpeta autorizada.
        reemplazar: True solo si el usuario acepta sobrescribir un archivo existente.
    """
    if not tablas:
        raise ToolError("Indica al menos una tabla.")
    ruta = (CARPETA / re.sub(r"(\.xlsx?)?$", "", archivo.strip(), count=1, flags=re.I))
    ruta = ruta.with_name(ruta.name + ".xlsx").resolve()
    if not ruta.is_relative_to(CARPETA) or not ruta.parent.is_dir():
        raise ToolError("La ruta debe estar dentro de la carpeta autorizada.")
    if ruta.exists() and not reemplazar:
        raise ToolError(f"Ya existe '{ruta.name}'. Usa otro nombre o confirma el reemplazo.")
    datos = _revit("leer", tablas=tablas)
    libro, resumen, dec = Workbook(), [], datos["separador_decimal"]
    libro.remove(libro.active)
    for t in datos["tablas"]:
        textos = _hoja(libro, t["nombre"], t["encabezados"], t["numericos"], t["filas"], dec)
        _hoja(libro, "IDs " + t["nombre"], ["ID", "Categoría", *t["encabezados"]],
              [True, False, *t["numericos"]], t["elementos"], dec)
        for celda in libro.worksheets[-1]["A"][1:]:
            celda.number_format = "0"
        avisos = []
        if textos:
            avisos.append(f"{textos} celdas numéricas quedaron como texto (p. ej. '<varía>').")
        if t["columnas_sin_dato_por_elemento"]:
            avisos.append("Sin dato por elemento en la hoja IDs: "
                          + ", ".join(t["columnas_sin_dato_por_elemento"]))
        avisos.extend(t.get("avisos_elementos", []))
        if t["incluye_vinculos"]:
            avisos.append("La hoja IDs no incluye los elementos de vínculos.")
        if t["de_materiales"]:
            avisos.append("Cómputo de materiales: la hoja IDs es por elemento, no por material.")
        resumen.append({"tabla": t["nombre"], "filas": len(t["filas"]),
                        "elementos_con_id": len(t["elementos"]), "avisos": avisos})
    try:
        libro.save(ruta)
    except PermissionError as e:
        raise ToolError(f"No se pudo guardar '{ruta.name}'. Ciérralo en Excel.") from e
    return {"archivo": str(ruta), "documento": datos["documento"], "tablas": resumen,
            "criterio": "La hoja de cada tabla lleva el redondeo que muestra Revit; la hoja IDs, "
                        "el valor exacto en unidades del proyecto."}


# ------------------------------------------------- rellenar parámetros desde Excel
VARIA = "<varía>"
AVISO_MAX = 40


def _comun(valores: list):
    """El valor si todos coinciden; si no, <varía>."""
    primero = valores[0]
    return primero if all(_mismo(v, primero) for v in valores) else VARIA


def _mismo(a, b) -> bool:
    if _vacio(a) or _vacio(b):
        return _vacio(a) and _vacio(b)
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return abs(a - b) <= 1e-6 * max(1.0, abs(a), abs(b))
    return str(a) == str(b)


@mcp.tool()
def revit_exportar_para_rellenar(
    tablas: list[str], archivo: str, campos_extra: list[str] | None = None,
    por_elemento: bool | None = None, incluir_tipo: bool = False, reemplazar: bool = False,
) -> dict:
    """Exporta tablas a un Excel que el usuario completa y luego vuelve a Revit con
    revit_rellenar_desde_excel. Respeta la agrupación de la tabla: una fila por grupo, y lo
    que se escriba ahí irá a todos sus elementos. No cambia el modelo.

    Args:
        tablas: Nombres de las tablas. Una hoja por tabla.
        archivo: Nombre del Excel. Se guarda en la carpeta autorizada.
        campos_extra: Parámetros por rellenar que no son columnas de la tabla.
        por_elemento: True da una fila por elemento. Sin indicar, como esté la tabla.
        incluir_tipo: True permite rellenar parámetros de tipo, que cambian TODOS los
            elementos de ese tipo en el modelo. Solo si el usuario lo pide.
        reemplazar: True solo si el usuario acepta sobrescribir un archivo existente.
    """
    if not tablas or len(tablas) > 40:
        raise ToolError("Indica entre 1 y 40 tablas.")
    ruta = (CARPETA / re.sub(r"(\.xlsx?)?$", "", archivo.strip(), count=1, flags=re.I))
    ruta = ruta.with_name(ruta.name + ".xlsx").resolve()
    if not ruta.is_relative_to(CARPETA) or not ruta.parent.is_dir():
        raise ToolError("La ruta debe estar dentro de la carpeta autorizada.")
    if ruta.exists() and not reemplazar:
        raise ToolError(f"Ya existe '{ruta.name}'. Usa otro nombre o confirma el reemplazo.")
    libro = Workbook()
    ayuda = libro.active
    ayuda.title = "INSTRUCCIONES"
    for fila in [
        ["Amarillo", "Se puede completar. El valor irá a todos los elementos de esa fila."],
        ["Gris", "Solo de consulta: lo calcula Revit, es de solo lectura o es un parámetro de tipo."],
        [VARIA, "Los elementos de la fila tienen valores distintos. Si lo dejas, no cambian; si escribes encima, todos quedan iguales."],
        ["Vacío", "Borrar una celda no borra el dato en Revit."],
        ["Grupo", "No cambies los códigos de la columna Grupo. Puedes ordenar, filtrar o quitar filas."],
    ]:
        ayuda.append(fila)
    ayuda.column_dimensions["A"].width, ayuda.column_dimensions["B"].width = 14, 110
    info, datos = libro.create_sheet("_info"), libro.create_sheet("_datos")
    info.append(["documento", "hoja", "tabla", "columnas"])
    datos.append(["hoja", "grupo", "id", "id_tipo", "valores"])
    resumen, documento = [], ""
    amarillo, gris = PatternFill("solid", fgColor="FFF9DB"), PatternFill("solid", fgColor="EDEDED")
    for n, nombre in enumerate(tablas, 1):
        t = _revit("rellenar_leer", tabla=nombre, campos_extra=campos_extra or [],
                   por_elemento=por_elemento)
        documento, columnas = t["documento"], t["columnas"]
        for c in columnas:
            if c["clase"] == "ElementType" and not incluir_tipo:
                c["editable"] = False
        titulo = f"{n}. " + re.sub(r"[\[\]:*?/\\]", "-", t["tabla"])
        ws = libro.create_sheet(titulo[:31].strip("' "), index=n)
        encabezados = ["Grupo", "Elementos"]
        for c in columnas:
            base, k = c["encabezado"] or c["nombre"], 2
            c["columna"] = base
            while c["columna"] in encabezados:
                c["columna"], k = f"{base} ({k})", k + 1
            encabezados.append(c["columna"])
        ws.append(encabezados)
        grupos = defaultdict(list)
        for e in t["elementos"]:
            grupos[tuple(e[2])].append(e)
        for g, clave in enumerate(sorted(grupos), 1):
            codigo, miembros = f"G{g:04d}", grupos[clave]
            ws.append([codigo, len(miembros)])
            for k, c in enumerate(columnas):
                valores = [e[3][k] for e in miembros]
                if c["suma"] and c["tipo"] == "numero" and not c["editable"]:
                    v = round(sum(x for x in valores if x is not None), 4)
                else:
                    v = _comun(valores)
                celda = ws.cell(g + 1, k + 3)
                if c["tipo"] not in ("numero", "entero"):
                    celda.number_format = "@"  # conserva códigos como 01
                if not _vacio(v):
                    celda.value = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", v) if isinstance(v, str) else v
                    if isinstance(v, str):
                        celda.data_type = "s"
                celda.fill = amarillo if c["editable"] else gris
            for e in miembros:
                datos.append([ws.title, codigo, e[0], e[1], json.dumps(e[3], ensure_ascii=False)])
                datos.cell(datos.max_row, 5).data_type = "s"
        for k, texto in enumerate(encabezados, 1):
            editable = k > 2 and columnas[k - 3]["editable"]
            ws.cell(1, k).font = Font(bold=True, color="FFFFFF")
            ws.cell(1, k).fill = PatternFill("solid", fgColor="2E7D32" if editable else "7F7F7F")
            largo = max([len(texto)] + [len(str(f[0] or "")) for f in ws.iter_rows(
                min_row=2, max_row=200, min_col=k, max_col=k, values_only=True)])
            ws.column_dimensions[get_column_letter(k)].width = min(largo + 3, 60)
        ws.freeze_panes = "C2"
        ws.auto_filter.ref = ws.dimensions
        info.append([documento, ws.title, t["tabla"], json.dumps(columnas, ensure_ascii=False)])
        resumen.append({"tabla": t["tabla"], "hoja": ws.title, "filas": len(grupos),
                        "elementos": len(t["elementos"]),
                        "se_pueden_rellenar": [c["columna"] for c in columnas if c["editable"]],
                        "solo_consulta": [c["columna"] for c in columnas if not c["editable"]]})
    info.sheet_state = datos.sheet_state = "veryHidden"
    libro.active = 1
    try:
        libro.save(ruta)
    except PermissionError as e:
        raise ToolError(f"No se pudo guardar '{ruta.name}'. Ciérralo en Excel.") from e
    return {"archivo": str(ruta), "documento": documento, "tablas": resumen}


def _a_tipo(valor, tipo: str, donde: str):
    """Valor de la celda en el tipo del parámetro."""
    if tipo == "texto":
        if isinstance(valor, (datetime, date)):
            return valor.strftime("%d/%m/%Y")
        return _id(valor)
    if tipo == "sino":
        v = _clave(valor)
        if v in ("si", "sí", "true", "verdadero", "1", "x"):
            return "SI"
        if v in ("no", "false", "falso", "0"):
            return "NO"
        raise ToolError(f"{donde}: '{valor}' debe ser SI o NO.")
    if isinstance(valor, bool) or isinstance(valor, (datetime, date)):
        raise ToolError(f"{donde}: '{valor}' no es un número.")
    if not isinstance(valor, (int, float)):
        texto = str(valor).strip()
        if not re.fullmatch(r"[-+]?\d+([.,]\d+)?", texto):
            raise ToolError(f"{donde}: '{valor}' no es un número. Escríbelo sin unidad ni separador de miles.")
        valor = float(texto.replace(",", "."))
    if tipo == "entero":
        if float(valor) != int(valor):
            raise ToolError(f"{donde}: '{valor}' debe ser un número entero.")
        return int(valor)
    return round(float(valor), 6)


def _abrir(ruta: Path, **opciones):
    try:
        return load_workbook(ruta, **opciones)
    except PermissionError as e:
        raise ToolError(f"No se pudo leer '{ruta.name}'. Ciérralo en Excel.") from e


def _cambios_de_excel(libro, formulas, borrar_vacios: bool) -> tuple[list[dict], list[dict], list[str], str]:
    """Compara las celdas amarillas con lo exportado. Devuelve cambios por elemento,
    resumen por fila, avisos y documento de origen."""
    miembros = defaultdict(list)
    for hoja, grupo, i, tipo, valores in libro["_datos"].iter_rows(min_row=2, values_only=True):
        miembros[hoja, grupo].append((str(i), str(tipo), json.loads(valores)))
    cambios, resumen, avisos, vacias, origen = {}, [], [], 0, ""
    for documento, hoja, tabla, columnas in libro["_info"].iter_rows(min_row=2, values_only=True):
        origen, columnas = documento, json.loads(columnas)
        if hoja not in libro.sheetnames:
            avisos.append(f"Falta la hoja '{hoja}': no se tomó en cuenta.")
            continue
        ws = libro[hoja]
        encabezados = {_id(c.value): c.column for c in ws[1] if not _vacio(c.value)}
        if "Grupo" not in encabezados:
            raise ToolError(f"La hoja '{hoja}' perdió la columna Grupo. Exporta de nuevo.")
        vistos = set()
        for f in range(2, ws.max_row + 1):
            grupo = _id(ws.cell(f, encabezados["Grupo"]).value)
            if (hoja, grupo) not in miembros:
                if any(not _vacio(c.value) for c in ws[f]):
                    avisos.append(f"{hoja}, fila {f}: sin un código de Grupo válido; se ignoró.")
                continue
            if grupo in vistos:
                raise ToolError(f"{hoja}, fila {f}: el grupo {grupo} está repetido.")
            vistos.add(grupo)
            for k, c in enumerate(columnas):
                if c["columna"] not in encabezados:
                    continue
                n = encabezados[c["columna"]]
                donde, valor = f"{hoja}, {get_column_letter(n)}{f} ({c['columna']})", ws.cell(f, n).value
                originales = [m[2][k] for m in miembros[hoja, grupo]]
                antes = _comun(originales)
                if not c["editable"]:
                    continue
                if _vacio(valor):
                    if formulas[hoja].cell(f, n).data_type == "f":
                        raise ToolError(f"{donde}: la fórmula no tiene resultado. Ábrelo en Excel, guárdalo y repite.")
                    if _vacio(antes):
                        continue
                    if not borrar_vacios:
                        vacias += 1
                        continue
                    if c["tipo"] != "texto":
                        raise ToolError(f"{donde}: solo se puede dejar vacío un parámetro de texto.")
                    nuevo = ""
                elif isinstance(valor, str) and valor.strip() == VARIA:
                    continue
                else:
                    nuevo = _a_tipo(valor, c["tipo"], donde)
                if antes != VARIA and _mismo(nuevo, antes):
                    continue
                es_tipo, tocados = c["clase"] == "ElementType", set()
                for i, tipo, valores in miembros[hoja, grupo]:
                    objetivo = tipo if es_tipo else i
                    if _mismo(valores[k], nuevo):
                        continue
                    x = {"id": objetivo, "param": c["param"], "nombre": c["nombre"], "tipo": c["tipo"],
                         "antes": valores[k], "nuevo": nuevo}
                    previo = cambios.setdefault((objetivo, c["param"]), x)
                    if not _mismo(previo["nuevo"], nuevo):
                        raise ToolError(f"{donde}: el {'tipo' if es_tipo else 'elemento'} {objetivo} recibe dos "
                                        f"valores distintos ('{previo['nuevo']}' y '{nuevo}'). Déjalos iguales.")
                    tocados.add(objetivo)
                if tocados:
                    resumen.append({"tabla": tabla, "fila": f, "grupo": grupo, "parametro": c["nombre"],
                                    "antes": antes, "nuevo": nuevo,
                                    "tipos" if es_tipo else "elementos": len(tocados)})
    if vacias:
        avisos.append(f"{vacias} celdas quedaron vacías y tenían dato: en Revit se conserva.")
    return list(cambios.values()), resumen, avisos, origen


@mcp.tool()
def revit_rellenar_desde_excel(documento: str, archivo: str, borrar_vacios: bool = False,
                               huella: str = "", confirmar: bool = False) -> dict:
    """Escribe en los elementos de Revit lo que el usuario completó en un Excel de
    revit_exportar_para_rellenar. También deshace un relleno si archivo es uno de los
    Respaldo_*.xlsx. Llamar PRIMERO con confirmar=False: compara y no escribe nada. Mostrar
    parámetro, valor anterior, nuevo y cantidad de elementos, y usar confirmar=True, con la
    huella devuelta, solo cuando el usuario lo apruebe.

    Args:
        documento: Título del modelo que devuelve revit_estado.
        archivo: Ruta tal como la devuelve listar_archivos.
        borrar_vacios: True vacía en Revit los textos borrados en Excel. Solo si el usuario lo pide.
        huella: La que devolvió la vista previa. Obligatoria al confirmar.
        confirmar: False muestra la vista previa; True escribe.
    """
    ruta = _ruta(archivo)
    if ruta.suffix.lower() != ".xlsx":
        raise ToolError("Usa el .xlsx exportado para rellenar.")
    libro = _abrir(ruta, data_only=True)
    if "RESPALDO" in libro.sheetnames:
        filas = list(libro["RESPALDO"].iter_rows(min_row=2, values_only=True))
        origen, avisos = libro["_info"]["A2"].value, ["Es un respaldo: se devolverán los valores anteriores."]
        cambios = [{"id": str(i), "param": str(p), "nombre": nombre, "tipo": tipo,
                    "antes": json.loads(nuevo), "nuevo": json.loads(antes)}
                   for i, nombre, _, _, p, tipo, antes, nuevo in filas]
        sin_vuelta = [x for x in cambios if x["nuevo"] is None and x["tipo"] != "texto"]
        if sin_vuelta:
            cambios = [x for x in cambios if x not in sin_vuelta]
            avisos.append(f"{len(sin_vuelta)} valores estaban sin dato y no son texto: Revit no permite volver a vaciarlos.")
        cuenta = Counter((x["nombre"], str(x["antes"]), str(x["nuevo"])) for x in cambios)
        resumen = [{"parametro": n, "antes": a, "nuevo": b, "elementos": k} for (n, a, b), k in cuenta.items()]
    elif "_info" in libro.sheetnames and "_datos" in libro.sheetnames:
        cambios, resumen, avisos, origen = _cambios_de_excel(libro, _abrir(ruta), borrar_vacios)
    else:
        raise ToolError("Este Excel no se exportó para rellenar. Usa revit_exportar_para_rellenar.")
    if origen != documento:
        avisos.append(f"El Excel salió de '{origen}', no de '{documento}'.")
    if not cambios:
        return {"documento": documento, "aplicado": False, "por_escribir": 0, "avisos": avisos,
                "siguiente_paso": "El Excel no tiene cambios respecto de lo exportado."}
    return _rellenar(documento, cambios, resumen, avisos, ruta, huella, confirmar)


def _rellenar(documento: str, cambios: list[dict], resumen: list[dict], avisos: list[str],
              ruta: Path, huella: str, confirmar: bool) -> dict:
    """Compara o escribe en Revit y guarda el respaldo junto a 'ruta'."""
    actual = hashlib.sha256(json.dumps([documento, cambios], sort_keys=True).encode()).hexdigest()[:12]
    if confirmar and huella != actual:
        raise ToolError("El pedido o los datos ya no coinciden con la vista previa aprobada. "
                        "Repite la vista previa.")
    copia = None
    if confirmar:  # el respaldo se guarda antes de escribir
        copia = ruta.with_name(f"Respaldo_{ruta.stem}_{datetime.now():%Y%m%d_%H%M%S}.xlsx")

        def guardar(lista):
            r_libro = Workbook()
            ws, info = r_libro.active, r_libro.create_sheet("_info")
            ws.title, info.sheet_state = "RESPALDO", "hidden"
            info.append(["documento"])
            info.append([documento])
            ws.append(["ID", "Parámetro", "Valor anterior", "Valor nuevo", "id_parametro", "tipo", "anterior_json", "nuevo_json"])
            for x in lista:
                ws.append([x["id"], x["nombre"], x["antes"], x["nuevo"], x["param"], x["tipo"],
                           json.dumps(x["antes"], ensure_ascii=False), json.dumps(x["nuevo"], ensure_ascii=False)])
                for celda in ws[ws.max_row]:
                    if isinstance(celda.value, str):
                        celda.data_type = "s"
            r_libro.save(copia)

        guardar(cambios)
    try:
        r = _revit("rellenar", documento=documento, cambios=cambios, confirmar=confirmar)
    except ToolError as e:
        if copia and "no respondió a tiempo" not in str(e):
            copia.unlink(missing_ok=True)
        raise
    escritos = {tuple(x) for x in r.pop("escritos")}
    if copia:
        hechos = [x for x in cambios if (x["id"], x["param"]) in escritos]
        if hechos:
            guardar(hechos)
            r["respaldo"] = str(copia)
        else:
            copia.unlink(missing_ok=True)
    if r["en_grupos_de_modelo"]:
        avisos.append(f"{r['en_grupos_de_modelo']} valores van a elementos dentro de grupos de modelo: "
                      "Revit puede rechazarlos.")
    for clave in ("conflictos", "errores"):
        r[f"cantidad_{clave}"], r[clave] = len(r[clave]), r[clave][:AVISO_MAX]
    r["cantidad_filas_con_cambio"], r["cambios"], r["avisos"] = len(resumen), resumen[:AVISO_MAX], avisos
    if not confirmar:
        r["huella"] = actual
        r["siguiente_paso"] = (
            "Hay errores: corrígelos y repite la vista previa." if r["cantidad_errores"]
            else "Vista previa: no se escribió nada. Pide la aprobación del usuario.")
    return r


def _columna_de(columnas: list[dict], nombre: str) -> int | None:
    """Posición de la columna por campo o encabezado; primero coincidencia exacta."""
    for igual in (lambda a: a == nombre, lambda a: _clave(a) == _clave(nombre)):
        for dato in ("nombre", "encabezado"):
            n = [i for i, c in enumerate(columnas) if igual(c[dato])]
            if len(n) > 1:
                raise ToolError(f"Hay varias columnas '{nombre}'. Usa el nombre exacto del campo.")
            if n:
                return n[0]
    return None


def _coincide(valor, buscado: str) -> bool:
    if _vacio(buscado) or _vacio(valor):
        return _vacio(buscado) and _vacio(valor)
    if isinstance(valor, (int, float)):
        try:
            return abs(valor - float(str(buscado).replace(",", "."))) <= 1e-6 * max(1.0, abs(valor))
        except ValueError:
            return False
    return _clave(valor) == _clave(buscado)


def _ruta_de_tabla(tabla: str) -> Path:
    limpio = re.sub(r"[^\w .()-]", "-", tabla)[:60].strip(" .")
    return CARPETA / f"{limpio}.xlsx"


def _leer_elementos(documento: str, tabla: str, pedidos: list[str]) -> tuple[dict, dict[str, int]]:
    """Elementos de la tabla con sus valores, y la posición de cada campo pedido."""
    t = _revit("rellenar_leer", tabla=tabla, campos_extra=[], por_elemento=True)
    faltan = [n for n in pedidos if _columna_de(t["columnas"], n) is None]
    if faltan:
        t = _revit("rellenar_leer", tabla=tabla, campos_extra=faltan, por_elemento=True)
    if t["documento"] != documento:
        raise ToolError(f"El modelo activo es '{t['documento']}', no '{documento}'.")
    lugar = {n: _columna_de(t["columnas"], n) for n in pedidos}
    if any(i is None for i in lugar.values()):
        raise ToolError(f"No se ubicaron los campos {[n for n, i in lugar.items() if i is None]}.")
    return t, lugar


def _es_de_tipo(c: dict, incluir_tipo: bool) -> bool:
    """Exige que la columna se pueda escribir y dice si es un parámetro de tipo."""
    if not c["editable"]:
        raise ToolError(f"'{c['nombre']}' no se puede escribir: lo calcula Revit, es de solo "
                        "lectura o no es texto, número ni casilla.")
    es_tipo = c["clase"] == "ElementType"
    if es_tipo and not incluir_tipo:
        raise ToolError(f"'{c['nombre']}' es un parámetro de tipo: cambiaría todos los elementos "
                        "de ese tipo en el modelo. Usa incluir_tipo solo si el usuario lo aprueba.")
    return es_tipo


@mcp.tool()
def revit_rellenar_tabla(documento: str, tabla: str, valores: list[Relleno],
                         solo_vacios: bool = False, incluir_tipo: bool = False,
                         huella: str = "", confirmar: bool = False) -> dict:
    """Escribe parámetros en los elementos de una tabla directamente, sin pasar por Excel.
    Por ejemplo: "6. Semana" = "Semana 03" donde "1. Bloque" = "P1". Sirve para columnas de
    la tabla o para otros parámetros de su categoría. Llamar PRIMERO con confirmar=False:
    no escribe nada. Mostrar parámetro, valor anterior, nuevo y cantidad de elementos, y usar
    confirmar=True, con la huella devuelta, solo cuando el usuario lo apruebe. Deja un
    Respaldo_*.xlsx que se revierte con revit_rellenar_desde_excel.

    Args:
        documento: Título del modelo que devuelve revit_estado.
        tabla: Nombre de la tabla: solo se tocan los elementos que ella muestra.
        valores: Parámetro, valor y, opcional, "donde" con las condiciones que se deben
            cumplir a la vez. valor "" vacía un parámetro de texto; SI o NO en casillas.
        solo_vacios: True no toca los elementos que ya tienen dato.
        incluir_tipo: True permite parámetros de tipo, que cambian TODOS los elementos de
            ese tipo en el modelo. Solo si el usuario lo pide.
        huella: La que devolvió la vista previa. Obligatoria al confirmar.
        confirmar: False muestra la vista previa; True escribe.
    """
    if not valores or any(_vacio(v.get("parametro")) or "valor" not in v for v in valores):
        raise ToolError("Cada relleno necesita su parámetro y su valor.")
    pedidos = list(dict.fromkeys(n for v in valores for n in [v["parametro"], *(v.get("donde") or {})]))
    t, lugar = _leer_elementos(documento, tabla, pedidos)
    columnas, cambios, resumen, avisos = t["columnas"], {}, [], []
    for v in valores:
        k, donde = lugar[v["parametro"]], v.get("donde") or {}
        c = columnas[k]
        es_tipo = _es_de_tipo(c, incluir_tipo)
        if _vacio(v["valor"]) and not isinstance(v["valor"], bool):
            if c["tipo"] != "texto":
                raise ToolError(f"'{c['nombre']}': solo se puede vaciar un parámetro de texto.")
            nuevo = ""
        elif isinstance(v["valor"], bool) and c["tipo"] == "sino":
            nuevo = "SI" if v["valor"] else "NO"
        else:
            nuevo = _a_tipo(v["valor"], c["tipo"], c["nombre"])
        alcance = [e for e in t["elementos"]
                   if all(_coincide(e[3][lugar[n]], b) for n, b in donde.items())]
        if not alcance:
            avisos.append(f"Ningún elemento cumple {donde} para '{c['nombre']}'.")
        tocados = defaultdict(set)
        for i, tipo, _, datos in alcance:
            objetivo, antes = tipo if es_tipo else i, datos[k]
            if _mismo(antes, nuevo) or (solo_vacios and not _vacio(antes)):
                continue
            x = cambios.setdefault((objetivo, c["param"]), {
                "id": objetivo, "param": c["param"], "nombre": c["nombre"], "tipo": c["tipo"],
                "antes": antes, "nuevo": nuevo})
            if not _mismo(x["nuevo"], nuevo):
                raise ToolError(f"El {'tipo' if es_tipo else 'elemento'} {objetivo} recibe dos valores "
                                f"distintos en '{c['nombre']}': '{x['nuevo']}' y '{nuevo}'.")
            tocados["" if antes is None else antes].add(objetivo)
        for antes, ids in tocados.items():
            resumen.append({"parametro": c["nombre"], "donde": donde, "antes": antes, "nuevo": nuevo,
                            "tipos" if es_tipo else "elementos": len(ids),
                            "ids": sorted(ids)[:10]})
    if not cambios:
        return {"documento": documento, "aplicado": False, "por_escribir": 0, "avisos": avisos,
                "siguiente_paso": "No hay nada por cambiar."}
    r = _rellenar(documento, list(cambios.values()), resumen, avisos,
                  _ruta_de_tabla(t["tabla"]), huella, confirmar)
    r["tabla"], r["elementos_en_la_tabla"] = t["tabla"], len(t["elementos"])
    return r


class _SinDato(Exception):
    """A la fórmula le falta un dato en ese elemento."""


def _numero(v) -> float:
    if isinstance(v, bool) or not isinstance(v, (int, float)):
        texto = "" if v is None else str(v).strip().replace(",", ".")
        if not texto:
            raise _SinDato("vacío")
        if not re.fullmatch(r"[-+]?\d+(\.\d+)?", texto):
            raise _SinDato(f"'{v}' no es un número")
        return float(texto)
    return float(v)


def _a_texto(v) -> str:
    if v is None or v == "":
        raise _SinDato("vacío")
    return f"{v:.10g}" if isinstance(v, float) else str(v)


FUNCIONES = {
    "abs": (1, 1, lambda a: abs(_numero(a))),
    "redondear": (1, 2, lambda a, n=0: math.copysign(
        math.floor(abs(_numero(a)) * 10 ** int(n) + 0.5 + 1e-9) / 10 ** int(n), _numero(a))),
    "redondear_arriba": (1, 1, lambda a: float(math.ceil(_numero(a) - 1e-9))),
    "minimo": (2, 20, lambda *a: min(_numero(x) for x in a)),
    "maximo": (2, 20, lambda *a: max(_numero(x) for x in a)),
}
OPERACIONES = {
    ast.Add: lambda a, b: _numero(a) + _numero(b), ast.Sub: lambda a, b: _numero(a) - _numero(b),
    ast.Mult: lambda a, b: _numero(a) * _numero(b), ast.Div: lambda a, b: _numero(a) / _numero(b),
    ast.BitAnd: lambda a, b: _a_texto(a) + _a_texto(b),
}
COMPARAR = {
    ast.Eq: lambda a, b: _coincide(a, "" if b is None else str(b)),
    ast.NotEq: lambda a, b: not _coincide(a, "" if b is None else str(b)),
    ast.Lt: lambda a, b: _numero(a) < _numero(b), ast.LtE: lambda a, b: _numero(a) <= _numero(b),
    ast.Gt: lambda a, b: _numero(a) > _numero(b), ast.GtE: lambda a, b: _numero(a) >= _numero(b),
}


def _preparar_formula(formula: str) -> tuple[ast.expr, list[str]]:
    """Convierte la fórmula en un árbol de operaciones permitidas. No ejecuta código."""
    if len(formula) > 1000:
        raise ToolError("La fórmula es demasiado larga.")
    if re.search(r"\b_c\d", re.sub(r'"[^"]*"|\[[^\[\]]*\]', "", formula)):
        raise ToolError("Escribe los campos entre corchetes, por ejemplo [Volume].")
    campos: list[str] = []

    def marcar(m):
        if m.group(1) is None:
            return m.group(0)  # texto entre comillas: se deja igual
        nombre = m.group(1).strip()
        if nombre not in campos:
            campos.append(nombre)
        return f"_c{campos.index(nombre)}"

    limpia = re.sub(r'"[^"]*"|\[([^\[\]]+)\]', marcar, formula.strip().removeprefix("="))
    try:
        arbol = ast.parse(limpia, mode="eval").body
    except (SyntaxError, ValueError, RecursionError) as e:
        raise ToolError(f"No se entiende la fórmula '{formula}'. Ejemplo: [Volume] * 653.90") from e

    def revisar(n):
        if isinstance(n, ast.Constant) and type(n.value) in (int, float, str):
            return
        if isinstance(n, ast.Name) and re.fullmatch(r"_c\d+", n.id):
            return
        if isinstance(n, ast.UnaryOp) and isinstance(n.op, (ast.USub, ast.UAdd)):
            return revisar(n.operand)
        if isinstance(n, ast.BinOp) and type(n.op) in OPERACIONES:
            return revisar(n.left), revisar(n.right)
        if isinstance(n, ast.Compare) and len(n.ops) == 1 and type(n.ops[0]) in COMPARAR:
            return revisar(n.left), revisar(n.comparators[0])
        if isinstance(n, ast.Call) and isinstance(n.func, ast.Name) and not n.keywords:
            nombre, cuantos = n.func.id.lower(), len(n.args)
            minimo, maximo = (3, 3) if nombre == "si" else FUNCIONES.get(nombre, (99, 0))[:2]
            if minimo <= cuantos <= maximo:
                return [revisar(a) for a in n.args]
        raise ToolError(
            f"La fórmula '{formula}' usa algo no permitido. Campos entre corchetes, + - * /, "
            'comparaciones (== != < >), & para unir textos, "texto" entre comillas y las funciones '
            f"si(condición, valor, otro), {', '.join(FUNCIONES)}.")

    revisar(arbol)
    if not campos:
        raise ToolError("La fórmula no usa ningún campo. Escríbelos entre corchetes: [Volume].")
    return arbol, campos


def _calcular(n, datos: list):
    if isinstance(n, ast.Constant):
        return n.value
    if isinstance(n, ast.Name):
        return datos[int(n.id[2:])]
    if isinstance(n, ast.UnaryOp):
        v = _numero(_calcular(n.operand, datos))
        return -v if isinstance(n.op, ast.USub) else v
    if isinstance(n, ast.BinOp):
        return OPERACIONES[type(n.op)](_calcular(n.left, datos), _calcular(n.right, datos))
    if isinstance(n, ast.Compare):
        return COMPARAR[type(n.ops[0])](_calcular(n.left, datos), _calcular(n.comparators[0], datos))
    if n.func.id.lower() == "si":  # solo se calcula la rama que corresponde
        return _calcular(n.args[1 if _calcular(n.args[0], datos) else 2], datos)
    return FUNCIONES[n.func.id.lower()][2](*[_calcular(a, datos) for a in n.args])


@mcp.tool()
def revit_calcular_parametro(documento: str, tabla: str, parametro: str, formula: str,
                             decimales: int | None = None, donde: dict[str, str] | None = None,
                             solo_vacios: bool = False, vacio_es_cero: bool = False,
                             huella: str = "", confirmar: bool = False) -> dict:
    """Calcula una fórmula por elemento y guarda el resultado en un parámetro de instancia que
    ya existe. Por ejemplo: "Costo" = "[Volume] * 653.90". Revit no permite crear desde un
    programa los campos de fórmula de una tabla, así que el resultado es un valor guardado: NO se
    actualiza solo si el modelo cambia y hay que volver a calcular; decirlo al usuario. Llamar
    PRIMERO con confirmar=False, mostrar ejemplos, cantidad y elementos sin calcular, y usar
    confirmar=True, con la huella devuelta, solo cuando el usuario lo apruebe. Deja un
    Respaldo_*.xlsx que se revierte con revit_rellenar_desde_excel.

    Args:
        documento: Título del modelo que devuelve revit_estado.
        tabla: Nombre de la tabla: solo se calculan los elementos que ella muestra.
        parametro: Parámetro de destino. Usar uno numérico si se quiere totalizar en la tabla.
        formula: Campos entre corchetes, + - * / y paréntesis; & une textos; comparaciones y
            si([1. Bloque] == "P1", 10, 20); redondear(x, 2), redondear_arriba, minimo, maximo, abs.
            Los números van en las unidades del proyecto y con punto decimal.
        decimales: Redondeo del resultado, de 0 a 6. Sin indicar, no redondea.
        donde: Limita los elementos: columna y valor exacto; "" busca vacíos.
        solo_vacios: True no toca los elementos que ya tienen dato en el destino.
        vacio_es_cero: True toma como 0 los números vacíos. Sin indicar, ese elemento no se calcula.
        huella: La que devolvió la vista previa. Obligatoria al confirmar.
        confirmar: False muestra la vista previa; True escribe.
    """
    if decimales is not None and not 0 <= decimales <= 6:
        raise ToolError("Los decimales van de 0 a 6.")
    arbol, campos = _preparar_formula(formula)
    donde = donde or {}
    t, lugar = _leer_elementos(documento, tabla, list(dict.fromkeys([parametro, *campos, *donde])))
    columnas = t["columnas"]
    for n in [*campos, *donde]:
        if columnas[lugar[n]]["clase"] not in ("Instance", "ElementType"):
            raise ToolError(f"'{n}' es un campo calculado o combinado de la tabla: no se puede leer "
                            "por elemento. Usa los parámetros de origen.")
    c = columnas[lugar[parametro]]
    _es_de_tipo(c, False)
    if lugar[parametro] in [lugar[n] for n in campos]:
        raise ToolError("El destino no puede estar en su propia fórmula: cada cálculo lo cambiaría otra vez.")
    cambios, avisos, fallas, ejemplos, suma, calculados = [], [], defaultdict(list), [], 0.0, 0
    for i, _, _, datos in t["elementos"]:
        if not all(_coincide(datos[lugar[n]], b) for n, b in donde.items()):
            continue
        antes = datos[lugar[parametro]]
        if solo_vacios and not _vacio(antes):
            continue
        valores = [0 if vacio_es_cero and columnas[lugar[n]]["tipo"] in ("numero", "entero")
                   and datos[lugar[n]] is None else datos[lugar[n]] for n in campos]
        try:
            r = _calcular(arbol, valores)
            if isinstance(r, bool):
                r = "SI" if r else "NO"
            if isinstance(r, (int, float)):
                if not math.isfinite(r):
                    raise _SinDato("resultado fuera de rango")
                if decimales is not None:
                    r = FUNCIONES["redondear"][2](r, decimales)
                nuevo = (f"{r:.{decimales}f}" if decimales is not None else _a_texto(float(r))) \
                    if c["tipo"] == "texto" else _a_tipo(r, c["tipo"], c["nombre"])
            else:
                nuevo = _a_tipo(_a_texto(r), c["tipo"], c["nombre"])
        except _SinDato as e:
            fallas[f"dato {e}" if str(e) == "vacío" else str(e)].append(i)
            continue
        except (ZeroDivisionError, OverflowError):
            fallas["división entre cero o número demasiado grande"].append(i)
            continue
        calculados += 1
        if isinstance(nuevo, (int, float)):
            suma += nuevo
        if len(ejemplos) < 5:
            ejemplos.append({"id": i, **{n: v for n, v in zip(campos, valores)}, "resultado": nuevo})
        if not _mismo(antes, nuevo):
            cambios.append({"id": i, "param": c["param"], "nombre": c["nombre"], "tipo": c["tipo"],
                            "antes": antes, "nuevo": nuevo})
    for motivo, ids in fallas.items():
        avisos.append(f"{len(ids)} elementos sin calcular ({motivo}). IDs: {', '.join(ids[:10])}")
    if c["tipo"] == "texto":
        avisos.append(f"'{c['nombre']}' es de texto: Revit no podrá totalizarlo.")
    extra = {"tabla": t["tabla"], "formula": formula, "elementos_en_la_tabla": len(t["elementos"]),
             "calculados": calculados, "ejemplos": ejemplos}
    if c["tipo"] in ("numero", "entero"):
        extra["suma_de_resultados"] = round(suma, 4)
    if not cambios:
        return {"documento": documento, "aplicado": False, "por_escribir": 0, "avisos": avisos, **extra,
                "siguiente_paso": "No hay nada por cambiar."}
    con_dato = sum(not _vacio(x["antes"]) for x in cambios)
    resumen = [{"parametro": c["nombre"], "elementos": len(cambios), "vacios_que_se_llenan":
                len(cambios) - con_dato, "valores_que_se_reemplazan": con_dato}]
    r = _rellenar(documento, cambios, resumen, avisos, _ruta_de_tabla(t["tabla"]), huella, confirmar)
    r.update(extra)
    return r


# -------------------------------------------------- herramientas de auditoría
@mcp.tool()
def listar_archivos() -> dict:
    """Lista los archivos CSV, TXT y XLSX disponibles en la carpeta autorizada."""
    if not CARPETA.is_dir():
        raise ToolError(f"No existe la carpeta configurada: {CARPETA}")
    archivos = [
        {"archivo": p.relative_to(CARPETA).as_posix(), "kb": round(p.stat().st_size / 1024, 1)}
        for p in sorted(CARPETA.rglob("*"))
        if p.is_file() and p.suffix.lower() in EXTENSIONES and not p.name.startswith("~$")
    ]
    return {"carpeta": str(CARPETA), "cantidad": len(archivos), "archivos": archivos[:500]}


@mcp.tool()
def describir_tabla(archivo: str, hoja: str = "") -> dict:
    """Muestra columnas, porcentaje de llenado y ejemplos. Usar SIEMPRE antes de
    auditar o metrar, para no suponer nombres de columnas.

    Args:
        archivo: Ruta tal como la devuelve listar_archivos.
        hoja: Hoja del XLSX. Vacío usa la primera.
    """
    columnas, filas, hoja = _leer(archivo, hoja)
    detalle = []
    for c in columnas:
        llenos = [str(f[c]).strip() for f in filas if not _vacio(f[c])]
        detalle.append({
            "columna": c,
            "llenado_pct": round(100 * len(llenos) / len(filas), 1) if filas else 0,
            "valores_distintos": len(set(llenos)),
            "ejemplos": list(dict.fromkeys(llenos))[:3],
        })
    return {"archivo": archivo, "hoja": hoja, "filas": len(filas), "columnas": detalle}


@mcp.tool()
def auditar_parametros(
    archivo: str, columna_id: str, parametros: list[str], hoja: str = "",
    filtro_columna: str = "", filtro_valor: str = "",
) -> dict:
    """Busca parámetros vacíos y devuelve los IDs de Revit de cada hallazgo.

    Args:
        archivo: Ruta tal como la devuelve listar_archivos.
        columna_id: Columna con el ID de elemento de Revit.
        parametros: Columnas que deben estar llenas.
        hoja: Hoja del XLSX. Vacío usa la primera.
        filtro_columna: Columna para acotar el alcance (opcional).
        filtro_valor: Valor exacto que debe tener filtro_columna.
    """
    if not parametros:
        raise ToolError("Indica al menos un parámetro por auditar.")
    columnas, filas, _ = _leer(archivo, hoja)
    _exigir(columnas, [columna_id, *parametros] + ([filtro_columna] if filtro_columna else []))
    filas, exclusiones = _alcance(filas, columna_id)
    if filtro_columna:
        antes = len(filas)
        filas = [f for f in filas if _id(f[filtro_columna]) == filtro_valor.strip()]
        exclusiones["fuera_del_filtro"] = antes - len(filas)
    if not filas:
        raise ToolError("Ningún elemento cumple el alcance. Revisa el filtro y la columna de ID.")
    hallazgos, incompletos = [], set()
    for p in parametros:
        ids = list(dict.fromkeys(_id(f[columna_id]) for f in filas if _vacio(f[p])))
        incompletos.update(ids)
        hallazgos.append({"parametro": p, "elementos_vacios": len(ids), "ids": ids[:MAX_IDS],
                          "lista_recortada": len(ids) > MAX_IDS})
    total = len({_id(f[columna_id]) for f in filas})
    return {
        "alcance": f"{filtro_columna} = {filtro_valor}" if filtro_columna else "Todo el archivo",
        "elementos_auditados": total,
        "elementos_completos": total - len(incompletos),
        "criterio": "Vacío = celda sin valor o solo con espacios. No valida si el valor es correcto.",
        "hallazgos": sorted(hallazgos, key=lambda h: -h["elementos_vacios"]),
        "exclusiones": exclusiones,
    }


@mcp.tool()
def buscar_duplicados(archivo: str, columnas_clave: list[str], columna_id: str = "", hoja: str = "") -> dict:
    """Busca filas que repiten la misma combinación de valores.

    Args:
        archivo: Ruta tal como la devuelve listar_archivos.
        columnas_clave: Columnas que juntas deberían ser únicas, por ejemplo el ID.
        columna_id: Columna con el ID de Revit para ubicar los hallazgos (opcional).
        hoja: Hoja del XLSX. Vacío usa la primera.
    """
    if not columnas_clave:
        raise ToolError("Indica al menos una columna clave.")
    columnas, filas, _ = _leer(archivo, hoja)
    _exigir(columnas, columnas_clave + ([columna_id] if columna_id else []))
    filas, exclusiones = _alcance(filas, columna_id)
    grupos = defaultdict(list)
    for f in filas:
        clave = tuple(_id(f[c]) for c in columnas_clave)
        if any(clave):
            grupos[clave].append(f)
    repetidos = sorted((g for g in grupos.items() if len(g[1]) > 1), key=lambda g: -len(g[1]))
    return {
        "filas_revisadas": len(filas),
        "grupos_repetidos": len(repetidos),
        "filas_sobrantes": sum(len(g) - 1 for _, g in repetidos),
        "criterio": f"Coincidencia exacta en {columnas_clave}; se omiten claves totalmente vacías.",
        "detalle": [{
            "clave": dict(zip(columnas_clave, k)), "repeticiones": len(g),
            "filas": [f["__fila"] for f in g][:MAX_IDS],
            "ids": [_id(f[columna_id]) for f in g][:MAX_IDS] if columna_id else [],
        } for k, g in repetidos[:MAX_IDS]],
        "exclusiones": exclusiones,
    }


@mcp.tool()
def resumir_metrado(
    archivo: str, columna_cantidad: str, agrupar_por: list[str], columna_id: str,
    columna_id_madre: str = "", hoja: str = "", separador_decimal: str = "auto",
) -> dict:
    """Suma un metrado por grupos (nivel, sector, partida). Antes de sumar descarta
    IDs repetidos y piezas madre cuyas piezas hijas ya están en la tabla.

    Args:
        archivo: Ruta tal como la devuelve listar_archivos.
        columna_cantidad: Columna por sumar (volumen, área, longitud).
        agrupar_por: Columnas de agrupación, por ejemplo Nivel y Sector.
        columna_id: Columna con el ID de elemento de Revit.
        columna_id_madre: Columna donde cada pieza indica el ID del que proviene (opcional).
        hoja: Hoja del XLSX. Vacío usa la primera.
        separador_decimal: 'auto', '.' o ','.
    """
    columnas, filas, _ = _leer(archivo, hoja)
    _exigir(columnas, [columna_cantidad, columna_id, *agrupar_por]
            + ([columna_id_madre] if columna_id_madre else []))
    filas, exclusiones = _alcance(filas, columna_id)
    valores = _numeros([f[columna_cantidad] for f in filas], separador_decimal)

    # Un ID repetido con cantidades distintas no se puede resolver solo
    por_id = defaultdict(set)
    for f, v in zip(filas, valores):
        por_id[_id(f[columna_id])].add(v)
    conflicto = [i for i, vs in por_id.items() if len(vs) > 1]
    madres = set()
    if columna_id_madre:
        madres = {_id(f[columna_id_madre]) for f in filas
                  if _id(f[columna_id_madre]) and _id(f[columna_id_madre]) != _id(f[columna_id])}

    vistos, grupos, conteo = set(), defaultdict(float), Counter()
    repetidas, madres_fuera, no_num, total = [], [], [], 0.0
    unidades = set()
    for f, v in zip(filas, valores):
        i = _id(f[columna_id])
        if i in madres:
            madres_fuera.append(i)
        elif i in vistos:
            repetidas.append(i)
        elif v is None:
            vistos.add(i)
            no_num.append(i)
        else:
            vistos.add(i)
            clave = tuple(_id(f[c]) or "(vacío)" for c in agrupar_por)
            grupos[clave] += v
            conteo[clave] += 1
            total += v
            if isinstance(f[columna_cantidad], str):
                u = re.sub(r"^[-+\d.,\s]+", "", f[columna_cantidad]).strip()
                unidades.add(u or "(sin unidad)")
    if len(unidades) > 1:
        raise ToolError(f"La columna mezcla unidades {sorted(unidades)}. No se sumó nada.")
    suma = sum(grupos.values())
    avisos = []
    if conflicto:
        avisos.append("Hay IDs repetidos con cantidades distintas: se sumó solo la primera "
                      "fila de cada uno. Revísalos antes de usar el total.")
    if no_num:
        avisos.append("Hay elementos sin cantidad numérica: no están en el total.")
    if not columna_id_madre:
        avisos.append("No se indicó columna_id_madre: no se verificaron piezas madre.")
    return {
        "total": round(total, 4),
        "unidad": next(iter(unidades), "no indicada en la tabla"),
        "elementos_sumados": sum(conteo.values()),
        "cuadra": abs(suma - total) < 1e-6
        and len(filas) == sum(conteo.values()) + len(repetidas) + len(madres_fuera) + len(no_num),
        "grupos": [{**dict(zip(agrupar_por, k)), "cantidad": round(v, 4), "elementos": conteo[k]}
                   for k, v in sorted(grupos.items())],
        "avisos": avisos,
        "exclusiones": {
            **exclusiones,
            "filas_con_id_repetido": len(repetidas), "ids_repetidos": repetidas[:MAX_IDS],
            "ids_repetidos_con_cantidad_distinta": conflicto[:MAX_IDS],
            "piezas_madre": len(madres_fuera), "ids_piezas_madre": madres_fuera[:MAX_IDS],
            "sin_cantidad": len(no_num), "ids_sin_cantidad": no_num[:MAX_IDS],
        },
    }


if __name__ == "__main__":
    mcp.run(transport="stdio")
