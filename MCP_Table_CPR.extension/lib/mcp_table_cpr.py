# -*- coding: utf-8 -*-
"""Parte de MCP_Table_CPR que corre DENTRO de Revit (pyRevit).
Compatible con IronPython 2.7 y 3.4, y con Revit 2024 a 2027.
Elaborado por: Ing. Carlos Alberto Caparo Challco
Copyright (C) 2026 Carlos Alberto Caparo Challco. Licencia GPL v3: ver LICENSE.

Recibe pedidos del servidor MCP por HTTP local. Solo crea, modifica,
renombra y elimina tablas de planificación, y escribe parámetros de elementos cuando el
usuario aprueba un Excel completado. Nunca borra elementos del modelo.
"""
from __future__ import unicode_literals

import io
import os.path as op

from pyrevit import DB, routes

try:
    TEXTO = unicode  # IronPython 2.7
except NameError:
    TEXTO = str  # IronPython 3.4

ARCHIVO_CLAVE = op.join(op.expanduser("~"), ".mcp_table_cpr", "clave.txt")
VERSIONES = ("2024", "2025", "2026", "2027")
CONDICIONES = {
    "igual": "Equal", "distinto": "NotEqual",
    "contiene": "Contains", "no_contiene": "NotContains",
    "empieza_con": "BeginsWith", "termina_con": "EndsWith",
    "mayor": "GreaterThan", "mayor_o_igual": "GreaterThanOrEqual",
    "menor": "LessThan", "menor_o_igual": "LessThanOrEqual",
    "con_valor": "HasValue", "sin_valor": "HasNoValue",
}


class Aviso(Exception):
    """Error explicable al usuario."""


# ------------------------------------------------------------- utilidades
def _escapar(dato):
    """Deja solo ASCII: así tildes y m3 llegan bien en cualquier versión."""
    if dato is None or isinstance(dato, (bool, int, float)):
        return dato
    if isinstance(dato, dict):
        return dict((k, _escapar(v)) for k, v in dato.items())
    if isinstance(dato, (list, tuple)):
        return [_escapar(v) for v in dato]
    return "".join(
        c if ord(c) < 128 and c != "\\" else "\\u%04x" % ord(c) for c in TEXTO(dato))


def _id(element_id):
    try:
        return TEXTO(element_id.Value)  # Revit 2024 en adelante
    except AttributeError:
        return TEXTO(element_id.IntegerValue)


def _norm(texto):
    return " ".join(TEXTO(texto).lower().split())


def _parecidos(buscado, nombres):
    partes = [p for p in _norm(buscado).split() if len(p) > 2] or [_norm(buscado)]
    lista = [n for n in nombres if any(p[:5] in _norm(n) for p in partes)]
    return "; ".join(sorted(set(lista))[:15]) or "ninguno"


def _tablas(doc):
    salida = []
    for v in DB.FilteredElementCollector(doc).OfClass(DB.ViewSchedule):
        if not (v.IsTemplate or v.IsTitleblockRevisionSchedule or v.IsInternalKeynoteSchedule):
            salida.append(v)
    return sorted(salida, key=lambda v: _norm(v.Name))


def _categorias(doc, materiales):
    if materiales:
        ids = DB.ViewSchedule.GetValidCategoriesForMaterialTakeoff()
    else:
        ids = DB.ViewSchedule.GetValidCategoriesForSchedule()
    salida = {}
    for i in ids:
        cat = DB.Category.GetCategory(doc, i)
        if cat is not None:
            salida[cat.Name] = i
    return salida


def _categoria(doc, nombre, materiales):
    todas = _categorias(doc, materiales)
    for n, i in todas.items():
        if _norm(n) == _norm(nombre):
            return n, i
    raise Aviso("No existe la categoría '%s'. Parecidas: %s" % (nombre, _parecidos(nombre, todas)))


def _nueva(doc, cat_id, materiales):
    if materiales:
        return DB.ViewSchedule.CreateMaterialTakeoff(doc, cat_id)
    return DB.ViewSchedule.CreateSchedule(doc, cat_id)


def _disponibles(doc, definicion):
    """Nombre de campo -> lista de campos (puede haber nombres repetidos)."""
    salida = {}
    for sf in definicion.GetSchedulableFields():
        salida.setdefault(TEXTO(sf.GetName(doc)), []).append(sf)
    for lista in salida.values():  # el de Project Information, siempre al final
        lista.sort(key=lambda sf: TEXTO(sf.FieldType) == "ProjectInfo")
    return salida


def _avisar_repetidos(nombre, opciones, avisos):
    """Avisa solo si son parámetros distintos, no el mismo ofrecido dos veces."""
    ids = set(_id(o.ParameterId) for o in opciones)
    if len(ids) > 1:
        avisos.append("Hay %d parámetros distintos llamados '%s'; se usó el de ID %s."
                      % (len(ids), nombre, _id(opciones[0].ParameterId)))


def _revisar_clasificacion(campos):
    if len(campos) > 4:
        raise Aviso("Revit admite 4 campos de clasificación como máximo y se pidieron %d."
                    % len(campos))


def _elegir(pedido, disponibles):
    """Nombre real del campo pedido y sus parecidos (distintos solo en mayúsculas o espacios).

    Manda el nombre exacto. Sin él, solo se acepta si hay un único parecido.
    """
    iguales = sorted(n for n in disponibles if _norm(n) == _norm(pedido))
    if pedido in iguales:
        return pedido, [n for n in iguales if n != pedido]
    if len(iguales) > 1:
        raise Aviso("'%s' es ambiguo. Escribe el nombre exacto: %s"
                    % (pedido, " o ".join("'%s'" % n for n in iguales)))
    return (iguales[0] if iguales else None), []


def _visibles(definicion):
    campos = [definicion.GetField(i) for i in range(definicion.GetFieldCount())]
    return [c for c in campos if not c.IsHidden]


def _ultima_de_encabezados(filas, titulos):
    """Índice de la última fila de encabezados (con grupos puede haber varias). None si no hay."""
    vistos = [False] * len(titulos)
    for n, fila in enumerate(filas[:6]):
        if len(fila) != len(titulos):
            return None
        for c, texto in enumerate(fila):
            vistos[c] = vistos[c] or texto == titulos[c]
        if all(vistos):
            return n
    return None


def _filas(tabla):
    """Encabezados y celdas de la tabla, tal como se ven en Revit."""
    definicion = tabla.Definition
    campos = _visibles(definicion)
    encabezados = [TEXTO(c.ColumnHeading) for c in campos]
    seccion = tabla.GetTableData().GetSectionData(DB.SectionType.Body)
    filas = []
    for f in range(seccion.NumberOfRows):
        filas.append([TEXTO(tabla.GetCellText(DB.SectionType.Body, f, c))
                      for c in range(seccion.NumberOfColumns)])
    if definicion.ShowHeaders:
        n = _ultima_de_encabezados(filas, encabezados)
        if n is not None:
            filas = filas[n + 1:]
    filas = [f for f in filas if any(c.strip() for c in f)]
    return encabezados, [bool(c.CanTotal()) for c in campos], filas


def _params(elemento):
    return dict((_id(p.Id), p) for p in elemento.Parameters) if elemento is not None else {}


def _valor(p):
    if p is None or not p.HasValue:
        return None
    return p.AsString() if p.StorageType == DB.StorageType.String else p.AsValueString()


def _exacto(p):
    """Como _valor, pero los decimales van sin redondear: al sumar miles de elementos el
    redondeo visible altera el total."""
    if p is not None and p.HasValue and p.StorageType == DB.StorageType.Double:
        return _crudo(p)[1]
    return _valor(p)


def _detallada(doc, tabla, n_clave):
    """Filas de la tabla con un elemento por fila, más su columna de ID.

    Trabaja sobre una copia temporal que siempre se revierte: la tabla original
    no se toca. Devuelve [(id, celdas visibles)].
    """
    t = DB.Transaction(doc, "MCP_Table_CPR: leer detalle")
    t.Start()
    try:
        copia = doc.GetElement(tabla.Duplicate(DB.ViewDuplicateOption.Duplicate))
        copia.ViewTemplateId = DB.ElementId.InvalidElementId
        d = copia.Definition
        todos = [d.GetField(i) for i in range(d.GetFieldCount())]
        visibles = [n for n, c in enumerate(todos) if not c.IsHidden]
        todos[n_clave].IsHidden = False
        for i in range(d.GetSortGroupFieldCount()):
            g = d.GetSortGroupField(i)
            g.ShowHeader = g.ShowFooter = g.ShowBlankLine = False
            d.SetSortGroupField(i, g)
        d.IsItemized = True
        d.ShowGrandTotal = False
        d.ShowHeaders = False
        if d.IncludeLinkedFiles:
            d.IncludeLinkedFiles = False
        doc.Regenerate()
        copia.RefreshData()
        filas = _filas(copia)[2]
        columnas = sorted(set(visibles + [n_clave]))
        return [(f[columnas.index(n_clave)].strip(), [f[columnas.index(n)] for n in visibles])
                for f in filas]
    finally:
        t.RollBack()


def _cumple(doc, f, clase, p):
    """Evalúa un filtro de tabla sobre un parámetro. None si no se sabe evaluar."""
    tipo = TEXTO(f.FilterType)
    if tipo in ("HasValue", "HasNoValue"):
        lleno = p is not None and p.HasValue and _valor(p) not in (None, "")
        return lleno == (tipo == "HasValue")
    if clase not in ("Instance", "ElementType"):
        return None
    if f.IsStringValue:
        a, b = _norm(_valor(p) or ""), _norm(f.GetStringValue())
        if tipo == "GreaterThan" and not b:  # así se guarda "con valor" en un texto
            return a != ""
        return {"Equal": a == b, "NotEqual": a != b, "Contains": b in a, "NotContains": b not in a,
                "BeginsWith": a.startswith(b), "NotBeginsWith": not a.startswith(b),
                "EndsWith": a.endswith(b), "NotEndsWith": not a.endswith(b)}.get(tipo)
    if p is None or not p.HasValue:
        return tipo == "NotEqual"
    if f.IsElementIdValue and p.StorageType == DB.StorageType.ElementId:
        a, b = _id(p.AsElementId()), _id(f.GetElementIdValue())
        return {"Equal": a == b, "NotEqual": a != b}.get(tipo)
    if f.IsDoubleValue and p.StorageType == DB.StorageType.Double:
        a, b = p.AsDouble(), f.GetDoubleValue()
        igual = abs(a - b) <= 1e-9 * max(1.0, abs(b))
    elif f.IsIntegerValue and p.StorageType == DB.StorageType.Integer:
        a, b = p.AsInteger(), f.GetIntegerValue()
        igual = a == b
    else:
        return None
    return {"Equal": igual, "NotEqual": not igual, "GreaterThan": a > b and not igual,
            "GreaterThanOrEqual": a > b or igual, "LessThan": a < b and not igual,
            "LessThanOrEqual": a < b or igual}.get(tipo)


def _ids_por_filtros(doc, tabla):
    """ID de los elementos que cumplen los filtros, solo si la cantidad coincide con las
    filas de la tabla detallada. None si no se puede asegurar."""
    d = tabla.Definition
    if d.IsMaterialTakeoff or d.IsKeySchedule or d.GetFieldCount() == 0:
        return None
    filtros = [(f, d.GetField(f.FieldId)) for f in d.GetFilters()]
    ids = set()
    for e in DB.FilteredElementCollector(doc, tabla.Id).WhereElementIsNotElementType():
        propios, del_tipo = _params(e), _params(doc.GetElement(e.GetTypeId()))
        entra = True
        for f, c in filtros:
            clase = TEXTO(c.FieldType)
            r = _cumple(doc, f, clase, (propios if clase == "Instance" else del_tipo).get(
                _id(c.ParameterId)))
            if r is None:
                return None
            entra = entra and r
        if entra:
            ids.add(_id(e.Id))
    try:
        filas = len(_detallada(doc, tabla, 0))
    except Exception:
        return None
    return ids if filas == len(ids) else None


def _elementos(doc, tabla):
    """Una fila por elemento, con su ID. Sirve para auditar y ubicar en Revit.

    El colector de Revit puede devolver elementos que la tabla filtra, y los campos
    calculados no existen como parámetro. Por eso se contrasta con la tabla detallada,
    emparejando por la columna que guarda el ID del propio elemento.
    """
    d = tabla.Definition
    todos = [d.GetField(i) for i in range(d.GetFieldCount())]
    campos = _visibles(d)
    regular = [TEXTO(c.FieldType) in ("Instance", "ElementType", "Count") for c in campos]
    datos, claves = [], dict((n, {}) for n, c in enumerate(todos)
                             if TEXTO(c.FieldType) == "Instance")
    for e in DB.FilteredElementCollector(doc, tabla.Id).WhereElementIsNotElementType():
        propios, del_tipo = _params(e), _params(doc.GetElement(e.GetTypeId()))
        fila = [_id(e.Id), e.Category.Name if e.Category else ""]
        for c in campos:
            clase, valor = TEXTO(c.FieldType), None
            if clase == "Count":
                valor = "1"
            elif clase in ("Instance", "ElementType"):
                valor = _exacto((propios if clase == "Instance" else del_tipo).get(_id(c.ParameterId)))
            fila.append(valor)
        for n in claves:
            v = _valor(propios.get(_id(todos[n].ParameterId)))
            if v and v.strip():
                claves[n].setdefault(v.strip(), []).append(fila[0])
        datos.append(fila)

    calculados = [TEXTO(c.ColumnHeading) for c, r in zip(campos, regular) if not r]
    if not datos:
        return [], [], []

    # Un ID solo es confiable si lo lleva un único elemento y es el suyo
    buenos = dict((n, set(v for v, ids in usos.items() if ids == [v]))
                  for n, usos in claves.items())
    n_clave = max(buenos, key=lambda n: len(buenos[n])) if buenos else None
    if n_clave is None or not buenos[n_clave]:
        ids = _ids_por_filtros(doc, tabla)
        if ids is not None:
            return [f for f in datos if f[0] in ids], calculados, []
        return datos, calculados, [
            "Hoja IDs SIN VERIFICAR contra la tabla: no tiene una columna con el ID del "
            "elemento. Puede incluir elementos que la tabla filtra."]
    try:
        detalle = _detallada(doc, tabla, n_clave)
    except Exception as e:
        return datos, calculados, [
            "Hoja IDs SIN VERIFICAR contra la tabla (%s). Puede incluir elementos que "
            "la tabla filtra." % TEXTO(e)]

    por_id = {}
    sin_ubicar = 0
    for i, celdas in detalle:
        if i in buenos[n_clave]:
            por_id.setdefault(i, []).append(celdas)
        else:
            sin_ubicar += 1

    # Si coinciden en cantidad, la tabla no filtra nada: se conservan todos
    completa = len(detalle) == len(datos) and all(len(v) == 1 for v in por_id.values())
    filas, dudosos, varias = [], [], 0
    for fila in datos:
        celdas = por_id.get(fila[0])
        if celdas is None:
            if fila[0] not in buenos[n_clave]:
                dudosos.append(fila[0])
            if completa:
                filas.append(fila)
            continue
        if len(celdas) > 1:
            varias += 1
        else:
            for c, es_regular in enumerate(regular):
                if not es_regular:
                    fila[c + 2] = celdas[0][c]
        filas.append(fila)

    avisos = []
    if len(datos) != len(filas):
        avisos.append("%d elementos descartados de la hoja IDs: no se ubicaron en la tabla."
                      % (len(datos) - len(filas)))
    if sin_ubicar:
        avisos.append("%d filas de la tabla con el ID de elemento vacío, repetido o "
                      "desactualizado: %s. IDs por revisar: %s"
                      % (sin_ubicar, "van sin campos calculados" if completa
                         else "NO están en la hoja IDs", ", ".join(dudosos[:50]) or "ninguno"))
    if varias:
        avisos.append("%d elementos ocupan varias filas en la tabla (p. ej. una por material): "
                      "sus campos calculados van vacíos." % varias)
    sin_dato = [TEXTO(c.ColumnHeading) for n, c in enumerate(campos)
                if not regular[n] and filas and not any(f[n + 2] for f in filas)]
    return filas, sin_dato, avisos


# --------------------------------------------------------------- acciones
def estado(doc, args):
    return {"documento": doc.Title, "revit": doc.Application.VersionNumber,
            "vista_activa": doc.ActiveView.Name if doc.ActiveView else "",
            "tablas": len(_tablas(doc))}


def listar(doc, args):
    return {"documento": doc.Title, "tablas": [
        {"nombre": v.Name, "id": _id(v.Id),
         "campos": [TEXTO(c.ColumnHeading) for c in _visibles(v.Definition)]}
        for v in _tablas(doc)]}


def campos(doc, args):
    """Crea una tabla temporal para leer los campos y la revierte."""
    materiales = bool(args.get("de_materiales"))
    if not args.get("categoria"):
        return {"documento": doc.Title, "categorias": sorted(_categorias(doc, materiales))}
    nombre, cat_id = _categoria(doc, args["categoria"], materiales)
    t = DB.Transaction(doc, "MCP_Table_CPR: leer campos")
    t.Start()
    try:
        disponibles = _disponibles(doc, _nueva(doc, cat_id, materiales).Definition)
        return {"documento": doc.Title, "categoria": nombre, "campos": sorted(disponibles),
                "campos_con_nombre_repetido": sorted(
                    n for n, l in disponibles.items() if len(l) > 1)}
    finally:
        t.RollBack()


def _numero_interno(doc, campo, texto):
    """Número en las unidades del proyecto -> unidades internas de Revit."""
    try:
        numero = float(texto.replace(",", "."))
        int(numero)  # descarta "nan" e "inf"
    except (ValueError, OverflowError):
        return None
    spec = campo.GetSpecTypeId()
    if DB.UnitUtils.IsMeasurableSpec(spec):
        unidad = doc.GetUnits().GetFormatOptions(spec).GetUnitTypeId()
        numero = DB.UnitUtils.ConvertToInternalUnits(numero, unidad)
    return numero


def _filtrar(doc, definicion, campo, f):
    condicion = CONDICIONES.get(_norm(f.get("condicion", "igual")).replace(" ", "_"))
    if condicion is None:
        raise Aviso("Condición no válida: '%s'. Usa: %s."
                    % (f.get("condicion"), ", ".join(sorted(CONDICIONES))))
    tipo = getattr(DB.ScheduleFilterType, condicion, None)
    if tipo is None:
        raise Aviso("Esta versión de Revit no admite la condición '%s'." % f["condicion"])
    if condicion == "HasValue" and definicion.CanFilterBySubstring(campo.FieldId):
        # Un texto borrado queda como "" y para Revit "tiene valor": mayor que "" lo descarta
        try:
            definicion.AddFilter(DB.ScheduleFilter(
                campo.FieldId, DB.ScheduleFilterType.GreaterThan, ""))
            return
        except Exception:
            pass  # no es un campo de texto
    if condicion in ("HasValue", "HasNoValue"):
        try:
            definicion.AddFilter(DB.ScheduleFilter(campo.FieldId, tipo))
            return
        except Exception:
            raise Aviso("Revit no permite filtrar '%s' con esa condición." % f["campo"])
    valor = TEXTO(f.get("valor") or "").strip()
    if not valor:
        raise Aviso("Falta el valor del filtro de '%s'." % f["campo"])
    if condicion in ("Contains", "NotContains", "BeginsWith", "EndsWith"):
        if not definicion.CanFilterBySubstring(campo.FieldId):
            raise Aviso("Revit no permite filtrar '%s' con esa condición." % f["campo"])
        candidatos = [valor]
    else:
        if not definicion.CanFilterByValue(campo.FieldId):
            raise Aviso("Revit no permite filtrar '%s' con esa condición." % f["campo"])
        candidatos = [n.Id for n in DB.FilteredElementCollector(doc).OfClass(DB.Level)
                      if _norm(n.Name) == _norm(valor)][:1]
        if condicion in ("Equal", "NotEqual"):
            candidatos.append(valor)
        numero = _numero_interno(doc, campo, valor)
        if numero is not None:
            candidatos.append(numero)
            if numero == int(numero):
                candidatos.append(int(numero))
        if valor not in candidatos:
            candidatos.append(valor)  # mayor o menor en un campo de texto
    # El tipo de dato lo decide el campo: Revit rechaza los que no corresponden
    for dato in candidatos:
        try:
            definicion.AddFilter(DB.ScheduleFilter(campo.FieldId, tipo, dato))
            return
        except Exception:
            continue
    raise Aviso("No se pudo filtrar '%s' con '%s' y el valor '%s'."
                % (f["campo"], f.get("condicion", "igual"), valor))


def _buscar(doc, nombre):
    todas = _tablas(doc)
    for v in todas:
        if _norm(v.Name) == _norm(nombre):
            return v
    raise Aviso("No existe la tabla '%s'. Parecidas: %s"
                % (nombre, _parecidos(nombre, [v.Name for v in todas])))


def _copiar(doc, base):
    """Duplica una tabla con su cabecera, logo, campos calculados y parámetros."""
    tabla = doc.GetElement(base.Duplicate(DB.ViewDuplicateOption.Duplicate))
    if tabla.ViewTemplateId != DB.ElementId.InvalidElementId:
        tabla.ViewTemplateId = DB.ElementId.InvalidElementId
    return tabla


def _ordenar_campos(d, primeros):
    """Pone los campos pedidos en su orden y el resto detrás."""
    from System.Collections.Generic import List
    ids = [d.GetField(i).FieldId for i in range(d.GetFieldCount())]
    puestos = [i.IntegerValue for i in primeros]
    lista = List[DB.ScheduleFieldId]()
    for i in primeros + [x for x in ids if x.IntegerValue not in puestos]:
        lista.Add(i)
    d.SetFieldOrder(lista)


def _textos_fijos(tabla):
    """Textos escritos a mano en la cabecera: se copian tal cual de la tabla base."""
    seccion = tabla.GetTableData().GetSectionData(DB.SectionType.Header)
    textos = []
    if seccion is None or seccion.HideSection:
        return textos
    for f in range(seccion.FirstRowNumber, seccion.LastRowNumber + 1):
        for c in range(seccion.FirstColumnNumber, seccion.LastColumnNumber + 1):
            if seccion.GetCellType(f, c) == DB.CellType.Text:
                texto = TEXTO(tabla.GetCellText(DB.SectionType.Header, f, c)).strip()
                if texto and texto not in textos:
                    textos.append(texto)
    return textos


def _parametros_vista(tabla):
    """Parámetros de texto propios del proyecto: definen el lugar en el Project Browser."""
    salida = {}
    for p in tabla.Parameters:
        if p.StorageType == DB.StorageType.String and int(_id(p.Id)) > 0 and p.HasValue \
                and p.AsString():
            salida[p.Definition.Name] = p.AsString()
    return salida


def _poner_parametros(tabla, valores):
    for nombre, valor in valores.items():
        opciones = [p for p in tabla.Parameters if p.Definition.Name == nombre]
        if not opciones:
            raise Aviso("La tabla no tiene el parámetro '%s'." % nombre)
        validos = [p for p in opciones
                   if p.StorageType == DB.StorageType.String and not p.IsReadOnly]
        if len(validos) != 1:
            raise Aviso("No se puede escribir '%s': no es de texto, es de solo lectura o "
                        "está repetido." % nombre)
        validos[0].Set(TEXTO(valor))


def crear(doc, args):
    if doc.Title != args.get("documento"):
        raise Aviso("El modelo activo es '%s', no '%s'. No se creó nada."
                    % (doc.Title, args.get("documento")))
    if doc.IsReadOnly:
        raise Aviso("El modelo está abierto en solo lectura.")
    nombre, pedidos = args["nombre"].strip(), args.get("campos") or []
    base = _buscar(doc, args["tabla_base"]) if args.get("tabla_base") else None
    if not nombre or not (pedidos or base):
        raise Aviso("Indica un nombre de tabla y al menos un campo o una tabla base.")
    if any(_norm(v.Name) == _norm(nombre) for v in _tablas(doc)):
        raise Aviso("Ya existe una tabla llamada '%s'. Usa otro nombre." % nombre)
    materiales = bool(args.get("de_materiales"))
    if base is None:
        cat, cat_id = _categoria(doc, args["categoria"], materiales)
    else:
        cat_base = DB.Category.GetCategory(doc, base.Definition.CategoryId)
        cat = cat_base.Name if cat_base is not None else "Multicategoría"
        if args.get("categoria") and _norm(args["categoria"]) != _norm(cat):
            raise Aviso("La tabla base es de %s, no de %s. Revit no permite cambiar la "
                        "categoría al duplicar." % (cat, args["categoria"]))
        if materiales and not base.Definition.IsMaterialTakeoff:
            raise Aviso("La tabla base no es un cómputo de materiales.")
    confirmar, avisos = args.get("confirmar") is True, []

    t = DB.Transaction(doc, "MCP_Table_CPR: crear tabla")
    t.Start()
    try:
        tabla = _copiar(doc, base) if base else _nueva(doc, cat_id, materiales)
        tabla.Name = nombre
        d = tabla.Definition
        if base is None:
            d.ClearFields()
        disponibles = _disponibles(doc, d)
        agregados, existentes = {}, {}
        for i in range(d.GetFieldCount()) if base else []:
            existentes.setdefault(TEXTO(d.GetField(i).GetName()), d.GetField(i))
        for n in existentes:
            disponibles.setdefault(n, [])  # campos calculados de la tabla base
        visibles_base = len(_visibles(d)) if base else 0
        if base and not pedidos:
            agregados.update(existentes)  # hereda las columnas de la base
        if base and args.get("filtros") is not None:
            d.ClearFilters()
        elif base and d.GetFilterCount():
            avisos.append("Sin filtros en el pedido: se heredan los de la tabla base.")
        if base and args.get("ordenar_por"):
            d.ClearSortGroupFields()

        def campo(pedido, oculto):
            clave, parecidos = _elegir(pedido, disponibles)
            if clave in agregados:
                return agregados[clave]
            if clave is None:
                raise Aviso("La categoría %s no tiene el campo '%s'. Parecidos: %s"
                            % (cat, pedido, _parecidos(pedido, disponibles)))
            if parecidos:
                avisos.append("Se usó el campo '%s'. También existe: %s."
                              % (clave, ", ".join("'%s'" % n for n in parecidos)))
            if clave in existentes:
                c = agregados[clave] = existentes[clave]
                c.IsHidden = oculto
                return c
            opciones = disponibles[clave]
            _avisar_repetidos(pedido, opciones, avisos)
            c = d.AddField(opciones[0])
            c.IsHidden = oculto
            agregados[clave] = c
            return c

        for p in pedidos:
            campo(p, False)
        for f in args.get("filtros") or []:
            _filtrar(doc, d, campo(f["campo"], True), f)
        _revisar_clasificacion(args.get("ordenar_por") or [])
        for p in args.get("ordenar_por") or []:
            d.AddSortGroupField(DB.ScheduleSortGroupField(campo(p, True).FieldId))
        totales = args.get("totales") or []
        for p in totales:
            if pedidos and _elegir(p, disponibles)[0] not in [
                    _elegir(x, disponibles)[0] for x in pedidos]:
                raise Aviso("Para totalizar '%s' debe estar en campos." % p)
            c = campo(p, False)
            if not c.CanTotal():
                raise Aviso("Revit no permite totalizar '%s'." % p)
            c.DisplayType = DB.ScheduleFieldDisplayType.Totals
        for p in args.get("ocultos") or []:
            campo(p, True).IsHidden = True
        for p, titulo in (args.get("encabezados") or {}).items():
            clave = _elegir(p, disponibles)[0]
            if clave not in agregados:
                raise Aviso("Hay un encabezado para '%s', que no está en los campos." % p)
            if titulo.strip():
                agregados[clave].ColumnHeading = titulo.strip()
        if base and pedidos:
            # Lo no pedido se oculta, no se quita: un campo calculado puede necesitarlo
            usados = [c.FieldId.IntegerValue for c in agregados.values()]
            for c in _visibles(d):
                if c.FieldId.IntegerValue not in usados:
                    c.IsHidden = True
            _ordenar_campos(d, [campo(p, False).FieldId for p in pedidos])
        if base and len(_visibles(d)) != visibles_base:
            avisos.append("La tabla base tiene %d columnas y esta %d: revisa cómo queda la "
                          "cabecera." % (visibles_base, len(_visibles(d))))
        _poner_parametros(tabla, args.get("parametros") or {})
        if not base or args.get("detallar_elementos") is not None:
            d.IsItemized = args.get("detallar_elementos") is not False
        if totales:
            d.ShowGrandTotal = True
        if totales and not base:
            d.ShowGrandTotalTitle = True
            d.ShowGrandTotalCount = True
        doc.Regenerate()
        encabezados, _, filas = _filas(tabla)
        cantidad = DB.FilteredElementCollector(doc, tabla.Id) \
            .WhereElementIsNotElementType().GetElementCount()
        id_tabla = _id(tabla.Id)
        fijos = _textos_fijos(tabla) if base else []
        en_vista = _parametros_vista(tabla)
        if confirmar and t.Commit() != DB.TransactionStatus.Committed:
            raise Aviso("Revit rechazó la creación. No se creó la tabla.")
        if confirmar and not any(_id(v.Id) == id_tabla for v in _tablas(doc)):
            raise Aviso("Revit aceptó la tabla, pero no aparece en el modelo.")
    finally:
        if t.HasStarted() and not t.HasEnded():
            t.RollBack()
    return {"creada": confirmar, "documento": doc.Title, "nombre": nombre,
            "id_tabla": id_tabla if confirmar else None, "categoria": cat,
            "elementos": cantidad, "filas": len(filas), "encabezados": encabezados,
            "primeras_filas": filas[:10], "avisos": avisos,
            "tabla_base": base.Name if base else None,
            "textos_fijos_de_cabecera": fijos, "parametros_de_vista": en_vista}


def crear_varias(doc, args):
    """Vista previa de todas, o creación de todas o ninguna (un solo Ctrl+Z)."""
    confirmar, resultados = args.get("confirmar") is True, []
    grupo = None
    if confirmar:
        grupo = DB.TransactionGroup(doc, "MCP_Table_CPR: crear tablas desde Excel")
        grupo.Start()
    try:
        for pedido in args["tablas"]:
            datos = dict(pedido, documento=args.get("documento"), confirmar=confirmar)
            try:
                r = crear(doc, datos)
                r["primeras_filas"] = r["primeras_filas"][:3]
                resultados.append(r)
            except Exception as e:
                mensaje = e.args[0] if isinstance(e, Aviso) else "Error de Revit: %s" % e
                if confirmar:
                    raise Aviso("Falló '%s': %s No se creó ninguna tabla."
                                % (pedido["nombre"], mensaje))
                resultados.append({"nombre": pedido["nombre"], "error": mensaje})
        if confirmar:
            if grupo.Assimilate() != DB.TransactionStatus.Committed:
                raise Aviso("Revit rechazó la creación. No se creó ninguna tabla.")
    finally:
        if grupo is not None and grupo.HasStarted() and not grupo.HasEnded():
            grupo.RollBack()
    return {"documento": doc.Title, "creadas": confirmar, "tablas": resultados,
            "con_error": len([r for r in resultados if "error" in r])}


def encabezados(doc, args):
    """Cambia solo el texto del encabezado de columnas visibles."""
    if doc.Title != args.get("documento"):
        raise Aviso("El modelo activo es '%s', no '%s'. No se cambió nada."
                    % (doc.Title, args.get("documento")))
    if doc.IsReadOnly:
        raise Aviso("El modelo está abierto en solo lectura.")
    todas, plan, usados = _tablas(doc), [], set()
    for c in args["cambios"]:
        tabla = next((v for v in todas if _norm(v.Name) == _norm(c["tabla"])), None)
        if tabla is None:
            raise Aviso("No existe la tabla '%s'. Parecidas: %s"
                        % (c["tabla"], _parecidos(c["tabla"], [v.Name for v in todas])))
        columnas = {}
        for campo in _visibles(tabla.Definition):
            columnas.setdefault(TEXTO(campo.ColumnHeading), []).append(campo)
        actual = _elegir(c["columna"], columnas)[0]
        if actual is None:
            raise Aviso("La tabla '%s' no tiene la columna '%s'. Columnas: %s"
                        % (tabla.Name, c["columna"], ", ".join(columnas)))
        if len(columnas[actual]) > 1:
            raise Aviso("La tabla '%s' tiene varias columnas '%s'." % (tabla.Name, actual))
        if not c["nuevo"].strip():
            raise Aviso("Falta el encabezado nuevo de '%s'." % actual)
        if (_id(tabla.Id), actual) in usados:
            raise Aviso("La columna '%s' de '%s' está repetida en el pedido." % (actual, tabla.Name))
        usados.add((_id(tabla.Id), actual))
        plan.append((tabla, columnas[actual][0], actual, c["nuevo"].strip()))
    confirmar = args.get("confirmar") is True
    if confirmar:
        t = DB.Transaction(doc, "MCP_Table_CPR: cambiar encabezados")
        t.Start()
        try:
            for _, campo, _, nuevo in plan:
                campo.ColumnHeading = nuevo
            if t.Commit() != DB.TransactionStatus.Committed:
                raise Aviso("Revit rechazó el cambio. No se modificó nada.")
        finally:
            if t.HasStarted() and not t.HasEnded():
                t.RollBack()
    return {"documento": doc.Title, "aplicado": confirmar, "cambios": [
        {"tabla": tabla.Name, "id_tabla": _id(tabla.Id), "antes": antes, "despues": nuevo}
        for tabla, _, antes, nuevo in plan]}


def _editable(doc, args):
    if doc.Title != args.get("documento"):
        raise Aviso("El modelo activo es '%s', no '%s'. No se cambió nada."
                    % (doc.Title, args.get("documento")))
    if doc.IsReadOnly:
        raise Aviso("El modelo está abierto en solo lectura.")


ALINEACION = {"izquierda": "Left", "centro": "Center", "derecha": "Right"}
TEXTOS = {"texto_titulo": "TitleTextTypeId", "texto_encabezados": "HeaderTextTypeId",
          "texto_cuerpo": "BodyTextTypeId"}


def _nombre_tipo(tipo):
    p = tipo.get_Parameter(DB.BuiltInParameter.SYMBOL_NAME_PARAM) if tipo is not None else None
    return p.AsString() if p is not None else None


def _configuracion(doc, tabla):
    """Cómo está armada la tabla hoy: base para comparar antes y después."""
    d = tabla.Definition
    columnas, clasificacion, filtros = [], [], []
    alineacion = dict((v, k) for k, v in ALINEACION.items())
    for i in range(d.GetFieldCount()):
        c = d.GetField(i)
        columna = _leer_estilo(doc, c.GetStyle())
        columna.update(_leer_unidades(doc, c))
        columna.update({
            "campo": c.GetName(), "encabezado": c.ColumnHeading, "oculto": bool(c.IsHidden),
            "total": c.DisplayType == DB.ScheduleFieldDisplayType.Totals,
            "alineacion": alineacion.get(TEXTO(c.HorizontalAlignment)),
            "calculo": _seguro(lambda: NOMBRE_CALCULO.get(TEXTO(c.DisplayType))),
            "encabezado_vertical": _seguro(lambda: TEXTO(c.HeadingOrientation) == "Vertical"),
            "texto_si_varia": _seguro(lambda: TEXTO(c.MultipleValuesCustomText) if TEXTO(
                c.MultipleValuesDisplayType) == "Custom" else None),
            "combina": _seguro(lambda: _leer_combinado(d, c)),
            "ancho_mm": round(c.SheetColumnWidth * 304.8, 1)})
        columnas.append(columna)
    for i in range(d.GetSortGroupFieldCount()):
        g = d.GetSortGroupField(i)
        clasificacion.append({
            "campo": d.GetField(g.FieldId).GetName(),
            "descendente": g.SortOrder == DB.ScheduleSortOrder.Descending,
            "encabezado": bool(g.ShowHeader), "pie": bool(g.ShowFooter),
            "linea_en_blanco": bool(g.ShowBlankLine),
            "pie_titulo": _seguro(lambda: bool(g.ShowFooterTitle)) if g.ShowFooter else None,
            "pie_conteo": _seguro(lambda: bool(g.ShowFooterCount)) if g.ShowFooter else None})
    for f in d.GetFilters():
        filtros.append({"campo": d.GetField(f.FieldId).GetName(),
                        "condicion": TEXTO(f.FilterType), "valor": _valor_filtro(doc, f, d.GetField(f.FieldId))})
    apariencia = {"mostrar_titulo": bool(d.ShowTitle), "mostrar_encabezados": bool(d.ShowHeaders),
                  "lineas_de_cuadricula": bool(d.ShowGridLines),
                  "filas_alternadas": bool(tabla.HasStripedRows),
                  "color_filas_alternadas": _hex(tabla.GetStripedRowsColor(
                      DB.StripedRowPattern.SecondRow)) if tabla.HasStripedRows else None,
                  "texto_total_general": d.GrandTotalTitle if d.ShowGrandTotalTitle else None,
                  "conteo_total_general": _seguro(lambda: bool(d.ShowGrandTotalCount))
                  if d.ShowGrandTotal else None,
                  "alto_filas_mm": _alto_filas(tabla)}
    for clave, propiedad in TEXTOS.items():
        apariencia[clave] = _nombre_tipo(doc.GetElement(getattr(tabla, propiedad)))
    return {"columnas": columnas, "filtros": filtros, "clasificacion": clasificacion,
            "detallar_elementos": bool(d.IsItemized), "total_general": bool(d.ShowGrandTotal),
            "apariencia": apariencia, "parametros": _parametros_vista(tabla),
            "filas_titulo": _filas_titulo(tabla), "estilo_titulos": _estilo_titulos(tabla),
            "estilo_encabezados": _estilo_encabezados(tabla),
            "grupos_encabezados": _seguro(lambda: _leer_grupos(tabla), []),
            "incluir_vinculos": bool(d.IncludeLinkedFiles),
            "fase": _seguro(lambda: _de_vista(tabla, "VIEW_PHASE")),
            "filtro_fase": _seguro(lambda: _de_vista(tabla, "VIEW_PHASE_FILTER"))}


def _hex(color):
    return "#%02X%02X%02X" % (color.Red, color.Green, color.Blue) if color.IsValid else None


def _color(texto):
    t = TEXTO(texto).strip().lstrip("#")
    try:
        if len(t) != 6:
            raise ValueError()
        return DB.Color(*[int(t[i:i + 2], 16) for i in (0, 2, 4)])
    except ValueError:
        raise Aviso("Color no válido: '%s'. Usa el formato #RRGGBB." % texto)


ESTILOS = ("negrita", "cursiva", "subrayado", "fuente", "tamano", "color_texto",
           "color_fondo", "alineacion_vertical", "borde", "borde_arriba", "borde_abajo",
           "borde_izquierda", "borde_derecha", "restablecer")
LADOS = (("arriba", "Top"), ("abajo", "Bottom"), ("izquierda", "Left"), ("derecha", "Right"))
CALCULOS = {"estandar": "Standard", "estándar": "Standard", "total": "Totals", "minimo": "Min",
            "mínimo": "Min", "maximo": "Max", "máximo": "Max", "minimo_y_maximo": "MinMax"}
NOMBRE_CALCULO = {"Standard": "estandar", "Totals": "total", "Min": "minimo", "Max": "maximo",
                  "MinMax": "minimo_y_maximo"}
VERTICAL = {"arriba": "Top", "medio": "Middle", "abajo": "Bottom"}


def _opcion(valor, opciones, que):
    clave = opciones.get(_norm(valor))
    if clave is None:
        raise Aviso("%s no válida: '%s'. Usa: %s." % (que, valor, ", ".join(sorted(opciones))))
    return clave


def _seguro(leer, defecto=None):
    """Una lectura opcional que falle no debe impedir trabajar con la tabla."""
    try:
        return leer()
    except Exception:
        return defecto


def _nombre_linea(doc, i):
    """Nombre del estilo de línea: Revit guarda el ID de la categoría o el del estilo."""
    if i is None or _id(i) == _id(DB.ElementId.InvalidElementId):
        return "ninguno"
    for s in doc.Settings.Categories.get_Item(DB.BuiltInCategory.OST_Lines).SubCategories:
        if _id(i) in (_id(s.Id), _id(s.GetGraphicsStyle(DB.GraphicsStyleType.Projection).Id)):
            return s.Name
    return "ID %s" % _id(i)


def _linea(doc, nombre):
    if _norm(nombre) == "ninguno":
        return DB.ElementId.InvalidElementId
    lineas = doc.Settings.Categories.get_Item(DB.BuiltInCategory.OST_Lines).SubCategories
    nombres = []
    for s in lineas:
        nombres.append(s.Name)
        if _norm(s.Name) == _norm(nombre):
            return s.Id  # la categoría, no el GraphicsStyle: con el otro ID no se dibuja
    raise Aviso("No existe el estilo de línea '%s'. Hay: %s"
                % (nombre, ", ".join(sorted(nombres)[:40])))


def _estilo(doc, estilo, f):
    """Aplica solo lo pedido sobre un estilo existente."""
    o = estilo.GetCellStyleOverrideOptions()
    if f.get("restablecer"):
        for clave in ("Bold", "Italics", "Underline", "Font", "FontSize", "FontColor",
                      "BackgroundColor", "HorizontalAlignment", "VerticalAlignment",
                      "BorderLineStyle", "BorderTopLineStyle", "BorderBottomLineStyle",
                      "BorderLeftLineStyle", "BorderRightLineStyle"):
            setattr(o, clave, False)
    if f.get("negrita") is not None:
        o.Bold, estilo.IsFontBold = True, f["negrita"]
    if f.get("cursiva") is not None:
        o.Italics, estilo.IsFontItalic = True, f["cursiva"]
    if f.get("subrayado") is not None:
        o.Underline, estilo.IsFontUnderline = True, f["subrayado"]
    if f.get("fuente"):
        o.Font, estilo.FontName = True, f["fuente"]
    if f.get("tamano") is not None:
        if not 4 <= f["tamano"] <= 72:
            raise Aviso("El tamaño de letra debe estar entre 4 y 72.")
        o.FontSize, estilo.TextSize = True, float(f["tamano"])
    if f.get("color_texto") is not None:
        o.FontColor, estilo.TextColor = True, _color(f["color_texto"])
    if f.get("color_fondo") is not None:
        o.BackgroundColor, estilo.BackgroundColor = True, _color(f["color_fondo"])
    if f.get("alineacion_vertical") is not None:
        o.VerticalAlignment = True
        estilo.FontVerticalAlignment = getattr(DB.VerticalAlignmentStyle, _opcion(
            f["alineacion_vertical"], VERTICAL, "Alineación vertical"))
    for lado, propiedad in LADOS:
        nombre = f.get("borde_" + lado) or f.get("borde")
        if nombre:
            linea = _linea(doc, nombre)
            o.BorderLineStyle = True
            setattr(o, "Border%sLineStyle" % propiedad, True)
            setattr(estilo, "Border%sLineStyle" % propiedad, linea)
    estilo.SetCellStyleOverrideOptions(o)
    return estilo


def _leer_bordes(doc, estilo, o):
    lados = dict(("borde_" + lado, _nombre_linea(doc, getattr(estilo, "Border%sLineStyle" % p))
                  if getattr(o, "Border%sLineStyle" % p) else None) for lado, p in LADOS)
    unicos = set(lados.values())
    if len(unicos) == 1:  # los cuatro iguales, o ninguno cambiado
        lados = dict((k, None) for k in lados)
        lados["borde"] = unicos.pop()
    else:
        lados["borde"] = None
    return lados


def _leer_estilo(doc, estilo):
    """Solo lo que está cambiado respecto del tipo de texto; el resto va en None."""
    o = estilo.GetCellStyleOverrideOptions()
    salida = _seguro(lambda: _leer_bordes(doc, estilo, o), {})
    salida.update({"negrita": bool(estilo.IsFontBold) if o.Bold else None,
            "cursiva": bool(estilo.IsFontItalic) if o.Italics else None,
            "subrayado": bool(estilo.IsFontUnderline) if o.Underline else None,
            "fuente": estilo.FontName if o.Font else None,
            "tamano": round(estilo.TextSize, 2) if o.FontSize else None,
            "color_texto": _hex(estilo.TextColor) if o.FontColor else None,
            "color_fondo": _hex(estilo.BackgroundColor) if o.BackgroundColor else None,
            "alineacion_vertical": _seguro(lambda: dict((v, k) for k, v in VERTICAL.items()).get(
                TEXTO(estilo.FontVerticalAlignment))) if o.VerticalAlignment else None})
    return salida


def _leer_celda(doc, seccion, f, c):
    estilo = seccion.GetTableCellStyle(f, c)
    salida = _leer_estilo(doc, estilo)
    propia = estilo.GetCellStyleOverrideOptions().HorizontalAlignment
    salida["alineacion"] = dict((v, k) for k, v in ALINEACION.items()).get(
        TEXTO(estilo.FontHorizontalAlignment)) if propia else None
    return salida


def _estilo_celda(doc, seccion, f, c, formato):
    if not seccion.AllowOverrideCellStyle(f, c):
        raise Aviso("Revit no permite cambiar el estilo de esa celda.")
    if formato.get("restablecer"):
        seccion.ResetCellOverride(f, c)  # en celdas no basta con apagar las opciones
        if not any(formato.get(k) is not None for k in ESTILOS if k != "restablecer"):
            return
    estilo = _estilo(doc, seccion.GetTableCellStyle(f, c), formato)
    if formato.get("alineacion") is not None:
        o = estilo.GetCellStyleOverrideOptions()
        o.HorizontalAlignment = True
        estilo.FontHorizontalAlignment = getattr(
            DB.HorizontalAlignmentStyle, _opcion(formato["alineacion"], ALINEACION, "Alineación"))
        estilo.SetCellStyleOverrideOptions(o)
    seccion.SetCellStyle(f, c, estilo)


def _alto_filas(tabla):
    if tabla.RowHeightOverride == getattr(DB.RowHeightOverrideOptions, "None"):
        return None
    return round(tabla.RowHeight * 304.8, 1)


def _estilo_titulos(tabla):
    """Estilo de cada fila de la cabecera, leído en su primera celda."""
    s = tabla.GetTableData().GetSectionData(DB.SectionType.Header)
    filas = []
    for n, textos in enumerate(_filas_titulo(tabla)):
        f = s.FirstRowNumber + n
        filas.append(dict(_leer_celda(tabla.Document, s, f, s.FirstColumnNumber), **{
            "fila": n + 1, "alto_mm": round(s.GetRowHeight(f) * 304.8, 1),
            "texto_fijo": textos[0] if len(textos) == 1 and s.GetCellType(
                f, s.FirstColumnNumber) == DB.CellType.Text else None}))
    return filas


def _formato_titulos(doc, tabla, f):
    """Aplica el estilo a una fila de la cabecera, o a todas si no se indica cuál."""
    s = tabla.GetTableData().GetSectionData(DB.SectionType.Header)
    total = s.LastRowNumber - s.FirstRowNumber + 1
    if f.get("fila") is not None and not 1 <= f["fila"] <= total:
        raise Aviso("'%s' no tiene la fila de título %d: tiene %d."
                    % (tabla.Name, f["fila"], total))
    if f.get("alto_mm") is not None and not 3 <= f["alto_mm"] <= 100:
        raise Aviso("El alto de una fila de título debe estar entre 3 y 100 mm.")
    for n in [f["fila"]] if f.get("fila") is not None else _rango(1, total):
        fila = s.FirstRowNumber + n - 1
        for c in _rango(s.FirstColumnNumber, s.LastColumnNumber):
            _estilo_celda(doc, s, fila, c, f)
        if f.get("alto_mm") is not None:
            s.SetRowHeight(fila, f["alto_mm"] / 304.8)


def _rango(primero, ultimo):
    return range(primero, ultimo + 1)


def _textos_cuerpo(tabla, seccion):
    """Textos de las primeras filas del cuerpo, donde Revit pone los encabezados."""
    return [[TEXTO(tabla.GetCellText(DB.SectionType.Body, f, c)) for c in
             _rango(seccion.FirstColumnNumber, seccion.LastColumnNumber)]
            for f in _rango(seccion.FirstRowNumber, min(seccion.LastRowNumber,
                                                        seccion.FirstRowNumber + 5))]


def _grupos_encabezados(tabla):
    """[(texto, arriba, izquierda, abajo, derecha)] de los títulos que agrupan columnas."""
    seccion, ultima = _fila_encabezados(tabla)
    if ultima is None:
        return []
    titulos = [TEXTO(c.ColumnHeading) for c in _visibles(tabla.Definition)]
    grupos = []
    for f in range(seccion.FirstRowNumber, ultima):
        for n, titulo in enumerate(titulos):
            c = seccion.FirstColumnNumber + n
            m = seccion.GetMergedCell(f, c)
            texto = TEXTO(tabla.GetCellText(DB.SectionType.Body, m.Top, m.Left)).strip()
            g = (texto, m.Top, m.Left, m.Bottom, m.Right)
            if texto and g not in grupos and (m.Right > m.Left or (
                    texto != titulo and m.Bottom < ultima)):
                grupos.append(g)
    return grupos


def _leer_grupos(tabla):
    titulos = [TEXTO(c.ColumnHeading) for c in _visibles(tabla.Definition)]
    base = tabla.GetTableData().GetSectionData(DB.SectionType.Body).FirstColumnNumber
    return [{"titulo": g[0], "desde": titulos[g[2] - base], "hasta": titulos[g[4] - base]}
            for g in _grupos_encabezados(tabla)]


def _agrupar_encabezados(doc, tabla, campos, pedido):
    """Pone un título común sobre columnas vecinas. campos: (desde, hasta) ya ubicados."""
    texto = (pedido.get("titulo") or "").strip()
    if not texto:
        raise Aviso("Falta el título del grupo de encabezados.")
    doc.Regenerate()
    tabla.RefreshData()
    visibles = _visibles(tabla.Definition)
    lugares = [n for n, c in enumerate(visibles)
               if c.FieldId.IntegerValue in [x.FieldId.IntegerValue for x in campos]]
    if not lugares or any(c.IsHidden for c in campos):
        raise Aviso("Las columnas del grupo '%s' deben estar visibles." % texto)
    a, b = min(lugares), max(lugares)
    if a == b:
        raise Aviso("El grupo '%s' necesita al menos dos columnas." % texto)
    seccion = tabla.GetTableData().GetSectionData(DB.SectionType.Body)
    titulos = [TEXTO(c.ColumnHeading) for c in visibles]
    for n, fila in enumerate(_textos_cuerpo(tabla, seccion)):
        if fila[a:b + 1] == titulos[a:b + 1]:
            f, c = seccion.FirstRowNumber + n, seccion.FirstColumnNumber
            if tabla.CanGroupHeaders(f, c + a, f, c + b):
                tabla.GroupHeaders(f, c + a, f, c + b, texto)
                return
            break
    raise Aviso("Revit no permite agrupar '%s' a '%s'. Revisa que no estén ya agrupadas."
                % (titulos[a], titulos[b]))


def _desagrupar_encabezados(doc, tabla, texto):
    doc.Regenerate()
    tabla.RefreshData()
    iguales = [g for g in _grupos_encabezados(tabla) if g[0] == texto.strip()]
    if len(iguales) != 1 or not tabla.CanUngroupHeaders(*iguales[0][1:]):
        raise Aviso("No hay un único grupo de encabezados '%s' que se pueda quitar en '%s'."
                    % (texto, tabla.Name))
    tabla.UngroupHeaders(*iguales[0][1:])


def _editar_fila_titulo(tabla, texto, nuevo):
    """Cambia un texto escrito a mano en la cabecera."""
    if not (nuevo or "").strip():
        raise Aviso("Falta el texto nuevo. Para borrar la fila usa quitar_filas_titulo.")
    s = tabla.GetTableData().GetSectionData(DB.SectionType.Header)
    celdas, vistas = [], []
    for f in _rango(s.FirstRowNumber, s.LastRowNumber):
        for c in _rango(s.FirstColumnNumber, s.LastColumnNumber):
            if TEXTO(tabla.GetCellText(DB.SectionType.Header, f, c)).strip() != texto.strip():
                continue
            m = s.GetMergedCell(f, c)
            if (m.Top, m.Left) not in vistas:
                vistas.append((m.Top, m.Left))
                if s.GetCellType(m.Top, m.Left) == DB.CellType.Text:
                    celdas.append((m.Top, m.Left))
    if len(celdas) != 1:
        raise Aviso("No hay una única celda escrita a mano con el texto '%s' en la cabecera de "
                    "'%s'. El título que muestra el nombre de la tabla se cambia renombrándola."
                    % (texto, tabla.Name))
    s.SetCellText(celdas[0][0], celdas[0][1], nuevo.strip())


def _poner_fase(doc, tabla, parametro, nombre, opciones):
    p = tabla.get_Parameter(getattr(DB.BuiltInParameter, parametro))
    if p is None or p.IsReadOnly:
        raise Aviso("La tabla '%s' no permite cambiar la fase o su filtro." % tabla.Name)
    elegida = next((o for o in opciones if _norm(o.Name) == _norm(nombre)), None)
    if elegida is None:
        raise Aviso("No existe '%s'. Hay: %s" % (nombre, ", ".join(o.Name for o in opciones)))
    p.Set(elegida.Id)


def _fila_encabezados(tabla):
    """Sección y número de la fila que muestra los títulos de columna."""
    seccion = tabla.GetTableData().GetSectionData(DB.SectionType.Body)
    titulos = [TEXTO(c.ColumnHeading) for c in _visibles(tabla.Definition)]
    if tabla.Definition.ShowHeaders:
        n = _ultima_de_encabezados(_textos_cuerpo(tabla, seccion), titulos)
        if n is not None:
            return seccion, seccion.FirstRowNumber + n
    return seccion, None


def _filas_titulo(tabla):
    """Textos de cada fila de la cabecera, de arriba hacia abajo."""
    seccion = tabla.GetTableData().GetSectionData(DB.SectionType.Header)
    filas = []
    for f in _rango(seccion.FirstRowNumber, seccion.LastRowNumber):
        textos = []
        for c in _rango(seccion.FirstColumnNumber, seccion.LastColumnNumber):
            texto = TEXTO(tabla.GetCellText(DB.SectionType.Header, f, c)).strip()
            if texto and texto not in textos:
                textos.append(texto)
        filas.append(textos)
    return filas


def _estilo_encabezados(tabla):
    seccion, f = _fila_encabezados(tabla)
    if f is None:
        return None
    # Con encabezados agrupados la celda está combinada: el estilo vive en su esquina superior
    m = seccion.GetMergedCell(f, seccion.FirstColumnNumber)
    return _leer_celda(tabla.Document, seccion, m.Top, m.Left)


def _agregar_fila_titulo(doc, tabla, pedido):
    texto = pedido["texto"].strip()
    if not texto:
        raise Aviso("Falta el texto de la fila de título.")
    if any(texto in fila for fila in _filas_titulo(tabla)):
        raise Aviso("La tabla '%s' ya tiene una fila de título con ese texto." % tabla.Name)
    s = tabla.GetTableData().GetSectionData(DB.SectionType.Header)
    if s.HideSection or not tabla.Definition.ShowTitle:
        raise Aviso("La tabla '%s' tiene el título oculto. Muéstralo primero." % tabla.Name)
    abajo = _norm(pedido.get("posicion") or "arriba") == "abajo"
    vecina = s.LastRowNumber if abajo else s.FirstRowNumber
    alto = s.GetRowHeight(vecina)
    nueva = vecina + 1 if abajo else vecina
    if not s.CanInsertRow(nueva):
        raise Aviso("Revit no permite insertar una fila en el título de '%s'." % tabla.Name)
    s.InsertRow(nueva)
    izquierda, derecha = s.FirstColumnNumber, s.LastColumnNumber
    if derecha > izquierda:
        s.MergeCells(DB.TableMergedCell(nueva, izquierda, nueva, derecha))
    s.SetRowHeight(nueva, alto)
    s.SetCellText(nueva, izquierda, texto)
    _estilo_celda(doc, s, nueva, izquierda, dict({"alineacion": "centro"}, **dict(
        (str(k), v) for k, v in pedido.items() if k not in ("texto", "posicion"))))


def _quitar_fila_titulo(tabla, texto):
    """Quita una fila que solo tenga ese texto; nunca la única que queda."""
    s = tabla.GetTableData().GetSectionData(DB.SectionType.Header)
    filas = _filas_titulo(tabla)
    iguales = [n for n, textos in enumerate(filas) if textos == [texto.strip()]]
    if len(iguales) != 1 or len(filas) < 2:
        raise Aviso("No hay una única fila de título con solo el texto '%s' en '%s'."
                    % (texto, tabla.Name))
    f = s.FirstRowNumber + iguales[0]
    if s.GetCellType(f, s.FirstColumnNumber) != DB.CellType.Text or not s.CanRemoveRow(f):
        raise Aviso("Esa fila de '%s' no es un texto agregado a mano. No se quitó." % tabla.Name)
    s.RemoveRow(f)


def _formato_unidades(doc, c):
    """Copia del formato numérico vigente: el de la columna o el del proyecto."""
    spec = c.GetSpecTypeId()
    if not DB.UnitUtils.IsMeasurableSpec(spec):
        return None
    propio = c.GetFormatOptions()
    if propio.UseDefault:
        propio = DB.FormatOptions(doc.GetUnits().GetFormatOptions(spec))
    return propio


def _leer_unidades(doc, c):
    try:
        o = _formato_unidades(doc, c)
    except Exception:
        o = None  # campos sin tipo de unidad
    if o is None:
        return {"simbolo_unidad": None, "decimales": None}
    decimales = next((n for n in range(13) if abs(o.Accuracy - 10.0 ** -n) < 1e-13), None)
    return {"simbolo_unidad": bool(o.GetSymbolTypeId().TypeId), "decimales": decimales}


def _id_unidad(o):
    return _seguro(lambda: o.GetUnitTypeId().TypeId)


def _poner_unidades(doc, c, f):
    o = _formato_unidades(doc, c)
    if o is None:
        raise Aviso("'%s' no es una columna con unidades." % f["campo"])
    if f.get("decimales") is not None:
        exactitud = 10.0 ** -f["decimales"]
        if 0 <= f["decimales"] <= 6 and not o.IsValidAccuracy(exactitud) and \
                _id_unidad(o) == _seguro(lambda: DB.UnitTypeId.General.TypeId, "?"):
            o = DB.FormatOptions(DB.UnitTypeId.Fixed)  # "General" no admite fijar decimales
        if not 0 <= f["decimales"] <= 6 or not o.IsValidAccuracy(exactitud):
            raise Aviso("'%s' no admite %s decimales." % (f["campo"], f["decimales"]))
        o.Accuracy = exactitud
    if f.get("simbolo_unidad") is False:
        o.SetSymbolTypeId(DB.ForgeTypeId(""))
    elif f.get("simbolo_unidad") and not o.GetSymbolTypeId().TypeId:
        validos = [s for s in o.GetValidSymbols() if s.TypeId]
        if not validos:
            raise Aviso("La unidad de '%s' no tiene símbolo." % f["campo"])
        o.SetSymbolTypeId(validos[0])
    o.RoundingMethod = DB.RoundingMethod.Nearest  # única opción válida en tablas
    c.SetFormatOptions(o)


def _formato_columna(doc, c, f):
    if f.get("encabezado") is not None:
        if not f["encabezado"].strip():
            raise Aviso("El encabezado de '%s' no puede quedar vacío." % f["campo"])
        c.ColumnHeading = f["encabezado"].strip()
    if f.get("oculto") is not None:
        c.IsHidden = f["oculto"]
    if f.get("total") is not None:
        if f["total"] and not c.CanTotal():
            raise Aviso("Revit no permite totalizar '%s'." % f["campo"])
        c.DisplayType = getattr(DB.ScheduleFieldDisplayType,
                                "Totals" if f["total"] else "Standard")
    if f.get("calculo") is not None:
        valor = _opcion(f["calculo"], CALCULOS, "Cálculo")
        if (valor == "Totals" and not c.CanTotal()) or (
                valor in ("Min", "Max", "MinMax") and not c.CanDisplayMinMax()):
            raise Aviso("Revit no permite ese cálculo en '%s'." % f["campo"])
        c.DisplayType = getattr(DB.ScheduleFieldDisplayType, valor)
    if f.get("encabezado_vertical") is not None:
        c.HeadingOrientation = getattr(type(c.HeadingOrientation), "Vertical" if f[
            "encabezado_vertical"] else "Horizontal")
    if f.get("texto_si_varia") is not None:
        c.MultipleValuesDisplayType = type(c.MultipleValuesDisplayType).Custom
        c.MultipleValuesCustomText = f["texto_si_varia"]
    if any(f.get(k) is not None for k in ESTILOS):
        c.SetStyle(_estilo(doc, c.GetStyle(), f))
    if f.get("alineacion") is not None:
        valor = ALINEACION.get(_norm(f["alineacion"]))
        if valor is None:
            raise Aviso("Alineación no válida. Usa: izquierda, centro o derecha.")
        c.HorizontalAlignment = getattr(DB.ScheduleHorizontalAlignment, valor)
    if f.get("simbolo_unidad") is not None or f.get("decimales") is not None:
        _poner_unidades(doc, c, f)
    if f.get("ancho_mm") is not None:
        if not 5 <= f["ancho_mm"] <= 500:
            raise Aviso("El ancho de '%s' debe estar entre 5 y 500 mm." % f["campo"])
        c.GridColumnWidth = c.SheetColumnWidth = f["ancho_mm"] / 304.8


def _leer_combinado(d, c):
    """Partes de un campo combinado, con el nombre de cada parámetro. None si no lo es."""
    if not c.IsCombinedParameterField:
        return None
    nombres = dict((_id(sf.ParameterId), sf.GetName(c.Schedule.Document))
                   for sf in d.GetSchedulableFields())
    return [{"campo": nombres.get(_id(x.ParamId), "ID %s" % _id(x.ParamId)),
             "prefijo": x.Prefix or "", "sufijo": x.Suffix or "", "separador": x.Separator or ""}
            for x in c.GetCombinedParameters()]


def _combinar(doc, tabla, d, disponibles, existentes, pedido, avisos):
    """Crea un campo combinado o, si ya existe uno con ese nombre, cambia sus partes."""
    from System.Collections.Generic import List
    nombre = (pedido.get("nombre") or "").strip()
    partes = pedido.get("campos") or []
    if not nombre or len(partes) < 2:
        raise Aviso("Un campo combinado necesita nombre y al menos dos parámetros.")
    actual = existentes.get(nombre)
    if (actual is not None and not actual.IsCombinedParameterField) or (
            actual is None and nombre in disponibles):
        raise Aviso("'%s' ya es el nombre de otro campo. Usa uno distinto." % nombre)
    datos = List[DB.TableCellCombinedParameterData]()
    for n, x in enumerate(partes):
        clave = _elegir(x["campo"], disponibles)[0]
        if clave is None:
            raise Aviso("No existe el campo '%s' para combinar. Parecidos: %s"
                        % (x["campo"], _parecidos(x["campo"], disponibles)))
        campo = next((sf for sf in disponibles[clave]
                      if TEXTO(sf.FieldType) in ("Instance", "ElementType")), None)
        if campo is None:
            raise Aviso("'%s' no es un parámetro de los elementos: no se puede combinar." % clave)
        _avisar_repetidos(clave, disponibles[clave], avisos)
        p = DB.TableCellCombinedParameterData.Create()
        p.CategoryId, p.ParamId = d.CategoryId, campo.ParameterId
        p.Prefix, p.Suffix = x.get("prefijo") or "", x.get("sufijo") or ""
        general = pedido["separador"] if pedido.get("separador") is not None else " - "
        if n == len(partes) - 1:
            general = ""  # Revit también dibuja el separador de la última parte
        p.Separator = x["separador"] if x.get("separador") is not None else general
        datos.Add(p)
    if not d.IsValidCombinedParameters(datos):
        raise Aviso("Revit no admite combinar esos parámetros en '%s'." % tabla.Name)
    if actual is not None:
        actual.SetCombinedParameters(datos)
    else:
        existentes[nombre] = d.InsertCombinedParameterField(datos, nombre, d.GetFieldCount())


def _aplicar(doc, tabla, args, avisos, es_plantilla=False):
    """Con una plantilla, lo que esta tabla o este modelo no tengan se avisa y se omite."""
    d = tabla.Definition

    def probar(accion, *datos):
        try:
            accion(*datos)
        except Aviso as e:
            if not es_plantilla:
                raise
            avisos.append("Plantilla, omitido: %s" % e.args[0])

    disponibles = _disponibles(doc, d)
    existentes = {}
    for i in range(d.GetFieldCount()):
        existentes.setdefault(TEXTO(d.GetField(i).GetName()), d.GetField(i))

    def buscar(nombre, agregar=False):
        """Primero las columnas de la tabla; si se permite, agrega el campo oculto."""
        clave = _elegir(nombre, existentes)[0]
        if clave is not None:
            return existentes[clave]
        clave = _elegir(nombre, disponibles)[0] if agregar else None
        if clave is None:
            raise Aviso("La tabla '%s' no tiene el campo '%s'. Parecidos: %s" % (
                tabla.Name, nombre, _parecidos(nombre, disponibles if agregar else existentes)))
        _avisar_repetidos(clave, disponibles[clave], avisos)
        c = existentes[clave] = d.AddField(disponibles[clave][0])
        c.IsHidden = True
        return c

    for nombre in args.get("agregar_campos") or []:
        buscar(nombre, True).IsHidden = False
    for pedido in args.get("combinar_campos") or []:
        _combinar(doc, tabla, d, disponibles, existentes, pedido, avisos)
    if args.get("estilo_cuerpo"):
        for c in _visibles(d):
            probar(_formato_columna, doc, c, dict(args["estilo_cuerpo"], campo=c.GetName()))
    for f in args.get("columnas") or []:
        probar(lambda f=f: _formato_columna(doc, buscar(f["campo"]), f))
    if args.get("filtros") is not None:
        d.ClearFilters()
        for f in args["filtros"]:
            _filtrar(doc, d, buscar(f["campo"], True), f)
    if args.get("clasificacion") is not None:
        _revisar_clasificacion(args["clasificacion"])
        d.ClearSortGroupFields()
        for g in args["clasificacion"]:
            orden = DB.ScheduleSortOrder
            s = DB.ScheduleSortGroupField(
                buscar(g["campo"], True).FieldId,
                orden.Descending if g.get("descendente") else orden.Ascending)
            s.ShowHeader = bool(g.get("encabezado"))
            s.ShowFooter = bool(g.get("pie"))
            s.ShowBlankLine = bool(g.get("linea_en_blanco"))
            for clave, propiedad in (("pie_titulo", "ShowFooterTitle"),
                                     ("pie_conteo", "ShowFooterCount")):
                if s.ShowFooter and g.get(clave) is not None:
                    setattr(s, propiedad, g[clave])
            d.AddSortGroupField(s)
    if args.get("quitar_campos"):
        if any(TEXTO(c.FieldType) in ("Formula", "Percentage") for c in existentes.values()):
            raise Aviso("La tabla '%s' tiene campos calculados que podrían usar esa columna. "
                        "Ocúltala en vez de quitarla." % tabla.Name)
        usados = [f.FieldId.IntegerValue for f in d.GetFilters()] + [
            d.GetSortGroupField(i).FieldId.IntegerValue for i in range(d.GetSortGroupFieldCount())]
        for nombre in args["quitar_campos"]:
            c = buscar(nombre)
            if c.FieldId.IntegerValue in usados:
                raise Aviso("'%s' se usa en un filtro o en la clasificación. Ocúltalo en vez "
                            "de quitarlo." % nombre)
            d.RemoveField(c.FieldId)
            existentes = dict((k, v) for k, v in existentes.items() if v is not c)
    if args.get("orden_campos"):
        _ordenar_campos(d, [buscar(n).FieldId for n in args["orden_campos"]])
    if args.get("detallar_elementos") is not None:
        d.IsItemized = args["detallar_elementos"]
    if args.get("total_general") is not None:
        d.ShowGrandTotal = args["total_general"]
    a = args.get("apariencia") or {}
    for clave, objeto, propiedad in (
            ("mostrar_titulo", d, "ShowTitle"), ("mostrar_encabezados", d, "ShowHeaders"),
            ("lineas_de_cuadricula", d, "ShowGridLines"),
            ("filas_alternadas", tabla, "HasStripedRows")):
        if a.get(clave) is not None:
            setattr(objeto, propiedad, a[clave])
    if a.get("filas_alternadas"):
        tabla.UseStripedRowsOnSheets = True
    if a.get("color_filas_alternadas"):
        tabla.SetStripedRowsColor(DB.StripedRowPattern.SecondRow,
                                  _color(a["color_filas_alternadas"]))
    if a.get("texto_total_general") and (d.ShowGrandTotal or not es_plantilla):
        d.ShowGrandTotal = d.ShowGrandTotalTitle = True
        d.GrandTotalTitle = a["texto_total_general"]
    if a.get("conteo_total_general") is not None and (d.ShowGrandTotal or not es_plantilla):
        d.ShowGrandTotal = d.ShowGrandTotal or a["conteo_total_general"]
        if d.ShowGrandTotal:
            d.ShowGrandTotalCount = a["conteo_total_general"]
    if args.get("incluir_vinculos") is not None:
        if args["incluir_vinculos"] and not d.CanIncludeLinkedFiles():
            raise Aviso("'%s' no admite elementos de vínculos." % tabla.Name)
        d.IncludeLinkedFiles = args["incluir_vinculos"]
    if args.get("fase"):
        _poner_fase(doc, tabla, "VIEW_PHASE", args["fase"], list(doc.Phases))
    if args.get("filtro_fase"):
        _poner_fase(doc, tabla, "VIEW_PHASE_FILTER", args["filtro_fase"],
                    list(DB.FilteredElementCollector(doc).OfClass(DB.PhaseFilter)))
    if a.get("alto_filas_mm") is not None:
        if not 3 <= a["alto_filas_mm"] <= 100:
            raise Aviso("El alto de las filas debe estar entre 3 y 100 mm.")
        tabla.RowHeightOverride = DB.RowHeightOverrideOptions.All
        tabla.RowHeight = a["alto_filas_mm"] / 304.8

    def poner_texto(clave, propiedad):
        tipos = dict((_nombre_tipo(t), t) for t in
                     DB.FilteredElementCollector(doc).OfClass(DB.TextNoteType))
        if a[clave] not in tipos:
            raise Aviso("No existe el tipo de texto '%s'. Hay: %s" % (
                a[clave], ", ".join(sorted(n for n in tipos if n)[:40])))
        setattr(tabla, propiedad, tipos[a[clave]].Id)

    for clave, propiedad in TEXTOS.items():
        if a.get(clave):
            probar(poner_texto, clave, propiedad)
    _poner_parametros(tabla, args.get("parametros") or {})
    for texto in args.get("quitar_filas_titulo") or []:
        _quitar_fila_titulo(tabla, texto)
    for x in args.get("editar_filas_titulo") or []:
        _editar_fila_titulo(tabla, x["texto"], x["nuevo"])
    for pedido in args.get("agregar_filas_titulo") or []:
        if es_plantilla and any(pedido["texto"].strip() in x for x in _filas_titulo(tabla)):
            continue  # ya la tiene: aplicar dos veces la plantilla no la repite
        probar(_agregar_fila_titulo, doc, tabla, pedido)
    for f in args.get("estilo_titulos") or []:
        probar(_formato_titulos, doc, tabla, f)
    for texto in args.get("desagrupar_encabezados") or []:
        _desagrupar_encabezados(doc, tabla, texto)
    for g in args.get("agrupar_encabezados") or []:
        _agrupar_encabezados(doc, tabla, [buscar(g["desde"]), buscar(g["hasta"])], g)
    if args.get("estilo_encabezados"):
        doc.Regenerate()
        tabla.RefreshData()
        seccion, fila = _fila_encabezados(tabla)
        if fila is None:
            raise Aviso("No se ubicó la fila de encabezados de '%s'." % tabla.Name)
        hechas = set()
        for f in _rango(seccion.FirstRowNumber, fila):  # con grupos hay más de una fila
            for c in _rango(seccion.FirstColumnNumber, seccion.LastColumnNumber):
                m = seccion.GetMergedCell(f, c)
                if (m.Top, m.Left) not in hechas:
                    hechas.add((m.Top, m.Left))
                    probar(_estilo_celda, doc, seccion, m.Top, m.Left, args["estilo_encabezados"])


def modificar(doc, args):
    """Cambia la configuración de tablas existentes. Todas o ninguna.

    La vista previa aplica los cambios, lee el resultado y los revierte.
    """
    _editable(doc, args)
    tablas = []
    for nombre in args["tablas"]:
        v = _buscar(doc, nombre)
        if _id(v.Id) not in [_id(x.Id) for x in tablas]:
            tablas.append(v)
    confirmar, salida = args.get("confirmar") is True, []
    antes = [_configuracion(doc, v) for v in tablas]
    filas_antes = [len(_filas(v)[2]) for v in tablas]
    franjas = [(v.HasStripedRows, v.UseStripedRowsOnSheets) for v in tablas]
    t = DB.Transaction(doc, "MCP_Table_CPR: modificar tablas")
    t.Start()
    try:
        for tabla, previa, n in zip(tablas, antes, filas_antes):
            avisos = []
            if tabla.ViewTemplateId != DB.ElementId.InvalidElementId:
                avisos.append("La tabla usa una plantilla de vista, que puede bloquear o "
                              "deshacer estos cambios.")
            if args.get("plantilla"):
                _aplicar(doc, tabla, args["plantilla"], avisos, True)
            _aplicar(doc, tabla, args, avisos)
            doc.Regenerate()
            nueva = _configuracion(doc, tabla)
            visibles = [len([c for c in x["columnas"] if not c["oculto"]]) for x in (previa, nueva)]
            if visibles[0] != visibles[1]:
                avisos.append("Las columnas visibles pasan de %d a %d: revisa la cabecera."
                              % tuple(visibles))
            encabezados_, _, filas = _filas(tabla)
            cambios = dict((k, {"antes": previa[k], "despues": nueva[k]})
                           for k in nueva if nueva[k] != previa[k])
            if "columnas" in cambios:  # solo las que cambian, y el orden
                a, b = previa["columnas"], nueva["columnas"]
                cambios["columnas"] = {"antes": [c for c in a if c not in b],
                                       "despues": [c for c in b if c not in a],
                                       "orden": [c["campo"] for c in b if not c["oculto"]]}
            if not cambios:
                avisos.append("Revit no registró ningún cambio: ya estaba así o no lo admite.")
            salida.append({"nombre": tabla.Name, "id_tabla": _id(tabla.Id), "cambios": cambios,
                           "filas_antes": n, "filas_despues": len(filas),
                           "encabezados": encabezados_, "primeras_filas": filas[:5],
                           "avisos": avisos})
        if confirmar and t.Commit() != DB.TransactionStatus.Committed:
            raise Aviso("Revit rechazó el cambio. No se modificó nada.")
    finally:
        if t.HasStarted() and not t.HasEnded():
            t.RollBack()
            for v, (con, en_lamina) in zip(tablas, franjas):
                # Las filas alternadas son de la sesión: revertir podría no deshacerlas
                try:
                    if (v.HasStripedRows, v.UseStripedRowsOnSheets) != (con, en_lamina):
                        v.HasStripedRows, v.UseStripedRowsOnSheets = con, en_lamina
                except Exception:
                    pass
    return {"documento": doc.Title, "aplicado": confirmar, "tablas": salida}


def renombrar(doc, args):
    """Cambia el nombre de tablas existentes. Todas o ninguna."""
    _editable(doc, args)
    ocupados = dict((_norm(v.Name), _id(v.Id)) for v in _tablas(doc))
    plan, vistas, nuevos = [], set(), set()
    for c in args["cambios"]:
        tabla, nuevo = _buscar(doc, c["tabla"]), c["nuevo"].strip()
        if not nuevo:
            raise Aviso("Falta el nombre nuevo de '%s'." % tabla.Name)
        if any(x in nuevo for x in "\\:{}[]|;<>?`~"):
            raise Aviso("Revit no admite estos caracteres en un nombre: \\ : { } [ ] | ; < > ? ` ~")
        if ocupados.get(_norm(nuevo), _id(tabla.Id)) != _id(tabla.Id) or _norm(nuevo) in nuevos:
            raise Aviso("Ya existe o se repite el nombre '%s'." % nuevo)
        if _id(tabla.Id) in vistas:
            raise Aviso("La tabla '%s' está repetida en el pedido." % tabla.Name)
        vistas.add(_id(tabla.Id))
        nuevos.add(_norm(nuevo))
        plan.append((tabla, tabla.Name, nuevo))
    confirmar = args.get("confirmar") is True
    if confirmar:
        t = DB.Transaction(doc, "MCP_Table_CPR: renombrar tablas")
        t.Start()
        try:
            for tabla, _, nuevo in plan:
                tabla.Name = nuevo
            if t.Commit() != DB.TransactionStatus.Committed:
                raise Aviso("Revit rechazó el cambio. No se renombró nada.")
        finally:
            if t.HasStarted() and not t.HasEnded():
                t.RollBack()
    return {"documento": doc.Title, "aplicado": confirmar, "cambios": [
        {"id_tabla": _id(tabla.Id), "antes": antes, "despues": nuevo}
        for tabla, antes, nuevo in plan]}


def eliminar(doc, args):
    """Elimina tablas por nombre exacto. Para confirmar exige los ID de la vista previa.

    Siempre ensaya primero y revierte: si el borrado arrastrara un elemento del
    modelo, se rechaza.
    """
    _editable(doc, args)
    todas, elegidas = _tablas(doc), []
    for nombre in args["tablas"]:
        tabla = next((v for v in todas if v.Name == nombre), None)
        if tabla is None:
            raise Aviso("No existe una tabla con el nombre exacto '%s'. Parecidas: %s"
                        % (nombre, _parecidos(nombre, [v.Name for v in todas])))
        if tabla.Definition.IsKeySchedule:
            raise Aviso("'%s' es una tabla de claves: borrarla quitaría valores a los "
                        "elementos. Hazlo tú en Revit." % nombre)
        if doc.ActiveView is not None and _id(doc.ActiveView.Id) == _id(tabla.Id):
            raise Aviso("'%s' es la vista activa. Abre otra vista y repite." % nombre)
        if _id(tabla.Id) not in [_id(v.Id) for v in elegidas]:
            elegidas.append(tabla)
    laminas = {}
    for s in DB.FilteredElementCollector(doc).OfClass(DB.ScheduleSheetInstance):
        lamina = doc.GetElement(s.OwnerViewId)
        if lamina is not None:
            laminas.setdefault(_id(s.ScheduleId), []).append(
                "%s - %s" % (lamina.SheetNumber, lamina.Name))
    detalle = [{"nombre": v.Name, "id_tabla": _id(v.Id), "laminas": laminas.get(_id(v.Id), [])}
               for v in elegidas]
    ids = [v.Id for v in elegidas]
    confirmar = args.get("confirmar") is True
    if confirmar and sorted(args.get("ids") or []) != sorted(_id(i) for i in ids):
        raise Aviso("Los ID no coinciden con la vista previa. No se eliminó nada.")

    arrastrados = []
    t = DB.Transaction(doc, "MCP_Table_CPR: ensayo de borrado")
    t.Start()
    try:
        for i in ids:
            arrastrados.extend(doc.Delete(i))
    finally:
        t.RollBack()
    for i in arrastrados:
        e = doc.GetElement(i)
        if e is not None and not isinstance(e, DB.View) and e.Category is not None \
                and e.Category.CategoryType == DB.CategoryType.Model:
            raise Aviso("El borrado arrastraría el elemento %s (%s). No se eliminó nada."
                        % (_id(i), e.Category.Name))
    if confirmar:
        t = DB.Transaction(doc, "MCP_Table_CPR: eliminar tablas")
        t.Start()
        try:
            for i in ids:
                doc.Delete(i)
            if t.Commit() != DB.TransactionStatus.Committed:
                raise Aviso("Revit rechazó el borrado. No se eliminó nada.")
        finally:
            if t.HasStarted() and not t.HasEnded():
                t.RollBack()
    return {"documento": doc.Title, "eliminadas": confirmar, "tablas": detalle,
            "quedan": len(_tablas(doc))}


# ------------------------------------------------- rellenar parámetros desde Excel
def _crudo(p):
    """(tipo, valor) para Excel: texto, numero (unidades del proyecto), entero o sino."""
    if p is None:
        return None, None
    if p.StorageType == DB.StorageType.String:
        return "texto", p.AsString() or ""
    if p.StorageType == DB.StorageType.Double:
        if not p.HasValue:
            return "numero", None
        valor = p.AsDouble()
        if DB.UnitUtils.IsMeasurableSpec(p.Definition.GetDataType()):
            valor = DB.UnitUtils.ConvertFromInternalUnits(valor, p.GetUnitTypeId())
        return "numero", round(valor, 6)
    if p.StorageType == DB.StorageType.Integer:
        if p.Definition.GetDataType() == DB.SpecTypeId.Boolean.YesNo:
            return "sino", ("SI" if p.AsInteger() else "NO") if p.HasValue else None
        visible = p.AsValueString() if p.HasValue else None
        if visible and not visible.strip().lstrip("-").isdigit():
            return None, visible  # lista de opciones de Revit: no se escribe como número
        return "entero", p.AsInteger() if p.HasValue else None
    return None, p.AsValueString()


def _iguales(a, b):
    if a in (None, "") or b in (None, ""):
        return a in (None, "") and b in (None, "")
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return abs(a - b) <= 1e-6 * max(1.0, abs(a), abs(b))
    return a == b


def _escribir(p, tipo, valor):
    if tipo == "texto":
        return p.Set(TEXTO(valor or ""))
    if tipo == "sino":
        return p.Set(1 if valor == "SI" else 0)
    if tipo == "entero":
        return p.Set(int(valor))
    numero = float(valor)
    if DB.UnitUtils.IsMeasurableSpec(p.Definition.GetDataType()):
        numero = DB.UnitUtils.ConvertToInternalUnits(numero, p.GetUnitTypeId())
    return p.Set(numero)


def rellenar_leer(doc, args):
    """Elementos de la tabla con su grupo y el valor de cada columna. Solo lectura."""
    tabla = _buscar(doc, args["tabla"])
    d = tabla.Definition
    if d.IsMaterialTakeoff or d.IsKeySchedule:
        raise Aviso("'%s' es un cómputo de materiales o una tabla de claves: no se puede "
                    "rellenar." % tabla.Name)
    ids = _ids_por_filtros(doc, tabla)
    if ids is None:
        filas, _, avisos = _elementos(doc, tabla)
        if any("SIN VERIFICAR" in a or "NO están en la hoja" in a for a in avisos):
            raise Aviso("No pude determinar con certeza qué elementos están en '%s'. Agrégale la "
                        "columna con el ID del elemento." % tabla.Name)
        ids = set(f[0] for f in filas)
    columnas = [{"nombre": TEXTO(c.GetName()), "encabezado": TEXTO(c.ColumnHeading),
                 "clase": TEXTO(c.FieldType), "param": _id(c.ParameterId),
                 "suma": c.DisplayType == DB.ScheduleFieldDisplayType.Totals}
                for c in _visibles(d)]
    disponibles = _disponibles(doc, d)
    for nombre in args.get("campos_extra") or []:
        clave = _elegir(nombre, disponibles)[0]
        if clave is None:
            raise Aviso("La categoría no tiene el campo '%s'. Parecidos: %s"
                        % (nombre, _parecidos(nombre, disponibles)))
        sf = disponibles[clave][0]
        if any(c["param"] == _id(sf.ParameterId) and c["clase"] == TEXTO(sf.FieldType)
               for c in columnas):
            continue
        columnas.append({"nombre": clave, "encabezado": clave, "clase": TEXTO(sf.FieldType),
                         "param": _id(sf.ParameterId), "suma": False})
    por_elemento = args.get("por_elemento")
    if por_elemento is None:
        por_elemento = bool(d.IsItemized)
    grupos = [d.GetField(d.GetSortGroupField(i).FieldId) for i in range(d.GetSortGroupFieldCount())]
    if not por_elemento and any(TEXTO(c.FieldType) not in ("Instance", "ElementType")
                                for c in grupos):
        raise Aviso("'%s' agrupa por un campo calculado. Expórtala por elemento." % tabla.Name)
    for c in columnas:
        c.update({"tipo": None, "editable": c["clase"] in ("Instance", "ElementType")})
    elementos = []
    for e in DB.FilteredElementCollector(doc, tabla.Id).WhereElementIsNotElementType():
        if _id(e.Id) not in ids:
            continue
        fuentes = {"Instance": _params(e), "ElementType": _params(doc.GetElement(e.GetTypeId()))}
        valores = []
        for c in columnas:
            p = fuentes.get(c["clase"], {}).get(c["param"])
            tipo, valor = _crudo(p)
            c["tipo"] = c["tipo"] or tipo
            if p is None or p.IsReadOnly or tipo is None:
                c["editable"] = False
            valores.append(valor)
        clave = [_id(e.Id)] if por_elemento else [
            _valor(fuentes[TEXTO(g.FieldType)].get(_id(g.ParameterId))) or "" for g in grupos]
        elementos.append([_id(e.Id), _id(e.GetTypeId()), clave, valores])
    for c in columnas:
        c["editable"] = bool(c["editable"] and elementos)
    return {"documento": doc.Title, "tabla": tabla.Name, "id_tabla": _id(tabla.Id),
            "columnas": columnas, "elementos": elementos}


def _element_id(texto):
    """ElementId desde texto. El tipo exacto evita que Revit dude entre constructores."""
    from System import Int32, Int64
    try:
        return DB.ElementId(Int64(int(texto)))
    except TypeError:  # Revit 2023 y anteriores
        return DB.ElementId(Int32(int(texto)))


def rellenar(doc, args):
    """Revisa y, si se confirma, escribe. Un conflicto se salta; un error lo cancela todo."""
    _editable(doc, args)
    listos, conflictos, errores, sin_cambio, en_grupos = [], [], [], 0, 0
    params = {}
    for x in args["cambios"]:
        e = doc.GetElement(_element_id(x["id"]))
        falla = None
        if e is None:
            falla = "ya no existe en el modelo"
        else:
            if x["id"] not in params:
                params[x["id"]] = _params(e)
            p = params[x["id"]].get(x["param"])
            tipo, actual = _crudo(p)
            if p is None:
                falla = "no tiene el parámetro"
            elif p.IsReadOnly or tipo != x["tipo"]:
                falla = "el parámetro es de solo lectura o cambió de tipo"
            elif doc.IsWorkshared and DB.WorksharingUtils.GetCheckoutStatus(doc, e.Id) == \
                    DB.CheckoutStatus.OwnedByOtherUser:
                falla = "lo tiene tomado otro usuario"
        if falla:
            errores.append({"id": x["id"], "parametro": x["nombre"], "motivo": falla})
        elif _iguales(actual, x["nuevo"]):
            sin_cambio += 1
        elif not _iguales(actual, x["antes"]):
            conflictos.append({"id": x["id"], "parametro": x["nombre"], "exportado": x["antes"],
                               "en_revit": actual, "en_excel": x["nuevo"]})
        else:
            if e.GroupId != DB.ElementId.InvalidElementId:
                en_grupos += 1
            listos.append((p, tipo, x))
    confirmar = args.get("confirmar") is True
    if confirmar and errores:
        raise Aviso("Hay %d errores (el primero: elemento %s, '%s': %s). No se escribió nada." % (
            len(errores), errores[0]["id"], errores[0]["parametro"], errores[0]["motivo"]))
    if confirmar and listos:
        t = DB.Transaction(doc, "MCP_Table_CPR: rellenar parámetros")
        t.Start()
        try:
            for p, tipo, x in listos:
                try:
                    bien = _escribir(p, tipo, x["nuevo"])
                except Exception as e:
                    raise Aviso("Revit no aceptó '%s' en el elemento %s, '%s': %s. No se escribió "
                                "nada." % (x["nuevo"], x["id"], x["nombre"], e))
                if not bien:
                    raise Aviso("Revit no aceptó '%s' en el elemento %s, '%s'. No se escribió nada."
                                % (x["nuevo"], x["id"], x["nombre"]))
            if t.Commit() != DB.TransactionStatus.Committed:
                raise Aviso("Revit rechazó los cambios. No se escribió nada.")
        finally:
            if t.HasStarted() and not t.HasEnded():
                t.RollBack()
    return {"documento": doc.Title, "aplicado": confirmar, "por_escribir": len(listos),
            "escritos": [[x["id"], x["param"]] for _, _, x in listos] if confirmar else [],
            "sin_cambio": sin_cambio, "conflictos": conflictos, "errores": errores,
            "en_grupos_de_modelo": en_grupos}


def leer(doc, args):
    todas = _tablas(doc)
    salida = []
    for nombre in args["tablas"]:
        tabla = next((v for v in todas if _norm(v.Name) == _norm(nombre)), None)
        if tabla is None:
            raise Aviso("No existe la tabla '%s'. Parecidas: %s"
                        % (nombre, _parecidos(nombre, [v.Name for v in todas])))
        encabezados, numericos, filas = _filas(tabla)
        elementos, sin_dato, avisos = _elementos(doc, tabla)
        salida.append({"nombre": tabla.Name, "encabezados": encabezados,
                       "numericos": numericos, "filas": filas,
                       "elementos": elementos, "columnas_sin_dato_por_elemento": sin_dato,
                       "avisos_elementos": avisos,
                       "incluye_vinculos": bool(tabla.Definition.IncludeLinkedFiles),
                       "de_materiales": bool(tabla.Definition.IsMaterialTakeoff)})
    coma = doc.GetUnits().DecimalSymbol == DB.DecimalSymbol.Comma
    return {"documento": doc.Title, "separador_decimal": "," if coma else ".", "tablas": salida}


def _origen(doc, campo):
    """De dónde sale un campo: tipo, ID, GUID y si es parámetro de proyecto."""
    salida = {"tipo_de_campo": TEXTO(campo.FieldType), "id_parametro": _id(campo.ParameterId)}
    p = doc.GetElement(campo.ParameterId)
    if isinstance(p, DB.ParameterElement):
        compartido = isinstance(p, DB.SharedParameterElement)
        salida["compartido"] = compartido
        if compartido:
            salida["guid"] = TEXTO(p.GuidValue)
        salida["en_project_parameters"] = bool(doc.ParameterBindings.Contains(p.GetDefinition()))
    return salida


def _valor_filtro(doc, f, campo):
    if f.IsStringValue:
        return f.GetStringValue()
    if f.IsIntegerValue:
        return f.GetIntegerValue()
    if f.IsDoubleValue:
        numero, spec = f.GetDoubleValue(), campo.GetSpecTypeId()
        if DB.UnitUtils.IsMeasurableSpec(spec):  # Revit lo guarda en pies
            unidad = doc.GetUnits().GetFormatOptions(spec).GetUnitTypeId()
            numero = DB.UnitUtils.ConvertFromInternalUnits(numero, unidad)
        return round(numero, 6)
    if f.IsElementIdValue:
        e = doc.GetElement(f.GetElementIdValue())
        return "%s (ID %s)" % (e.Name if e is not None else "?", _id(f.GetElementIdValue()))
    return None


def _de_vista(tabla, nombre):
    p = tabla.get_Parameter(getattr(DB.BuiltInParameter, nombre))
    return p.AsValueString() if p is not None else None


def definicion(doc, args):
    """Solo lectura: campos, filtros y fase de cada tabla. No abre transacciones."""
    todas, salida = _tablas(doc), []
    for nombre in args["tablas"]:
        tabla = next((v for v in todas if _norm(v.Name) == _norm(nombre)), None)
        if tabla is None:
            raise Aviso("No existe la tabla '%s'. Parecidas: %s"
                        % (nombre, _parecidos(nombre, [v.Name for v in todas])))
        d = tabla.Definition
        cat = DB.Category.GetCategory(doc, d.CategoryId)
        columnas = []
        for i in range(d.GetFieldCount()):
            c = d.GetField(i)
            columnas.append(dict(_origen(doc, c), campo=c.GetName(),
                                 encabezado=c.ColumnHeading, oculto=bool(c.IsHidden)))
        filtros = []
        for f in d.GetFilters():
            c = d.GetField(f.FieldId)
            filtros.append(dict(_origen(doc, c), campo=c.GetName(),
                                condicion=TEXTO(f.FilterType), valor=_valor_filtro(doc, f, c)))
        usados = set(c["campo"] for c in columnas)
        actual = _configuracion(doc, tabla)
        formato = [dict((k, c[k]) for k in ("total", "alineacion", "ancho_mm", "negrita",
                                            "color_texto", "color_fondo"))
                   for c in actual["columnas"]]
        for f, c in zip(formato, actual["columnas"]):
            f.update((k, c.get(k)) for k in (
                "cursiva", "subrayado", "fuente", "tamano", "simbolo_unidad", "decimales",
                "alineacion_vertical", "borde", "borde_arriba", "borde_abajo", "borde_izquierda",
                "borde_derecha", "calculo", "encabezado_vertical", "texto_si_varia",
                "combina"))
        for c, f in zip(columnas, formato):
            c.update(f)
        repetidos = dict((n, [_origen(doc, sf) for sf in l])
                         for n, l in _disponibles(doc, d).items() if len(l) > 1 and n in usados)
        salida.append({
            "nombre": tabla.Name, "id": _id(tabla.Id),
            "categoria": cat.Name if cat is not None else "Multicategoría",
            "fase": _de_vista(tabla, "VIEW_PHASE"),
            "filtro_de_fase": _de_vista(tabla, "VIEW_PHASE_FILTER"),
            "incluye_vinculos": bool(d.IncludeLinkedFiles),
            "detalla_elementos": bool(d.IsItemized),
            "campos": columnas, "filtros": filtros,
            "clasificacion": actual["clasificacion"], "apariencia": actual["apariencia"],
            "total_general": actual["total_general"], "parametros": actual["parametros"],
            "filas_titulo": actual["filas_titulo"],
            "estilo_encabezados": actual["estilo_encabezados"],
            "estilo_titulos": actual["estilo_titulos"],
            "grupos_encabezados": actual["grupos_encabezados"],
            "campos_disponibles_con_nombre_repetido": repetidos})
    return {"documento": doc.Title, "tablas": salida}


ACCIONES = {"rellenar_leer": rellenar_leer, "rellenar": rellenar, "modificar": modificar, "renombrar": renombrar, "eliminar": eliminar, "crear_varias": crear_varias, "encabezados": encabezados, "definicion": definicion, "estado": estado, "listar": listar, "campos": campos, "crear": crear, "leer": leer}


def atender(uiapp, datos):
    try:
        if not op.isfile(ARCHIVO_CLAVE):
            raise Aviso("Falta la clave local. Ejecuta registrar.py.")
        with io.open(ARCHIVO_CLAVE, encoding="utf-8") as a:
            clave = a.read().strip()
        if not isinstance(datos, dict) or not clave or datos.get("clave") != clave:
            raise Aviso("Clave local incorrecta. Vuelve a ejecutar registrar.py.")
        version = TEXTO(uiapp.Application.VersionNumber)
        if version not in VERSIONES or datos.get("revit") not in (None, version):
            return {"ok": False, "otra_version": version}
        if datos.get("accion") == "presentarse":  # para saber qué Revit están abiertos
            uidoc = uiapp.ActiveUIDocument
            return {"ok": True, "datos": {"revit": version, "documento": _escapar(
                uidoc.Document.Title if uidoc is not None else None)}}
        accion = ACCIONES.get(datos.get("accion"))
        if accion is None:
            raise Aviso("Acción desconocida.")
        uidoc = uiapp.ActiveUIDocument
        if uidoc is None:
            raise Aviso("Revit está abierto, pero sin ningún modelo.")
        if uidoc.Document.IsFamilyDocument:
            raise Aviso("El documento activo es una familia. Abre un proyecto.")
        return {"ok": True, "datos": _escapar(accion(uidoc.Document, datos.get("args") or {}))}
    except Exception as e:
        mensaje = e.args[0] if isinstance(e, Aviso) else "Error de Revit: %s" % e
        return {"ok": False, "error": _escapar(mensaje)}


def registrar(api):
    @api.route("/accion/", methods=["POST"])
    def accion(uiapp, request):
        return routes.make_response(data=atender(uiapp, request.data))
