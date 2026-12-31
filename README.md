# MCP_Table_CPR

Elaborado por: **Ing. Carlos Alberto Caparo Challco**. Versión 2.0.0, de prueba. Licencia [GPL v3](LICENSE).

Servidor MCP que crea, edita, exporta y audita tablas de planificación de Revit 2024 a 2027, y escribe parámetros en sus elementos.

Claude Desktop <-> server.py <-> pyRevit Routes (solo tu equipo) <-> MCP_Table_CPR.extension <-> Revit

## Requisitos

- Revit 2024, 2025, 2026 o 2027. Probado en Revit 2024, 2025 y 2027; Revit 2026, solo en simulación.
- pyRevit 6.4.0 o posterior, instalado en cada versión de Revit que se vaya a usar.

## Instalación

Necesitas tener pyRevit y Claude Desktop (abierto al menos una vez).

1. Descarga [INSTALAR_MCP_Table_CPR.bat](https://github.com/CarlosCPR/MCP_Table_CPR/releases/latest/download/INSTALAR_MCP_Table_CPR.bat).
2. Cierra Revit y Claude Desktop, y dale doble clic. Baja la última versión, comprueba que llegó completa y la instala en `%LOCALAPPDATA%\MCP_Table_CPR`.
3. Abre Revit con un proyecto y después Claude Desktop.

Para actualizar, repite el paso 2.

### Instalación con el ZIP

Extrae el ZIP en una carpeta fija y dale doble clic a `INSTALAR.bat`. Los pasos completos están en `GUIA_DE_INSTALACION_Y_USO.txt`. A mano, en PowerShell:

1. Instala uv: `powershell -ExecutionPolicy ByPass -c "irm https://astral.sh/uv/install.ps1 | iex"`. Cierra y abre PowerShell.
2. `cd C:\MCP_Table_CPR`
3. `uv run probar.py` debe terminar en `TODO OK`. No necesita Revit.
4. `uv run registrar.py "C:\ruta\donde\guardar\los\Excel"`. Revisa el cambio y responde `s`.
5. El instalador activa Routes Server. Si no pudo: pestaña pyRevit > Settings > Routes, actívalo y guarda.
6. Reinicia Revit y Claude Desktop por completo (también en la bandeja del sistema).

Si mueves la carpeta `MCP_Table_CPR` o cambias la extensión, repite los pasos 3, 4 y 6.

## Herramientas

| Herramienta | Qué hace |
|---|---|
| revit_estado | Verifica la conexión, dice qué modelo está activo y, con varios Revit abiertos, fija con cuál trabajar |
| revit_listar_tablas | Lista las tablas del modelo |
| revit_definicion_tabla | Solo lectura: campos, filtros, fase y origen de los parámetros de una tabla |
| revit_campos | Categorías y campos disponibles (usa una tabla temporal que revierte) |
| revit_crear_tabla | Vista previa y, con tu aprobación, crea la tabla |
| revit_cambiar_encabezados | Vista previa y, con tu aprobación, cambia títulos de columna en tablas existentes |
| revit_modificar_tablas | Vista previa y, con tu aprobación, cambia campos, filtros, clasificación, cálculo, campos combinados, formato, bordes, títulos, grupos de encabezados, fase, vínculos, plantilla y parámetros de tablas existentes |
| guardar_plantilla_formato, listar_plantillas_formato | Guardan el aspecto de una tabla (o uno descrito) para aplicarlo a otras tablas y modelos |
| revit_renombrar_tablas | Vista previa y, con tu aprobación, cambia el nombre de tablas |
| revit_eliminar_tablas | Vista previa (con láminas) y, con tu aprobación, elimina tablas; máximo 20 por pedido |
| crear_plantilla_tablas | Crea el Excel modelo para definir tablas |
| revit_crear_tablas_desde_excel | Vista previa y, con tu aprobación, crea las tablas definidas en ese Excel (todas o ninguna) |
| revit_exportar_tablas | Exporta a .xlsx: hoja de la tabla y hoja "IDs" por elemento |
| revit_exportar_para_rellenar | Exporta tablas agrupadas a un Excel para completar (amarillo = se puede llenar) |
| revit_rellenar_desde_excel | Vista previa y, con tu aprobación, escribe lo completado en los elementos; deja un Respaldo_*.xlsx que sirve para revertir |
| revit_rellenar_tabla | Vista previa y, con tu aprobación, escribe parámetros en los elementos de una tabla sin Excel, con condiciones por columna; deja respaldo |
| revit_calcular_parametro | Vista previa y, con tu aprobación, calcula una fórmula por elemento y guarda el resultado en un parámetro existente; deja respaldo |
| listar_archivos, describir_tabla | Leen las tablas de la carpeta autorizada |
| auditar_parametros | Parámetros vacíos con IDs de Revit |
| buscar_duplicados | Combinaciones repetidas |
| resumir_metrado | Suma por grupos, sin IDs repetidos ni piezas madre |

## Tabla base

`revit_crear_tabla` y la columna "Tabla base" del Excel duplican una tabla de la misma categoría con su cabecera, logo, formato y campos calculados. La original no cambia. Los textos escritos a mano en la cabecera se copian igual: la vista previa los muestra.

## Si vienes de mcp-bim

El paso 4 reemplaza la entrada `mcp-bim` de Claude Desktop y guarda la extensión anterior fuera de pyRevit, en `%USERPROFILE%\.mcp_table_cpr`. Los Excel, respaldos y plantillas de formato siguen sirviendo si indicas la misma carpeta. Claude puede volver a pedir permiso para cada herramienta, porque el nombre cambió.

## Límites

- No borra elementos. Solo escribe parámetros con revit_rellenar_desde_excel, revit_rellenar_tabla y revit_calcular_parametro; no escribe materiales, niveles ni otros que apuntan a elementos. En la cabecera agrega, quita o edita textos escritos a mano; no edita el logo. Revit no permite crear campos de fórmula en una tabla desde un programa: revit_calcular_parametro guarda el resultado como valor y hay que repetirlo si el modelo cambia. Revit no expone el estilo de línea de la cuadrícula y del contorno (Appearance): se eligen a mano. Revit guarda los bordes por celda, pero en una lámina pueden no distinguirse si la cuadrícula está activada. Todo se deshace con Ctrl+Z.
- Los filtros numéricos van en las unidades del proyecto. En campos de texto, "con_valor" descarta también los textos borrados, que Revit considera llenos.
- En un cómputo de materiales, la hoja IDs va por elemento, no por material: no sirve para sumar metrados.
- Con más de 5 tablas en un pedido de crear desde Excel o modificar, la respuesta agrupa lo que se repite para gastar menos tokens.
- La hoja de cada tabla lleva el redondeo que muestra Revit. La hoja IDs lleva el valor exacto, en unidades del proyecto, para que las sumas cuadren.
- La hoja IDs no incluye elementos de vínculos.
- Trabaja con el modelo activo del Revit que esté abierto, de 2024 a 2027. Con varios abiertos pregunta cuál usar, por año o por título del modelo, y sigue con ese hasta que se cierre o se elija otro.
- Para atender siempre un solo año, repite el paso 4 con `--revit 2024`, por ejemplo.

## Seguridad

La extensión solo atiende pedidos con la clave guardada en `%USERPROFILE%\.mcp_table_cpr\clave.txt`. No la compartas. Si Windows pregunta por el firewall para Revit, no hace falta permitir el acceso desde la red.

## Si no conecta

- Revisa que haya un proyecto abierto y ningún cuadro de diálogo ni comando en curso en Revit.
- Claude: Configuración > Desarrollador muestra el estado y los registros del servidor.
- No uses `print()` en `server.py`: corta la conexión con Claude.

## Licencia

Copyright (C) 2026 Carlos Alberto Caparo Challco.

Software libre bajo la [GNU General Public License v3](LICENSE): puedes usarlo, modificarlo y compartirlo, conservando esta licencia y la autoría. Se entrega **sin ninguna garantía**. Pruébalo primero en una copia de tu modelo y verifica los metrados antes de usarlos.

Es un proyecto independiente, sin relación con Autodesk, pyRevit ni Anthropic.
