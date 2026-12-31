"""Prueba el servidor igual que lo usa Claude: lo arranca y llama sus herramientas."""
import asyncio
import json
import os
import sys
import tempfile
from pathlib import Path

from mcp import Client, StdioServerParameters
from mcp.client.stdio import stdio_client

AQUI = Path(__file__).parent


async def main() -> None:
    entorno = {**os.environ, "MCP_TABLE_CPR_CARPETA": str(AQUI / "ejemplo")}
    params = StdioServerParameters(command=sys.executable, args=[str(AQUI / "server.py")], env=entorno)
    a = "metrado_ejemplo.csv"
    async with Client(stdio_client(params, errlog=registro)) as c:
        print("Herramientas:", ", ".join(t.name for t in (await c.list_tools()).tools))

        async def usar(nombre, **args):
            r = await c.call_tool(nombre, args)
            assert not r.is_error, r.content
            return json.loads(r.content[0].text)

        assert (await usar("listar_archivos"))["cantidad"] == 1
        assert (await usar("describir_tabla", archivo=a))["filas"] == 9
        r = await usar("auditar_parametros", archivo=a, columna_id="ID", parametros=["Sector", "Código partida"])
        assert r["elementos_auditados"] == 7 and r["elementos_completos"] == 4, r
        r = await usar("buscar_duplicados", archivo=a, columnas_clave=["ID"], columna_id="ID")
        assert r["detalle"][0]["ids"] == ["1004", "1004"], r
        r = await usar("resumir_metrado", archivo=a, columna_cantidad="Volumen",
                       agrupar_por=["Nivel"], columna_id="ID", columna_id_madre="ID madre")
        assert r["total"] == 26.5 and r["cuadra"], r
        fuera = await c.call_tool("describir_tabla", {"archivo": "../server.py"})
        assert fuera.is_error
        print("Metrado de ejemplo: 26.50 m³ (la fila de total del archivo dice 38.00)")
    print("TODO OK")


# El servidor anota aquí sus errores; una de las pruebas provoca uno a propósito
with tempfile.TemporaryFile("w+", encoding="utf-8", errors="replace") as registro:
    try:
        asyncio.run(main())
    except BaseException:
        registro.seek(0)
        print(registro.read())
        raise
