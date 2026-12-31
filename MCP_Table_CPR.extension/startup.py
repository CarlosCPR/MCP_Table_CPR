# -*- coding: utf-8 -*-
"""Registra la ruta de MCP_Table_CPR al iniciar pyRevit."""
from pyrevit import routes
from mcp_table_cpr import registrar

registrar(routes.API("mcp-table-cpr"))
