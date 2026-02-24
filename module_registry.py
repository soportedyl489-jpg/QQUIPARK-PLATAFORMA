"""
module_registry.py
- Importa (o intenta importar) todos los módulos "mod_*" para que PyInstaller los incluya,
  incluso si el dashboard los carga con importlib.import_module().
- Exporta un dict MODULES con {nombre_modulo: modulo_importado o None}
"""

MODULE_NAMES = [
    # Gestión
    "mod_vehiculos",
    "mod_purgados",
    "mod_mensuales",
    "mod_lotes",
    "mod_mensuales_vencidos",

    # Configuración
    "mod_sedes",
    "mod_usuarios",
    "mod_comercios",
    "mod_convenios_detallados",
    "mod_impuestos",
    "mod_horarios",
    "mod_liberar_usuario",

    # Operación / Reportes
    "mod_reporte_descuentos",
    "mod_miscelaneos",
    "mod_liquidaciones",
    "mod_ingreso",

    # Otros que aparecen en tu proyecto (según tu captura)
    "mod_cajeros",
    "mod_pagos",
    "mod_purga_bd",
    "mod_visor_registros",
    "lotes_module",
    "mensuales_module",
]

MODULES = {}

for name in MODULE_NAMES:
    try:
        MODULES[name] = __import__(name)
    except Exception:
        MODULES[name] = None
