"""Qué renglón del detalle del SAT cae en cada columna del papel."""

# Encabezado de bloque -> clave interna.
# El texto ya va normalizado (sin acentos, mayúsculas).
SECCIONES = (
    ("isr_asimilados", ("ISR RETENCIONES POR ASIMILADOS",)),
    ("isr_salarios", ("ISR RETENCIONES POR SALARIOS",)),
    ("isr_pm", ("ISR PERSONAS MORALES",)),
    ("iva_pm", ("IMPUESTO AL VALOR AGREGADO",)),
    ("iva_ret", ("IVA RETENCIONES",)),
    ("r14", ("R14",)),
    ("r15", ("R15",)),
    ("r18", ("R18",)),
    ("intereses", ("ISR RETENCIONES POR INTERESES", "R16")),
    ("isan", ("IMPUESTO SOBRE AUTOMOVILES NUEVOS", "ISAN")),
)

# Campos que se leen con el texto exacto del renglón, dentro de su bloque.
# "cual": "primero" o "ultimo".
CAMPOS = {
    "ingresos_anteriores": ("isr_pm", ("INGRESOS NOMINALES DE PERIODOS ANTERIORES",), "primero"),
    "ingresos_mes": ("isr_pm", ("INGRESOS NOMINALES",), "primero"),
    "coeficiente": ("isr_pm", ("COEFICIENTE DE UTILIDAD",), "primero"),
    "ptu": ("isr_pm", ("PTU ACUMULADA A APLICAR EN EL PERIODO", "ESTIMULO FISCAL PTU"), "primero"),
    "inventario": ("isr_pm", ("INVENTARIO ACUMULABLE",), "primero"),
    "perdidas": (
        "isr_pm",
        ("PERDIDAS FISCALES DE EJERCICIOS ANTERIORES QUE SE APLICAN EN EL PERIODO",),
        "primero",
    ),
    "estimulos": ("isr_pm", ("ESTIMULOS ACREDITABLES",), "primero"),
    "reducciones": ("isr_pm", ("REDUCCIONES",), "primero"),
    "isr_retenido": ("isr_pm", ("TOTAL DE ISR RETENIDO DEL PERIODO",), "primero"),
    "pagos_provisionales": (
        "isr_pm",
        ("PAGOS PROVISIONALES EFECTUADOS DE PERIODOS ANTERIORES",),
        "primero",
    ),
    "isr_a_favor": ("isr_pm", ("IMPUESTO A FAVOR",), "ultimo"),
    "actos_8": (
        "iva_pm",
        ("TOTAL DE LOS ACTOS O ACTIVIDADES PAGADOS A LA TASA DEL 8% DE IVA",),
        "primero",
    ),
    "actos_0": (
        "iva_pm",
        ("TOTAL DE LOS DEMAS ACTOS O ACTIVIDADES PAGADOS A LA TASA DEL 0% DE IVA",),
        "primero",
    ),
    "actos_exentos": (
        "iva_pm",
        (
            "TOTAL DE LOS ACTOS O ACTIVIDADES PAGADOS POR LOS QUE NO SE PAGARA EL IVA (EXENTOS)",
            "TOTAL DE ACTOS O ACTIVIDADES PAGADOS POR LOS QUE NO SE PAGARA EL IVA (EXENTOS)",
        ),
        "primero",
    ),
    "actos_importacion": (
        "iva_pm",
        (
            "TOTAL DE LOS ACTOS O ACTIVIDADES PAGADOS EN LA IMPORTACION DE BIENES Y SERVICIOS A LA TASA DEL 16% DE IVA",
        ),
        "primero",
    ),
    "actos_16": (
        "iva_pm",
        ("TOTAL DE LOS ACTOS O ACTIVIDADES PAGADOS A LA TASA DEL 16% DE IVA",),
        "primero",
    ),
    "valor_16": (
        "iva_pm",
        ("VALOR DE LOS ACTOS O ACTIVIDADES GRAVADOS A LA TASA DEL 16%",),
        "primero",
    ),
    "valor_8": (
        "iva_pm",
        ("VALOR DE LOS ACTOS O ACTIVIDADES GRAVADOS A LA TASA DEL 8%",),
        "primero",
    ),
    "valor_0_exportacion": (
        "iva_pm",
        ("VALOR DE LOS ACTOS O ACTIVIDADES GRAVADOS A LA TASA DEL 0% EXPORTACION",),
        "primero",
    ),
    "valor_0_otros": (
        "iva_pm",
        ("VALOR DE LOS ACTOS O ACTIVIDADES GRAVADOS A LA TASA DEL 0% OTROS",),
        "primero",
    ),
    "valor_exentos": (
        "iva_pm",
        (
            "VALOR DE LOS ACTOS O ACTIVIDADES POR LOS QUE NO SE DEBA PAGAR EL IMPUESTO (EXENTOS)",
            "VALOR ACTOS O ACTIVIDADES POR LOS QUE NO SE DEBA PAGAR EL IMPUESTO (EXENTOS)",
        ),
        "primero",
    ),
    "iva_a_cargo_total": ("iva_pm", ("TOTAL DE IVA A CARGO",), "ultimo"),
    "ajuste_reintegro": (
        "iva_pm",
        ("CANTIDAD ACTUALIZADA A REINTEGRARSE DERIVADA DEL AJUSTE",),
        "ultimo",
    ),
    "iva_retenido_contribuyente": ("iva_pm", ("IVA RETENIDO",), "ultimo"),
    "otras_cargo": ("iva_pm", ("OTRAS CANTIDADES A CARGO DEL CONTRIBUYENTE",), "ultimo"),
    "otras_favor": ("iva_pm", ("OTRAS CANTIDADES A FAVOR DEL CONTRIBUYENTE",), "ultimo"),
    "deduccion_inmediata": ("iva_pm", ("DEVOLUCION INMEDIATA OBTENIDA",), "ultimo"),
    "acreditamiento": ("iva_pm", ("ACREDITAMIENTO DEL SALDO A FAVOR DE PERIODOS ANTERIORES",), "ultimo"),
    "diferencia_cargo": ("iva_pm", ("DIFERENCIA A CARGO",), "ultimo"),
    "ieps": ("iva_pm", ("IEPS ACREDITABLE",), "ultimo"),
    "impuesto_a_cargo_iva": ("iva_pm", ("IMPUESTO A CARGO",), "ultimo"),
    "remanente": ("iva_pm", ("REMANENTE DE SALDO A FAVOR",), "ultimo"),
    "saldo_favor_iva": ("iva_pm", ("SALDO A FAVOR",), "ultimo"),
    "impuesto_a_favor_iva": ("iva_pm", ("IMPUESTO A FAVOR",), "ultimo"),
}
