
"""
Genera un reporte PDF tipo semáforo por líder/madre a partir del archivo:
    Semáforo Madres Linaje.xlsx

Estructura esperada:
- Hoja "Desglose":
  Código Hija, Código Madre, Clasificación, Saldo Semáforo,
  Venta Facturada, % Deuda, Domicilio, Telefono, Email,
  Pago requerido para cambiar a amarillo,
  Pago requerido para cambiar a verde
- Hoja "General" (opcional para enriquecer):
  CodigoMadreDistribuidor, Clasificacion, Año, Semana

Reglas inferidas del archivo recibido:
- Apagado: menos de 4 hijas
- Verde: 4 o más hijas y % deuda <= 20%
- Amarillo: 4 o más hijas y 20% < % deuda <= 50%
- Rojo: 4 o más hijas y % deuda > 50%

Instalación:
    pip install pandas openpyxl reportlab

Ejemplo:
    python generar_semaforo.py "Semáforo Madres Linaje.xlsx" -o "Reporte_Semaforo.pdf"

Para generar solo líderes con 4 o más hijas:
    python generar_semaforo.py "Semáforo Madres Linaje.xlsx" -o reporte.pdf --min-hijas 4

Para limitar el PDF durante pruebas:
    python generar_semaforo.py "Semáforo Madres Linaje.xlsx" -o prueba.pdf --max-lideres 20
"""

from __future__ import annotations

import argparse
import math
from pathlib import Path
from typing import Optional

import pandas as pd
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_LEFT
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.platypus import (
    BaseDocTemplate,
    Frame,
    Image,
    PageBreak,
    PageTemplate,
    Paragraph,
    Spacer,
    Table,
    TableStyle,
)


def normalizar_columnas(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]
    return df


def a_numero(serie: pd.Series) -> pd.Series:
    return pd.to_numeric(serie, errors="coerce").fillna(0)


def clasificar_semaforo(num_hijas: int, porcentaje_deuda: float) -> str:
    if num_hijas < 4:
        return "Apagado"
    if porcentaje_deuda <= 0.20:
        return "Verde"
    if porcentaje_deuda <= 0.50:
        return "Amarillo"
    return "Rojo"


def color_semaforo(estado: str):
    return {
        "Verde": colors.HexColor("#22A447"),
        "Amarillo": colors.HexColor("#F2C94C"),
        "Rojo": colors.HexColor("#D93025"),
        "Apagado": colors.HexColor("#7A7A7A"),
    }.get(estado, colors.HexColor("#7A7A7A"))


def cargar_datos(ruta_excel: str) -> tuple[pd.DataFrame, Optional[pd.DataFrame]]:
    xls = pd.ExcelFile(ruta_excel)

    if "Desglose" not in xls.sheet_names:
        raise ValueError(
            f"No se encontró la hoja 'Desglose'. Hojas disponibles: {xls.sheet_names}"
        )

    detalle = normalizar_columnas(pd.read_excel(ruta_excel, sheet_name="Desglose"))
    general = None

    if "General" in xls.sheet_names:
        general = normalizar_columnas(pd.read_excel(ruta_excel, sheet_name="General"))

    requeridas = [
        "Código Hija",
        "Código Madre",
        "Clasificación",
        "Saldo Semáforo",
        "Venta Facturada",
    ]
    faltantes = [c for c in requeridas if c not in detalle.columns]
    if faltantes:
        raise ValueError(f"Faltan columnas en 'Desglose': {faltantes}")

    detalle["Código Hija"] = detalle["Código Hija"].astype(str).str.strip()
    detalle["Código Madre"] = detalle["Código Madre"].astype(str).str.strip()
    detalle["Clasificación"] = detalle["Clasificación"].astype(str).str.strip()

    detalle["Saldo Semáforo"] = a_numero(detalle["Saldo Semáforo"])
    detalle["Venta Facturada"] = a_numero(detalle["Venta Facturada"])

    # Evita divisiones entre cero.
    detalle["% Deuda calculado"] = (
        detalle["Saldo Semáforo"]
        .div(detalle["Venta Facturada"].replace(0, pd.NA))
        .fillna(0)
    )

    detalle["En atraso"] = detalle["Saldo Semáforo"] > 0

    return detalle, general


def construir_resumen(
    detalle: pd.DataFrame,
    general: Optional[pd.DataFrame],
) -> pd.DataFrame:
    resumen = (
        detalle.groupby("Código Madre", dropna=False)
        .agg(
            Num_Hijas=("Código Hija", "nunique"),
            Hijas_En_Atraso=("En atraso", "sum"),
            Venta_Facturada=("Venta Facturada", "sum"),
            Saldo_Vencido=("Saldo Semáforo", "sum"),
        )
        .reset_index()
    )

    resumen["Pct_Deuda"] = (
        resumen["Saldo_Vencido"]
        .div(resumen["Venta_Facturada"].replace(0, pd.NA))
        .fillna(0)
    )

    resumen["Semáforo"] = resumen.apply(
        lambda r: clasificar_semaforo(int(r["Num_Hijas"]), float(r["Pct_Deuda"])),
        axis=1,
    )

    if general is not None and "CodigoMadreDistribuidor" in general.columns:
        cols = ["CodigoMadreDistribuidor"]
        for opcional in ["Clasificacion", "Año", "Semana"]:
            if opcional in general.columns:
                cols.append(opcional)

        catalogo = general[cols].drop_duplicates("CodigoMadreDistribuidor").copy()
        catalogo["CodigoMadreDistribuidor"] = (
            catalogo["CodigoMadreDistribuidor"].astype(str).str.strip()
        )

        resumen = resumen.merge(
            catalogo,
            left_on="Código Madre",
            right_on="CodigoMadreDistribuidor",
            how="left",
        ).drop(columns=["CodigoMadreDistribuidor"])

    return resumen.sort_values(
        ["Semáforo", "Pct_Deuda", "Num_Hijas"],
        ascending=[True, False, False],
    ).reset_index(drop=True)


def moneda(valor: float) -> str:
    return f"${valor:,.2f}"


def porcentaje(valor: float) -> str:
    return f"{valor:.1%}"


def dibujar_encabezado_pie(canvas, doc):
    canvas.saveState()
    canvas.setFont("Helvetica", 7)
    canvas.setFillColor(colors.HexColor("#666666"))
    canvas.drawRightString(
        landscape(A4)[0] - 12 * mm,
        8 * mm,
        f"Página {doc.page}",
    )
    canvas.restoreState()


def construir_pdf(
    ruta_salida: str,
    resumen: pd.DataFrame,
    detalle: pd.DataFrame,
    min_hijas: int = 1,
    max_lideres: Optional[int] = None,
    incluir_detalle: bool = True,
):
    resumen_filtrado = resumen[resumen["Num_Hijas"] >= min_hijas].copy()

    if max_lideres:
        resumen_filtrado = resumen_filtrado.head(max_lideres)

    if resumen_filtrado.empty:
        raise ValueError("No hay líderes que cumplan los filtros seleccionados.")

    page_size = landscape(A4)
    doc = BaseDocTemplate(
        ruta_salida,
        pagesize=page_size,
        leftMargin=12 * mm,
        rightMargin=12 * mm,
        topMargin=12 * mm,
        bottomMargin=13 * mm,
        title="Semáforo de líderes y linaje",
        author="Reporte generado con Python",
    )

    frame = Frame(
        doc.leftMargin,
        doc.bottomMargin,
        doc.width,
        doc.height,
        id="normal",
    )
    doc.addPageTemplates(
        [PageTemplate(id="reporte", frames=[frame], onPage=dibujar_encabezado_pie)]
    )

    styles = getSampleStyleSheet()
    titulo = ParagraphStyle(
        "Titulo",
        parent=styles["Title"],
        fontName="Helvetica-Bold",
        fontSize=18,
        leading=21,
        alignment=TA_CENTER,
        textColor=colors.HexColor("#222222"),
        spaceAfter=5 * mm,
    )
    subtitulo = ParagraphStyle(
        "Subtitulo",
        parent=styles["Normal"],
        fontName="Helvetica",
        fontSize=9,
        leading=11,
        alignment=TA_CENTER,
        textColor=colors.HexColor("#555555"),
        spaceAfter=4 * mm,
    )
    etiqueta = ParagraphStyle(
        "Etiqueta",
        parent=styles["Normal"],
        fontName="Helvetica-Bold",
        fontSize=8,
        leading=10,
        textColor=colors.HexColor("#444444"),
        alignment=TA_CENTER,
    )
    valor = ParagraphStyle(
        "Valor",
        parent=styles["Normal"],
        fontName="Helvetica-Bold",
        fontSize=12,
        leading=14,
        textColor=colors.HexColor("#111111"),
        alignment=TA_CENTER,
    )
    texto = ParagraphStyle(
        "Texto",
        parent=styles["Normal"],
        fontName="Helvetica",
        fontSize=8,
        leading=10,
        alignment=TA_LEFT,
    )
    encabezado_tabla = ParagraphStyle(
        "EncabezadoTabla",
        parent=styles["Normal"],
        fontName="Helvetica-Bold",
        fontSize=7,
        leading=8,
        alignment=TA_CENTER,
        textColor=colors.white,
    )

    story = []

    total_lideres = len(resumen_filtrado)
    total_hijas = int(resumen_filtrado["Num_Hijas"].sum())

    story.append(Paragraph("Semáforo de líderes y linaje", titulo))
    story.append(
        Paragraph(
            f"Resumen de {total_lideres:,} líderes/madres y {total_hijas:,} hijas.",
            subtitulo,
        )
    )

    conteo_semaforo = (
        resumen_filtrado["Semáforo"]
        .value_counts()
        .reindex(["Verde", "Amarillo", "Rojo", "Apagado"], fill_value=0)
    )

    data_resumen = [
        [
            Paragraph("Estado", etiqueta),
            Paragraph("Líderes", etiqueta),
            Paragraph("% del total", etiqueta),
        ]
    ]
    for estado, cantidad in conteo_semaforo.items():
        data_resumen.append(
            [
                Paragraph(estado, texto),
                f"{cantidad:,}",
                porcentaje(cantidad / total_lideres),
            ]
        )

    tabla_resumen = Table(data_resumen, colWidths=[42 * mm, 35 * mm, 35 * mm])
    tabla_resumen.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#4A4A4A")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("ALIGN", (1, 1), (-1, -1), "CENTER"),
                ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#C8C8C8")),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F5F5F5")]),
                ("TOPPADDING", (0, 0), (-1, -1), 4),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
            ]
        )
    )
    story.append(tabla_resumen)
    story.append(PageBreak())

    for indice, fila in resumen_filtrado.iterrows():
        codigo_madre = str(fila["Código Madre"])
        estado = str(fila["Semáforo"])
        color_estado = color_semaforo(estado)

        clasificacion_madre = fila.get("Clasificacion", "")
        if pd.isna(clasificacion_madre):
            clasificacion_madre = ""

        semana = fila.get("Semana", "")
        anio = fila.get("Año", "")
        periodo = ""
        if not pd.isna(semana) and str(semana) != "":
            periodo = f"Semana {int(float(semana))}"
        if not pd.isna(anio) and str(anio) != "":
            periodo += f" - {int(float(anio))}" if periodo else str(int(float(anio)))

        story.append(Paragraph("Semáforo de Crédito y Cobranza", titulo))
        story.append(
            Paragraph(
                f"Líder / madre: <b>{codigo_madre}</b>"
                + (f" | Clasificación: <b>{clasificacion_madre}</b>" if clasificacion_madre else "")
                + (f" | {periodo}" if periodo else ""),
                subtitulo,
            )
        )

        # Indicador visual tipo semáforo.
        indicador = Table(
            [[Paragraph(estado.upper(), valor)]],
            colWidths=[48 * mm],
            rowHeights=[16 * mm],
        )
        indicador.setStyle(
            TableStyle(
                [
                    ("BACKGROUND", (0, 0), (0, 0), color_estado),
                    ("TEXTCOLOR", (0, 0), (0, 0), colors.white),
                    ("BOX", (0, 0), (0, 0), 1, colors.HexColor("#333333")),
                    ("VALIGN", (0, 0), (0, 0), "MIDDLE"),
                    ("ALIGN", (0, 0), (0, 0), "CENTER"),
                ]
            )
        )
        story.append(indicador)
        story.append(Spacer(1, 4 * mm))

        kpis = [
            [
                Paragraph("Número de hijas", etiqueta),
                Paragraph("Hijas en atraso", etiqueta),
                Paragraph("Venta facturada", etiqueta),
                Paragraph("Saldo vencido", etiqueta),
                Paragraph("% deuda", etiqueta),
            ],
            [
                Paragraph(f"{int(fila['Num_Hijas']):,}", valor),
                Paragraph(f"{int(fila['Hijas_En_Atraso']):,}", valor),
                Paragraph(moneda(float(fila["Venta_Facturada"])), valor),
                Paragraph(moneda(float(fila["Saldo_Vencido"])), valor),
                Paragraph(porcentaje(float(fila["Pct_Deuda"])), valor),
            ],
        ]

        tabla_kpis = Table(
            kpis,
            colWidths=[45 * mm, 45 * mm, 48 * mm, 48 * mm, 38 * mm],
            rowHeights=[9 * mm, 13 * mm],
        )
        tabla_kpis.setStyle(
            TableStyle(
                [
                    ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#EAEAEA")),
                    ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#BDBDBD")),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("ALIGN", (0, 0), (-1, -1), "CENTER"),
                ]
            )
        )
        story.append(tabla_kpis)
        story.append(Spacer(1, 5 * mm))

        if estado == "Apagado":
            mensaje = "El semáforo se encuentra apagado porque la líder tiene menos de 4 hijas."
        elif estado == "Verde":
            mensaje = "La proporción de deuda es igual o menor a 20%."
        elif estado == "Amarillo":
            mensaje = "La proporción de deuda es mayor a 20% y menor o igual a 50%."
        else:
            mensaje = "La proporción de deuda es mayor a 50%."

        story.append(Paragraph(mensaje, texto))
        story.append(Spacer(1, 4 * mm))

        if incluir_detalle:
            hijas = detalle[detalle["Código Madre"] == codigo_madre].copy()
            hijas = hijas.sort_values(
                ["Saldo Semáforo", "Venta Facturada"],
                ascending=[False, False],
            )

            encabezados = [
                "Código hija",
                "Clasificación",
                "Saldo semáforo",
                "Venta facturada",
                "% deuda",
                "Pago a amarillo",
                "Pago a verde",
                "Teléfono",
                "Email",
            ]

            data = [[Paragraph(h, encabezado_tabla) for h in encabezados]]

            for _, h in hijas.iterrows():
                pago_amarillo = h.get("Pago requerido para cambiar a amarillo", 0)
                pago_verde = h.get("Pago requerido para cambiar a verde", 0)
                telefono = h.get("Telefono", "")
                email = h.get("Email", "")

                data.append(
                    [
                        Paragraph(str(h["Código Hija"]), texto),
                        Paragraph(str(h["Clasificación"]), texto),
                        moneda(float(h["Saldo Semáforo"])),
                        moneda(float(h["Venta Facturada"])),
                        porcentaje(float(h["% Deuda calculado"])),
                        moneda(float(0 if pd.isna(pago_amarillo) else pago_amarillo)),
                        moneda(float(0 if pd.isna(pago_verde) else pago_verde)),
                        Paragraph("" if pd.isna(telefono) else str(telefono), texto),
                        Paragraph("" if pd.isna(email) else str(email), texto),
                    ]
                )

            tabla_detalle = Table(
                data,
                repeatRows=1,
                colWidths=[
                    24 * mm,
                    23 * mm,
                    28 * mm,
                    28 * mm,
                    18 * mm,
                    28 * mm,
                    26 * mm,
                    24 * mm,
                    55 * mm,
                ],
            )
            tabla_detalle.setStyle(
                TableStyle(
                    [
                        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#5A5A5A")),
                        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                        ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#C7C7C7")),
                        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F7F7F7")]),
                        ("ALIGN", (2, 1), (6, -1), "RIGHT"),
                        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                        ("FONTSIZE", (0, 1), (-1, -1), 7),
                        ("TOPPADDING", (0, 0), (-1, -1), 3),
                        ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
                    ]
                )
            )
            story.append(tabla_detalle)

        if indice != resumen_filtrado.index[-1]:
            story.append(PageBreak())

    doc.build(story)


def main():
    parser = argparse.ArgumentParser(
        description="Genera un PDF tipo semáforo por líder/madre."
    )
    parser.add_argument("excel", help="Ruta del archivo Excel de entrada.")
    parser.add_argument(
        "-o",
        "--salida",
        default="Reporte_Semaforo_Lideres.pdf",
        help="Ruta del PDF de salida.",
    )
    parser.add_argument(
        "--min-hijas",
        type=int,
        default=1,
        help="Número mínimo de hijas para incluir una líder.",
    )
    parser.add_argument(
        "--max-lideres",
        type=int,
        default=None,
        help="Límite de líderes para pruebas. Omite para procesar todas.",
    )
    parser.add_argument(
        "--sin-detalle",
        action="store_true",
        help="Genera solamente la ficha resumen, sin tabla de hijas.",
    )
    args = parser.parse_args()

    detalle, general = cargar_datos(args.excel)
    resumen = construir_resumen(detalle, general)

    construir_pdf(
        ruta_salida=args.salida,
        resumen=resumen,
        detalle=detalle,
        min_hijas=args.min_hijas,
        max_lideres=args.max_lideres,
        incluir_detalle=not args.sin_detalle,
    )

    resumen.to_excel(
        Path(args.salida).with_suffix(".resumen.xlsx"),
        index=False,
    )

    print(f"PDF generado: {args.salida}")
    print(
        f"Resumen Excel generado: {Path(args.salida).with_suffix('.resumen.xlsx')}"
    )


if __name__ == "__main__":
    main()
