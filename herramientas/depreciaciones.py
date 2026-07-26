import io
import pandas as pd
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side


# Helper para generar Excel idéntico al de tu script original
def generar_excel_depreciacion(
    metodo, concepto, encabezados, filas, info_extra
):
    wb = Workbook()
    ws = wb.active
    ws.title = "Depreciación"

    azul_relleno = PatternFill(
        start_color="1F4E79", end_color="1F4E79", fill_type="solid"
    )
    blanco_letra = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    borde_fino = Border(
        left=Side(style="thin"),
        right=Side(style="thin"),
        top=Side(style="thin"),
        bottom=Side(style="thin"),
    )
    titulo_font = Font(name="Calibri", size=14, bold=True, color="1F4E79")
    normal_font = Font(name="Calibri", size=11)
    centro = Alignment(horizontal="center", vertical="center")
    derecha = Alignment(horizontal="right", vertical="center")

    fila_actual = 1

    # Título principal
    ws.merge_cells(
        start_row=fila_actual,
        start_column=1,
        end_row=fila_actual,
        end_column=len(encabezados),
    )
    celda = ws.cell(
        row=fila_actual,
        column=1,
        value=f"DEPRECIACIÓN {metodo.upper()}: {concepto}",
    )
    celda.font = titulo_font
    celda.alignment = centro
    celda.border = borde_fino
    fila_actual += 1

    # Líneas adicionales de información
    for linea in info_extra:
        ws.merge_cells(
            start_row=fila_actual,
            start_column=1,
            end_row=fila_actual,
            end_column=len(encabezados),
        )
        celda = ws.cell(row=fila_actual, column=1, value=linea)
        celda.font = Font(name="Calibri", size=11, italic=True, color="555555")
        celda.alignment = centro
        celda.border = borde_fino
        fila_actual += 1

    fila_actual += 1

    # Encabezados
    for col, encabezado in enumerate(encabezados, 1):
        celda = ws.cell(row=fila_actual, column=col, value=encabezado)
        celda.font = blanco_letra
        celda.fill = azul_relleno
        celda.alignment = centro
        celda.border = borde_fino
    fila_actual += 1

    # Filas
    for fila_datos in filas:
        for col, valor in enumerate(fila_datos, 1):
            celda = ws.cell(row=fila_actual, column=col, value=valor)
            celda.font = normal_font
            celda.border = borde_fino
            if col == 1:
                celda.alignment = centro
            else:
                celda.alignment = derecha
        fila_actual += 1

    # Ancho de columnas
    for col in range(1, len(encabezados) + 1):
        max_len = len(str(encabezados[col - 1]))
        for fila in filas:
            if col - 1 < len(fila):
                max_len = max(max_len, len(str(fila[col - 1])))
        ws.column_dimensions[
            ws.cell(row=4, column=col).column_letter
        ].width = min(max_len + 4, 30)

    buffer = io.BytesIO()
    wb.save(buffer)
    return buffer.getvalue()


# Función para renderizar la UI en Streamlit
def render_depreciaciones(metodo_seleccionado):
    st.header(f"Módulo de Depreciación: {metodo_seleccionado}")

    col1, col2, col3 = st.columns(3)
    with col1:
        concepto = st.text_input("Concepto del activo", value="Equipo de reparto")
        valor_activo = st.number_input(
            "Valor del equipo (Costo $)", min_value=0.0, value=100000.0, step=5000.0
        )
    with col2:
        valor_residual = st.number_input(
            "Valor residual ($)", min_value=0.0, value=10000.0, step=1000.0
        )
    with col3:
        vida_util = st.number_input(
            "Vida útil (años)", min_value=1, value=5, step=1
        )

    st.markdown("---")

    v = valor_activo
    r = valor_residual
    t = vida_util

    encabezados = []
    filas = []
    info_extra = []

    # 1. LÍNEA RECTA
    if metodo_seleccionado == "Línea Recta":
        depre_anual = (v - r) / t
        valor_inicial = v
        depre_acumulada = 0

        encabezados = [
            'Periodo',
            'Valor Inicial',
            'Depreciación',
            'Dep. Acumulada',
            'Valor en Libros',
        ]

        for año in range(1, t + 1):
            v_libros = valor_inicial - depre_anual
            depre_acumulada += depre_anual
            filas.append([
                f"Año {año}",
                f"${valor_inicial:,.2f}",
                f"${depre_anual:,.2f}",
                f"${depre_acumulada:,.2f}",
                f"${v_libros:,.2f}",
            ])
            valor_inicial = v_libros

        info_extra = [
            f"Valor: ${v:,.2f} | Valor Residual: ${r:,.2f} | Vida Útil: {t} años"
        ]

    # 2. SUMA DE DÍGITOS
    elif metodo_seleccionado in [
        "Suma de Dígitos (Acelerada)",
        "Suma de Dígitos (Creciente)",
        "Suma de Dígitos de los Años",
    ]:
        sub_tipo = st.radio(
            "Selecciona el tipo de Suma de Dígitos:",
            ["Acelerada (Descendente)", "Creciente (Ascendente)"],
            horizontal=True,
        )
        acelerada = "Acelerada" in sub_tipo

        suma = sum(range(1, t + 1))
        valor_a_depreciar = v - r
        acum = 0
        tipo_str = "ACELERADA" if acelerada else "CRECIENTE"

        encabezados = [
            'Periodo',
            'Valor a Depreciar',
            'Factor',
            'Depreciación',
            'Dep. Acumulada',
            'Valor en Libros',
        ]

        for i in range(1, t + 1):
            if acelerada:
                # Factores descendentes: t, t-1, ..., 1
                factor = round((t - i + 1) / suma, 4)
            else:
                # Factores ascendentes: 1, 2, ..., t
                factor = round(i / suma, 4)

            depre = valor_a_depreciar * factor
            acum += depre
            v_libros = v - acum

            filas.append([
                f"Año {i}",
                f"${valor_a_depreciar:,.2f}",
                f"{factor:.4f}",
                f"${depre:,.2f}",
                f"${acum:,.2f}",
                f"${v_libros:,.2f}",
            ])

        info_extra = [
            f"Valor: ${v:,.2f} | Valor Residual: ${r:,.2f} | Vida Útil: {t} años",
            f"Suma de Dígitos: {suma}",
        ]
        metodo_seleccionado = f"SUMA DÍGITOS {tipo_str}"

    # 3. SALDOS DECRECIENTES
    elif metodo_seleccionado == "Saldos Decrecientes":
        factor = (1 / t) * 2

        encabezados = [
            'Periodo',
            'Base a Depreciar',
            'Factor',
            'Depreciación',
            'Dep. Acumulada',
            'Valor en Libros',
        ]

        dep_acumulada = 0
        valor_en_libros = v

        for año in range(1, t + 1):
            # Base inicial para el cálculo de este periodo
            if año == 1:
                base_depreciar = v - r
            else:
                base_depreciar = valor_en_libros

            # AJUSTE ESPECIAL DEL ÚLTIMO AÑO (Tapón para amarrar el valor residual)
            if año == t:
                dep_periodo = valor_en_libros - r
            else:
                dep_teorica = base_depreciar * factor
                # Protección por si en un año intermedio sobrepasa el residual
                if (valor_en_libros - dep_teorica) < r:
                    dep_periodo = valor_en_libros - r
                else:
                    dep_periodo = dep_teorica

            dep_acumulada += dep_periodo
            valor_en_libros = v - dep_acumulada

            filas.append([
                f"Año {año}",
                f"${base_depreciar:,.2f}",
                f"{factor:.4f}",
                f"${dep_periodo:,.2f}",
                f"${dep_acumulada:,.2f}",
                f"${valor_en_libros:,.2f}",
            ])

        info_extra = [
            f"Valor: ${v:,.2f} | Valor Residual: ${r:,.2f} | Vida Útil: {t} años",
            f"Factor Constante: {factor:.4f}",
        ]

    # 4. UNIDADES PRODUCIDAS / KILOMETRAJE
    elif metodo_seleccionado in ["Unidades Producidas", "Unidades de Producción / Kilometraje"]:
        col_m1, col_m2 = st.columns(2)
        with col_m1:
            tipo_u = st.selectbox("Métrica de Uso:", ["KM", "Unidades"])
        with col_m2:
            capacidad_total = st.number_input(
                f"Capacidad total de {tipo_u}:", min_value=1.0, value=100000.0
            )

        factor = (v - r) / capacidad_total
        st.write(f"**Factor por {tipo_u}:** `${factor:.4f}`")
        st.write(f"#### Ingresa el uso real de {tipo_u} por año:")

        usos = []
        cols = st.columns(min(t, 5))
        for año in range(1, t + 1):
            with cols[(año - 1) % 5]:
                u = st.number_input(
                    f"Año {año}",
                    min_value=0.0,
                    value=capacidad_total / t,
                    key=f"u_{año}",
                )
                usos.append(u)

        encabezados = [
            'Periodo',
            f'{tipo_u} utilizados',
            'Factor',
            'Depreciación',
            'Dep. Acumulada',
            'Valor en Libros',
        ]

        acum = 0
        for año in range(1, t + 1):
            uso_actual = usos[año - 1]
            depre = uso_actual * factor
            acum += depre
            v_libros = v - acum

            filas.append([
                f"Año {año}",
                f"{uso_actual:,.2f}",
                f"{factor:.4f}",
                f"${depre:,.2f}",
                f"${acum:,.2f}",
                f"${v_libros:,.2f}",
            ])

        info_extra = [
            f"Valor: ${v:,.2f} | Valor Residual: ${r:,.2f} | Capacidad Total: {capacidad_total:,.2f} {tipo_u}",
            f"Factor por {tipo_u}: ${factor:.4f}",
        ]
        metodo_seleccionado = f"UNIDADES {tipo_u}"

    # MOSTRAR TABLA Y DESCARGA
    if filas:
        df = pd.DataFrame(filas, columns=encabezados)

        st.write("### Tabla de Resultados")
        # hide_index=True elimina por completo el índice visual '0'
        st.dataframe(df, use_container_width=True, hide_index=True)

        excel_bytes = generar_excel_depreciacion(
            metodo_seleccionado, concepto, encabezados, filas, info_extra
        )

        st.download_button(
            label="📥 Exportar Tabla a Excel",
            data=excel_bytes,
            file_name=f"{metodo_seleccionado.replace(' ', '_')}_{concepto}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )