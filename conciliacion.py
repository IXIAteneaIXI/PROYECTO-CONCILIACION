from itertools import combinations  ## Importa combinations desde el módulo itertools para usar esas herramientas en el programa.
from pathlib import Path  ## Importa Path desde el módulo pathlib para usar esas herramientas en el programa.
import re  ## Importa el módulo re para usar sus funciones.
import unicodedata  ## Importa el módulo unicodedata para usar sus funciones.

import pandas as pd  ## Importa el módulo pandas para usar sus funciones.


##1. Archivos de entrada y salida. El programa lee todos los movimientos*.xlsx
##y banco*.xlsx que estén junto a este archivo.
CARPETA = Path(__file__).resolve().parent  ## Asigna un valor a CARPETA para usarlo más adelante.
ARCHIVO_RESULTADO = CARPETA / "informe_conciliacion.xlsx"  ## Asigna un valor a ARCHIVO_RESULTADO para usarlo más adelante.
TOLERANCIA_DIAS = 3  ## Asigna un valor a TOLERANCIA_DIAS para usarlo más adelante.
TOLERANCIA_IMPORTE = 0.01  ## Asigna un valor a TOLERANCIA_IMPORTE para usarlo más adelante.


def normalizar_texto(valor):  ## Define la función normalizar_texto; recibirá valor y ejecutará el bloque indentado.
    ##Pasa el texto a minúsculas, quita tildes y limpia espacios.
    texto = "" if pd.isna(valor) else str(valor).strip().lower()  ## Asigna un valor a texto para usarlo más adelante.
    texto = unicodedata.normalize("NFD", texto)  ## Guarda en texto el resultado de llamar a unicodedata.normalize.
    return "".join(letra for letra in texto if unicodedata.category(letra) != "Mn")  ## Devuelve este resultado a la parte del programa que llamó a la función.


def normalizar_importe(valor):  ## Define la función normalizar_importe; recibirá valor y ejecutará el bloque indentado.
    ##Convierte importes tipo 1.234,56, 1,234.56 o importes numéricos de Excel.
    if pd.isna(valor):  ## Comprueba una condición; si se cumple, ejecuta el bloque indentado: pd.isna(valor).
        return float("nan")  ## Devuelve este resultado a la parte del programa que llamó a la función.
    if isinstance(valor, (int, float)):  ## Comprueba una condición; si se cumple, ejecuta el bloque indentado: isinstance(valor, (int, float)).
        return float(valor)  ## Devuelve este resultado a la parte del programa que llamó a la función.

    texto = str(valor).strip().replace("€", "").replace(" ", "").replace("\u00a0", "")  ## Guarda en texto el resultado de llamar a str(valor).strip().replace('€', '').replace(' ', '').replace.
    negativo_parentesis = texto.startswith("(") and texto.endswith(")")  ## Asigna un valor a negativo_parentesis para usarlo más adelante.
    texto = texto.replace("(", "").replace(")", "")  ## Guarda en texto el resultado de llamar a texto.replace('(', '').replace.

    if "," in texto and "." in texto:  ## Comprueba una condición; si se cumple, ejecuta el bloque indentado: ',' in texto and '.' in texto.
        ##El último separador suele ser el decimal; el otro separa miles.
        if texto.rfind(",") > texto.rfind("."):  ## Comprueba una condición; si se cumple, ejecuta el bloque indentado: texto.rfind(',') > texto.rfind('.').
            texto = texto.replace(".", "").replace(",", ".")  ## Guarda en texto el resultado de llamar a texto.replace('.', '').replace.
        else:  ## Ejecuta esta rama alternativa cuando la condición anterior no se cumple.
            texto = texto.replace(",", "")  ## Guarda en texto el resultado de llamar a texto.replace.
    elif "," in texto:  ## Comprueba una condición; si se cumple, ejecuta el bloque indentado: ',' in texto.
        texto = texto.replace(".", "").replace(",", ".")  ## Guarda en texto el resultado de llamar a texto.replace('.', '').replace.

    try:  ## Inicia un bloque protegido: si ocurre un error, se atenderá en except.
        importe = float(texto)  ## Guarda en importe el resultado de llamar a float.
    except ValueError:  ## Captura el error indicado para poder responder sin cerrar el programa de forma inesperada.
        return float("nan")  ## Devuelve este resultado a la parte del programa que llamó a la función.
    return -importe if negativo_parentesis else importe  ## Devuelve este resultado a la parte del programa que llamó a la función.


def buscar_columna(datos, nombre):  ## Define la función buscar_columna; recibirá datos, nombre y ejecutará el bloque indentado.
    ##Encuentra una columna aunque cambien las mayúsculas o los espacios.
    buscada = normalizar_texto(nombre)  ## Guarda en buscada el resultado de llamar a normalizar_texto.
    for columna in datos.columns:  ## Repite el bloque una vez por cada elemento de datos.columns.
        if normalizar_texto(columna) == buscada:  ## Comprueba una condición; si se cumple, ejecuta el bloque indentado: normalizar_texto(columna) == buscada.
            return columna  ## Devuelve este resultado a la parte del programa que llamó a la función.
    return None  ## Devuelve este resultado a la parte del programa que llamó a la función.


def preparar_excel(ruta, tipo, hoja=0):  ## Define la función preparar_excel; recibirá ruta, tipo, hoja y ejecutará el bloque indentado.
    ##Lee el Excel y deja fecha, importe y textos en formatos comparables.
    if tipo not in ("contabilidad", "banco"):  ## Comprueba una condición; si se cumple, ejecuta el bloque indentado: tipo not in ('contabilidad', 'banco').
        raise ValueError("tipo debe ser 'contabilidad' o 'banco'")  ## Lanza un error para detener el proceso y explicar qué dato o situación no sirve.

    datos = pd.read_excel(ruta, sheet_name=hoja)  ## Guarda en datos el resultado de llamar a pd.read_excel.
    datos.columns = [str(columna).strip() for columna in datos.columns]  ## Asigna un valor a datos.columns para usarlo más adelante.
    columna_fecha = buscar_columna(datos, "Fecha" if tipo == "contabilidad" else "Fecha valor")  ## Guarda en columna_fecha el resultado de llamar a buscar_columna.
    columna_importe = buscar_columna(datos, "Importe")  ## Guarda en columna_importe el resultado de llamar a buscar_columna.
    columna_concepto = buscar_columna(datos, "Concepto")  ## Guarda en columna_concepto el resultado de llamar a buscar_columna.
    if not columna_fecha or not columna_importe or not columna_concepto:  ## Comprueba una condición; si se cumple, ejecuta el bloque indentado: not columna_fecha or not columna_importe or (not columna_concepto).
        raise ValueError(  ## Lanza un error para detener el proceso y explicar qué dato o situación no sirve.
            f"{Path(ruta).name}: se necesitan las columnas Fecha/Fecha valor, Importe y Concepto"  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
        )  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.

    datos["_fecha"] = pd.to_datetime(datos[columna_fecha], dayfirst=True, errors="coerce")  ## Guarda en datos['_fecha'] el resultado de llamar a pd.to_datetime.
    datos["_importe"] = datos[columna_importe].apply(normalizar_importe)  ## Guarda en datos['_importe'] el resultado de llamar a datos[columna_importe].apply.
    datos["_concepto"] = datos[columna_concepto].fillna("").astype(str).str.strip()  ## Guarda en datos['_concepto'] el resultado de llamar a datos[columna_concepto].fillna('').astype(str).str.strip.
    datos["_concepto_normalizado"] = datos["_concepto"].apply(normalizar_texto)  ## Guarda en datos['_concepto_normalizado'] el resultado de llamar a datos['_concepto'].apply.
    datos["_tercero"] = ""  ## Asigna un valor a datos['_tercero'] para usarlo más adelante.

    columna_tercero = buscar_columna(datos, "Cliente/Proveedor")  ## Guarda en columna_tercero el resultado de llamar a buscar_columna.
    if columna_tercero:  ## Comprueba una condición; si se cumple, ejecuta el bloque indentado: columna_tercero.
        datos["_tercero"] = datos[columna_tercero].fillna("").astype(str).str.strip()  ## Guarda en datos['_tercero'] el resultado de llamar a datos[columna_tercero].fillna('').astype(str).str.strip.
    datos["_tercero_normalizado"] = datos["_tercero"].apply(normalizar_texto)  ## Guarda en datos['_tercero_normalizado'] el resultado de llamar a datos['_tercero'].apply.

    columna_factura = buscar_columna(datos, "Factura") if tipo == "contabilidad" else None  ## Asigna un valor a columna_factura para usarlo más adelante.
    if columna_factura:  ## Comprueba una condición; si se cumple, ejecuta el bloque indentado: columna_factura.
        datos["_factura"] = datos[columna_factura].fillna("").astype(str).str.strip()  ## Guarda en datos['_factura'] el resultado de llamar a datos[columna_factura].fillna('').astype(str).str.strip.
    elif tipo == "contabilidad":  ## Comprueba una condición; si se cumple, ejecuta el bloque indentado: tipo == 'contabilidad'.
        ##Si no hay una columna Factura separada, el concepto contiene la referencia.
        datos["_factura"] = datos["_concepto"].astype(str).str.strip()  ## Guarda en datos['_factura'] el resultado de llamar a datos['_concepto'].astype(str).str.strip.
    else:  ## Ejecuta esta rama alternativa cuando la condición anterior no se cumple.
        datos["_factura"] = ""  ## Asigna un valor a datos['_factura'] para usarlo más adelante.

    datos["_factura_normalizada"] = datos["_factura"].apply(normalizar_texto)  ## Guarda en datos['_factura_normalizada'] el resultado de llamar a datos['_factura'].apply.
    datos["_archivo"] = Path(ruta).name  ## Asigna un valor a datos['_archivo'] para usarlo más adelante.
    datos["_fila_excel"] = range(2, len(datos) + 2)  ## Guarda en datos['_fila_excel'] el resultado de llamar a range.
    return datos  ## Devuelve este resultado a la parte del programa que llamó a la función.


def cargar_archivos(patron, tipo):  ## Define la función cargar_archivos; recibirá patron, tipo y ejecutará el bloque indentado.
    ##Permite usar varios archivos bancarios (o contables) en la misma ejecución.
    rutas = sorted(CARPETA.glob(patron))  ## Guarda en rutas el resultado de llamar a sorted.
    if not rutas:  ## Comprueba una condición; si se cumple, ejecuta el bloque indentado: not rutas.
        raise FileNotFoundError(f"No se encontraron archivos con el patrón {patron}")  ## Lanza un error para detener el proceso y explicar qué dato o situación no sirve.
    partes = [preparar_excel(ruta, tipo) for ruta in rutas]  ## Asigna un valor a partes para usarlo más adelante.
    return pd.concat(partes, ignore_index=True)  ## Devuelve este resultado a la parte del programa que llamó a la función.


def fecha_dentro_de_tolerancia(fecha_a, fecha_b):  ## Define la función fecha_dentro_de_tolerancia; recibirá fecha_a, fecha_b y ejecutará el bloque indentado.
    ##Fechas inválidas nunca se consideran una coincidencia automática.
    if pd.isna(fecha_a) or pd.isna(fecha_b):  ## Comprueba una condición; si se cumple, ejecuta el bloque indentado: pd.isna(fecha_a) or pd.isna(fecha_b).
        return False  ## Devuelve este resultado a la parte del programa que llamó a la función.
    return abs((fecha_a - fecha_b).days) <= TOLERANCIA_DIAS  ## Devuelve este resultado a la parte del programa que llamó a la función.


def misma_direccion(importe_a, importe_b):  ## Define la función misma_direccion; recibirá importe_a, importe_b y ejecutará el bloque indentado.
    ##No cruza un cobro positivo con un pago negativo.
    return (importe_a > 0) == (importe_b > 0) and importe_a != 0 and importe_b != 0  ## Devuelve este resultado a la parte del programa que llamó a la función.


def buscar_subconjunto_exacto(candidatos, objetivo):  ## Define la función buscar_subconjunto_exacto; recibirá candidatos, objetivo y ejecutará el bloque indentado.
    ##Busca una combinación pequeña de pagos que complete exactamente la factura.
    maximo = min(len(candidatos), 12)  ## Guarda en maximo el resultado de llamar a min.
    for cantidad in range(1, maximo + 1):  ## Repite el bloque una vez por cada elemento de range(1, maximo + 1).
        for grupo in combinations(candidatos, cantidad):  ## Repite el bloque una vez por cada elemento de combinations(candidatos, cantidad).
            total = round(sum(fila["_importe"] for fila in grupo), 2)  ## Guarda en total el resultado de llamar a round.
            if abs(total - objetivo) <= TOLERANCIA_IMPORTE:  ## Comprueba una condición; si se cumple, ejecuta el bloque indentado: abs(total - objetivo) <= TOLERANCIA_IMPORTE.
                return list(grupo)  ## Devuelve este resultado a la parte del programa que llamó a la función.
    return None  ## Devuelve este resultado a la parte del programa que llamó a la función.


def conciliar(contabilidad, banco):  ## Define la función conciliar; recibirá contabilidad, banco y ejecutará el bloque indentado.
    ##Copia los datos y añade campos internos para controlar importes pendientes.
    asientos = contabilidad.to_dict("records")  ## Guarda en asientos el resultado de llamar a contabilidad.to_dict.
    movimientos = banco.to_dict("records")  ## Guarda en movimientos el resultado de llamar a banco.to_dict.
    for numero, asiento in enumerate(asientos, start=1):  ## Repite el bloque una vez por cada elemento de enumerate(asientos, start=1).
        asiento["_id"] = f"A{numero:03d}"  ## Asigna un valor a asiento['_id'] para usarlo más adelante.
        asiento["_pagado"] = 0.0  ## Asigna un valor a asiento['_pagado'] para usarlo más adelante.
        asiento["_movimientos"] = []  ## Asigna un valor a asiento['_movimientos'] para usarlo más adelante.
        asiento["_motivo_revision"] = ""  ## Asigna un valor a asiento['_motivo_revision'] para usarlo más adelante.
    for numero, movimiento in enumerate(movimientos, start=1):  ## Repite el bloque una vez por cada elemento de enumerate(movimientos, start=1).
        movimiento["_id"] = f"B{numero:03d}"  ## Asigna un valor a movimiento['_id'] para usarlo más adelante.
        movimiento["_usado"] = False  ## Asigna un valor a movimiento['_usado'] para usarlo más adelante.
        movimiento["_aplicado"] = 0.0  ## Asigna un valor a movimiento['_aplicado'] para usarlo más adelante.
        movimiento["_asientos"] = []  ## Asigna un valor a movimiento['_asientos'] para usarlo más adelante.
        movimiento["_motivo_revision"] = ""  ## Asigna un valor a movimiento['_motivo_revision'] para usarlo más adelante.

    ##Una fila incompleta no se descarta: queda visible para revisión.
    for asiento in asientos:  ## Repite el bloque una vez por cada elemento de asientos.
        if pd.isna(asiento["_fecha"]) or pd.isna(asiento["_importe"]):  ## Comprueba una condición; si se cumple, ejecuta el bloque indentado: pd.isna(asiento['_fecha']) or pd.isna(asiento['_importe']).
            asiento["_motivo_revision"] = "Falta una fecha válida o un importe numérico"  ## Asigna un valor a asiento['_motivo_revision'] para usarlo más adelante.
    for movimiento in movimientos:  ## Repite el bloque una vez por cada elemento de movimientos.
        if pd.isna(movimiento["_fecha"]) or pd.isna(movimiento["_importe"]):  ## Comprueba una condición; si se cumple, ejecuta el bloque indentado: pd.isna(movimiento['_fecha']) or pd.isna(movimiento['_importe']).
            movimiento["_motivo_revision"] = "Falta una fecha válida o un importe numérico"  ## Asigna un valor a movimiento['_motivo_revision'] para usarlo más adelante.

    def asignar(asiento, movimiento, importe_aplicado=None):  ## Define la función asignar; recibirá asiento, movimiento, importe_aplicado y ejecutará el bloque indentado.
        ##Relaciona un importe bancario con un apunte y marca el movimiento como usado.
        if importe_aplicado is None:  ## Comprueba una condición; si se cumple, ejecuta el bloque indentado: importe_aplicado is None.
            importe_aplicado = movimiento["_importe"]  ## Asigna un valor a importe_aplicado para usarlo más adelante.
        asiento["_pagado"] = round(asiento["_pagado"] + importe_aplicado, 2)  ## Guarda en asiento['_pagado'] el resultado de llamar a round.
        movimiento["_aplicado"] = round(movimiento["_aplicado"] + importe_aplicado, 2)  ## Guarda en movimiento['_aplicado'] el resultado de llamar a round.
        asiento["_movimientos"].append(movimiento["_id"])  ## Ejecuta la llamada a asiento['_movimientos'].append.
        movimiento["_asientos"].append(asiento["_id"])  ## Ejecuta la llamada a movimiento['_asientos'].append.
        movimiento["_usado"] = True  ## Asigna un valor a movimiento['_usado'] para usarlo más adelante.

    ##1:N: un movimiento bancario liquida varias facturas con referencias explícitas.
    for movimiento in movimientos:  ## Repite el bloque una vez por cada elemento de movimientos.
        if movimiento["_motivo_revision"] or pd.isna(movimiento["_importe"]):  ## Comprueba una condición; si se cumple, ejecuta el bloque indentado: movimiento['_motivo_revision'] or pd.isna(movimiento['_importe']).
            continue  ## Forma parte del bloque que procesa y organiza los datos.
        concepto_banco = movimiento["_concepto_normalizado"]  ## Asigna un valor a concepto_banco para usarlo más adelante.
        relacionados = [  ## Asigna un valor a relacionados para usarlo más adelante.
            asiento for asiento in asientos  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
            if asiento["_pagado"] == 0  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
            and asiento["_factura_normalizada"]  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
            and asiento["_factura_normalizada"] in concepto_banco  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
            and fecha_dentro_de_tolerancia(asiento["_fecha"], movimiento["_fecha"])  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
            and misma_direccion(asiento["_importe"], movimiento["_importe"])  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
        ]  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
        if len(relacionados) > 1:  ## Comprueba una condición; si se cumple, ejecuta el bloque indentado: len(relacionados) > 1.
            total_facturas = round(sum(asiento["_importe"] for asiento in relacionados), 2)  ## Guarda en total_facturas el resultado de llamar a round.
            if abs(total_facturas - movimiento["_importe"]) <= TOLERANCIA_IMPORTE:  ## Comprueba una condición; si se cumple, ejecuta el bloque indentado: abs(total_facturas - movimiento['_importe']) <= TOLERANCIA_IMPORTE.
                for asiento in relacionados:  ## Repite el bloque una vez por cada elemento de relacionados.
                    asignar(asiento, movimiento, asiento["_importe"])  ## Ejecuta la llamada a asignar.
            else:  ## Ejecuta esta rama alternativa cuando la condición anterior no se cumple.
                movimiento["_motivo_revision"] = "La remesa cita varias facturas, pero los importes no suman el total"  ## Asigna un valor a movimiento['_motivo_revision'] para usarlo más adelante.

    ##N:1: varios movimientos con la misma factura completan o abonan parcialmente un apunte.
    for asiento in asientos:  ## Repite el bloque una vez por cada elemento de asientos.
        if asiento["_pagado"] != 0 or asiento["_motivo_revision"] or pd.isna(asiento["_importe"]):  ## Comprueba una condición; si se cumple, ejecuta el bloque indentado: asiento['_pagado'] != 0 or asiento['_motivo_revision'] or pd.isna(asiento['_importe']).
            continue  ## Forma parte del bloque que procesa y organiza los datos.
        referencia = asiento["_factura_normalizada"]  ## Asigna un valor a referencia para usarlo más adelante.
        if not referencia:  ## Comprueba una condición; si se cumple, ejecuta el bloque indentado: not referencia.
            continue  ## Forma parte del bloque que procesa y organiza los datos.
        citados = [  ## Asigna un valor a citados para usarlo más adelante.
            movimiento for movimiento in movimientos  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
            if not movimiento["_usado"]  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
            and referencia in movimiento["_concepto_normalizado"]  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
            and not pd.isna(movimiento["_importe"])  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
        ]  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
        candidatos = [  ## Asigna un valor a candidatos para usarlo más adelante.
            movimiento for movimiento in citados  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
            if fecha_dentro_de_tolerancia(asiento["_fecha"], movimiento["_fecha"])  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
            and misma_direccion(asiento["_importe"], movimiento["_importe"])  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
        ]  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
        total_candidatos = round(sum(m["_importe"] for m in candidatos), 2)  ## Guarda en total_candidatos el resultado de llamar a round.
        grupo_exacto = buscar_subconjunto_exacto(candidatos, asiento["_importe"])  ## Guarda en grupo_exacto el resultado de llamar a buscar_subconjunto_exacto.

        if grupo_exacto:  ## Comprueba una condición; si se cumple, ejecuta el bloque indentado: grupo_exacto.
            for movimiento in grupo_exacto:  ## Repite el bloque una vez por cada elemento de grupo_exacto.
                asignar(asiento, movimiento)  ## Ejecuta la llamada a asignar.
        elif candidatos and abs(total_candidatos) < abs(asiento["_importe"]):  ## Comprueba una condición; si se cumple, ejecuta el bloque indentado: candidatos and abs(total_candidatos) < abs(asiento['_importe']).
            ##Se guarda el pago parcial y el resto aparecerá como pendiente.
            for movimiento in candidatos:  ## Repite el bloque una vez por cada elemento de candidatos.
                asignar(asiento, movimiento)  ## Ejecuta la llamada a asignar.
        elif candidatos and abs(total_candidatos) > abs(asiento["_importe"]):  ## Comprueba una condición; si se cumple, ejecuta el bloque indentado: candidatos and abs(total_candidatos) > abs(asiento['_importe']).
            asiento["_motivo_revision"] = "Los movimientos con esa factura superan el importe contable"  ## Asigna un valor a asiento['_motivo_revision'] para usarlo más adelante.
            for movimiento in candidatos:  ## Repite el bloque una vez por cada elemento de candidatos.
                movimiento["_motivo_revision"] = asiento["_motivo_revision"]  ## Asigna un valor a movimiento['_motivo_revision'] para usarlo más adelante.
        elif citados and not candidatos:  ## Comprueba una condición; si se cumple, ejecuta el bloque indentado: citados and (not candidatos).
            asiento["_motivo_revision"] = "La referencia existe, pero la fecha o el signo no coincide"  ## Asigna un valor a asiento['_motivo_revision'] para usarlo más adelante.
            for movimiento in citados:  ## Repite el bloque una vez por cada elemento de citados.
                movimiento["_motivo_revision"] = asiento["_motivo_revision"]  ## Asigna un valor a movimiento['_motivo_revision'] para usarlo más adelante.

    ##Búsqueda aproximada: tercero y fecha deben coincidir; después se compara concepto e importe.
    for asiento in asientos:  ## Repite el bloque una vez por cada elemento de asientos.
        if asiento["_motivo_revision"] or pd.isna(asiento["_importe"]):  ## Omite apuntes con errores de datos o ya marcados para revisión.
            continue  ## Forma parte del bloque que procesa y organiza los datos.
        pendiente = round(asiento["_importe"] - asiento["_pagado"], 2)  ## Calcula cuánto falta después de cualquier pago parcial encontrado.
        if abs(pendiente) <= TOLERANCIA_IMPORTE:  ## Comprueba si ya se ha cubierto prácticamente todo el importe.
            continue  ## Pasa al siguiente apunte cuando ya no queda saldo por conciliar.
        posibles = []  ## Asigna un valor a posibles para usarlo más adelante.
        for movimiento in movimientos:  ## Repite el bloque una vez por cada elemento de movimientos.
            if movimiento["_usado"] or movimiento["_motivo_revision"] or pd.isna(movimiento["_importe"]):  ## Comprueba una condición; si se cumple, ejecuta el bloque indentado: movimiento['_usado'] or movimiento['_motivo_revision'] or pd.isna(movimiento['_importe']).
                continue  ## Forma parte del bloque que procesa y organiza los datos.
            if not fecha_dentro_de_tolerancia(asiento["_fecha"], movimiento["_fecha"]):  ## Comprueba una condición; si se cumple, ejecuta el bloque indentado: not fecha_dentro_de_tolerancia(asiento['_fecha'], movimiento['_fecha']).
                continue  ## Forma parte del bloque que procesa y organiza los datos.
            tercero_igual = (  ## Asigna un valor a tercero_igual para usarlo más adelante.
                asiento["_tercero_normalizado"]  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
                and asiento["_tercero_normalizado"] == movimiento["_tercero_normalizado"]  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
            )  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
            palabras_a = set(re.findall(r"[a-z0-9]+", asiento["_concepto_normalizado"]))  ## Guarda en palabras_a el resultado de llamar a set.
            palabras_b = set(re.findall(r"[a-z0-9]+", movimiento["_concepto_normalizado"]))  ## Guarda en palabras_b el resultado de llamar a set.
            conceptos_parecidos = len((palabras_a - {asiento["_factura_normalizada"]}) & palabras_b) > 0  ## Asigna un valor a conceptos_parecidos para usarlo más adelante.
            if tercero_igual or conceptos_parecidos:  ## Comprueba una condición; si se cumple, ejecuta el bloque indentado: tercero_igual or conceptos_parecidos.
                posibles.append((movimiento, bool(tercero_igual), bool(conceptos_parecidos)))  ## Ejecuta la llamada a posibles.append.

        if len(posibles) == 1:  ## Comprueba una condición; si se cumple, ejecuta el bloque indentado: len(posibles) == 1.
            movimiento, _, _ = posibles[0]  ## Asigna un valor a (movimiento, _, _) para usarlo más adelante.
            if not misma_direccion(pendiente, movimiento["_importe"]):  ## Comprueba una condición; si se cumple, ejecuta el bloque indentado: not misma_direccion(pendiente, movimiento['_importe']).
                asiento["_motivo_revision"] = "El posible movimiento tiene signo contrario"  ## Asigna un valor a asiento['_motivo_revision'] para usarlo más adelante.
                movimiento["_motivo_revision"] = asiento["_motivo_revision"]  ## Asigna un valor a movimiento['_motivo_revision'] para usarlo más adelante.
            elif abs(movimiento["_importe"]) <= abs(pendiente):  ## Comprueba una condición; si se cumple, ejecuta el bloque indentado: abs(movimiento['_importe']) <= abs(pendiente).
                asignar(asiento, movimiento)  ## Ejecuta la llamada a asignar.
            else:  ## Ejecuta esta rama alternativa cuando la condición anterior no se cumple.
                asiento["_motivo_revision"] = "El posible movimiento supera el importe pendiente"  ## Asigna un valor a asiento['_motivo_revision'] para usarlo más adelante.
                movimiento["_motivo_revision"] = asiento["_motivo_revision"]  ## Asigna un valor a movimiento['_motivo_revision'] para usarlo más adelante.
        elif len(posibles) > 1:  ## Comprueba una condición; si se cumple, ejecuta el bloque indentado: len(posibles) > 1.
            asiento["_motivo_revision"] = "Hay varios movimientos posibles; se necesita elegir manualmente"  ## Asigna un valor a asiento['_motivo_revision'] para usarlo más adelante.
            for movimiento, _, _ in posibles:  ## Repite el bloque una vez por cada elemento de posibles.
                movimiento["_motivo_revision"] = asiento["_motivo_revision"]  ## Asigna un valor a movimiento['_motivo_revision'] para usarlo más adelante.

    ##Se crea el detalle contable y se asigna un estado claro a cada fila.
    detalle_contable = []  ## Asigna un valor a detalle_contable para usarlo más adelante.
    for asiento in asientos:  ## Repite el bloque una vez por cada elemento de asientos.
        importe = asiento["_importe"]  ## Asigna un valor a importe para usarlo más adelante.
        pagado = round(asiento["_pagado"], 2)  ## Guarda en pagado el resultado de llamar a round.
        pendiente = round(importe - pagado, 2) if not pd.isna(importe) else float("nan")  ## Asigna un valor a pendiente para usarlo más adelante.
        if not pd.isna(importe) and abs(pendiente) <= TOLERANCIA_IMPORTE:  ## Comprueba una condición; si se cumple, ejecuta el bloque indentado: not pd.isna(importe) and abs(pendiente) <= TOLERANCIA_IMPORTE.
            estado = "CONCILIADO"  ## Asigna un valor a estado para usarlo más adelante.
        elif pagado != 0:  ## Comprueba una condición; si se cumple, ejecuta el bloque indentado: pagado != 0.
            estado = "CONCILIACIÓN PARCIAL"  ## Asigna un valor a estado para usarlo más adelante.
        elif asiento["_motivo_revision"]:  ## Comprueba una condición; si se cumple, ejecuta el bloque indentado: asiento['_motivo_revision'].
            estado = "REVISIÓN MANUAL"  ## Asigna un valor a estado para usarlo más adelante.
        else:  ## Ejecuta esta rama alternativa cuando la condición anterior no se cumple.
            estado = "PENDIENTE DE CONCILIAR"  ## Asigna un valor a estado para usarlo más adelante.
        movimientos_relacionados = [  ## Asigna un valor a movimientos_relacionados para usarlo más adelante.
            movimiento for movimiento in movimientos  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
            if movimiento["_id"] in asiento["_movimientos"]  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
        ]  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
        if len(movimientos_relacionados) > 1:  ## Comprueba una condición; si se cumple, ejecuta el bloque indentado: len(movimientos_relacionados) > 1.
            tipo_conciliacion = "N:1"  ## Asigna un valor a tipo_conciliacion para usarlo más adelante.
        elif movimientos_relacionados and len(movimientos_relacionados[0]["_asientos"]) > 1:  ## Comprueba una condición; si se cumple, ejecuta el bloque indentado: movimientos_relacionados and len(movimientos_relacionados[0]['_asientos']) > 1.
            tipo_conciliacion = "1:N"  ## Asigna un valor a tipo_conciliacion para usarlo más adelante.
        elif movimientos_relacionados:  ## Comprueba una condición; si se cumple, ejecuta el bloque indentado: movimientos_relacionados.
            tipo_conciliacion = "1:1"  ## Asigna un valor a tipo_conciliacion para usarlo más adelante.
        else:  ## Ejecuta esta rama alternativa cuando la condición anterior no se cumple.
            tipo_conciliacion = ""  ## Asigna un valor a tipo_conciliacion para usarlo más adelante.
        detalle_contable.append({  ## Ejecuta la llamada a detalle_contable.append.
            "ID asiento": asiento["_id"], "Fecha": asiento["_fecha"], "Factura": asiento["_factura"],  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
            "Importe contable": importe, "Importe conciliado": pagado, "Importe pendiente": pendiente,  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
            "Cliente/Proveedor": asiento["_tercero"], "Concepto": asiento["_concepto"],  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
            "Movimientos banco": ", ".join(asiento["_movimientos"]),  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
            "Tipo conciliación": tipo_conciliacion, "Estado": estado,  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
            "Motivo": asiento["_motivo_revision"], "Archivo origen": asiento["_archivo"],  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
            "Fila Excel": asiento["_fila_excel"],  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
        })  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.

    ##Los movimientos sin usar quedan visibles como revisión manual o sin correspondencia.
    detalle_banco = []  ## Asigna un valor a detalle_banco para usarlo más adelante.
    for movimiento in movimientos:  ## Repite el bloque una vez por cada elemento de movimientos.
        aplicado = movimiento["_aplicado"]  ## Asigna un valor a aplicado para usarlo más adelante.
        if movimiento["_usado"]:  ## Comprueba una condición; si se cumple, ejecuta el bloque indentado: movimiento['_usado'].
            estado = "CONCILIADO"  ## Asigna un valor a estado para usarlo más adelante.
        elif movimiento["_motivo_revision"]:  ## Comprueba una condición; si se cumple, ejecuta el bloque indentado: movimiento['_motivo_revision'].
            estado = "REVISIÓN MANUAL"  ## Asigna un valor a estado para usarlo más adelante.
        else:  ## Ejecuta esta rama alternativa cuando la condición anterior no se cumple.
            estado = "SIN CORRESPONDENCIA"  ## Asigna un valor a estado para usarlo más adelante.
        asientos_relacionados = [  ## Asigna un valor a asientos_relacionados para usarlo más adelante.
            asiento for asiento in asientos if asiento["_id"] in movimiento["_asientos"]  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
        ]  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
        if len(asientos_relacionados) > 1:  ## Comprueba una condición; si se cumple, ejecuta el bloque indentado: len(asientos_relacionados) > 1.
            tipo_conciliacion = "1:N"  ## Asigna un valor a tipo_conciliacion para usarlo más adelante.
        elif asientos_relacionados and len(asientos_relacionados[0]["_movimientos"]) > 1:  ## Comprueba una condición; si se cumple, ejecuta el bloque indentado: asientos_relacionados and len(asientos_relacionados[0]['_movimientos']) > 1.
            tipo_conciliacion = "N:1"  ## Asigna un valor a tipo_conciliacion para usarlo más adelante.
        elif asientos_relacionados:  ## Comprueba una condición; si se cumple, ejecuta el bloque indentado: asientos_relacionados.
            tipo_conciliacion = "1:1"  ## Asigna un valor a tipo_conciliacion para usarlo más adelante.
        else:  ## Ejecuta esta rama alternativa cuando la condición anterior no se cumple.
            tipo_conciliacion = ""  ## Asigna un valor a tipo_conciliacion para usarlo más adelante.
        detalle_banco.append({  ## Ejecuta la llamada a detalle_banco.append.
            "ID movimiento": movimiento["_id"], "Fecha valor": movimiento["_fecha"],  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
            "Importe banco": movimiento["_importe"], "Importe aplicado": aplicado,  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
            "Cliente/Proveedor": movimiento["_tercero"], "Concepto": movimiento["_concepto"],  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
            "Apuntes relacionados": ", ".join(movimiento["_asientos"]),  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
            "Tipo conciliación": tipo_conciliacion, "Estado": estado,  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
            "Motivo": movimiento["_motivo_revision"], "Archivo origen": movimiento["_archivo"],  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
            "Fila Excel": movimiento["_fila_excel"],  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
        })  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.

    return pd.DataFrame(detalle_contable), pd.DataFrame(detalle_banco)  ## Devuelve este resultado a la parte del programa que llamó a la función.


def generar_informe(detalle_contable, detalle_banco):  ## Define la función generar_informe; recibirá detalle_contable, detalle_banco y ejecutará el bloque indentado.
    ##Resume resultados y guarda el detalle en hojas separadas del Excel final.
    estados = detalle_contable["Estado"].value_counts().to_dict()  ## Guarda en estados el resultado de llamar a detalle_contable['Estado'].value_counts().to_dict.
    tipos = detalle_contable["Tipo conciliación"].value_counts().to_dict()  ## Guarda en tipos el resultado de llamar a detalle_contable['Tipo conciliación'].value_counts().to_dict.
    conciliado = detalle_contable[detalle_contable["Estado"] == "CONCILIADO"]  ## Asigna un valor a conciliado para usarlo más adelante.
    informe = pd.DataFrame([  ## Guarda en informe el resultado de llamar a pd.DataFrame.
        ["Apuntes contables", len(detalle_contable)],  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
        ["Movimientos bancarios", len(detalle_banco)],  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
        ["Conciliados", estados.get("CONCILIADO", 0)],  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
        ["Conciliación parcial", estados.get("CONCILIACIÓN PARCIAL", 0)],  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
        ["Pendientes de conciliar", estados.get("PENDIENTE DE CONCILIAR", 0)],  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
        ["Revisión manual contable", estados.get("REVISIÓN MANUAL", 0)],  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
        ["Movimientos para revisión manual", int((detalle_banco["Estado"] == "REVISIÓN MANUAL").sum())],  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
        ["Movimientos sin correspondencia", int((detalle_banco["Estado"] == "SIN CORRESPONDENCIA").sum())],  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
        ["Apuntes en conciliación 1:1", tipos.get("1:1", 0)],  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
        ["Apuntes en conciliación 1:N", tipos.get("1:N", 0)],  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
        ["Apuntes en conciliación N:1", tipos.get("N:1", 0)],  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
        ["Importe conciliado completo (€)", round(conciliado["Importe contable"].sum(), 2)],  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
        ["Importe aplicado, incluidos parciales (€)", round(detalle_contable["Importe conciliado"].sum(), 2)],  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
        ["Importe pendiente contabilidad (€)", round(detalle_contable["Importe pendiente"].fillna(0).sum(), 2)],  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
        ["Importe bancario sin aplicar (€)", round(  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
            detalle_banco.loc[detalle_banco["Estado"] != "CONCILIADO", "Importe banco"].fillna(0).sum(), 2  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
        )],  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
    ], columns=["Indicador", "Resultado"])  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
    revision = pd.concat([
        detalle_contable[
            detalle_contable["Estado"] == "REVISIÓN MANUAL"
        ].assign(Tipo="Apunte contable"),

    detalle_banco[
        detalle_banco["Estado"] == "REVISIÓN MANUAL"
    ].assign(Tipo="Movimiento bancario"),

], ignore_index=True, sort=False)

    pendientes = pd.concat([
        detalle_contable[
            detalle_contable["Estado"] == "PENDIENTE DE CONCILIAR"
        ].assign(Tipo="Apunte contable"),

        detalle_banco[
            detalle_banco["Estado"] == "SIN CORRESPONDENCIA"
        ].assign(Tipo="Movimiento bancario"),

    ], ignore_index=True, sort=False)  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.

    with pd.ExcelWriter(ARCHIVO_RESULTADO, engine="openpyxl") as escritor:  ## Abre un recurso temporal y asegura que se cierre al terminar el bloque.
        informe.to_excel(escritor, sheet_name="Informe", index=False, startrow=2)  ## Ejecuta la llamada a informe.to_excel.
        detalle_contable.to_excel(escritor, sheet_name="Detalle contable", index=False)  ## Ejecuta la llamada a detalle_contable.to_excel.
        detalle_banco.to_excel(escritor, sheet_name="Detalle banco", index=False)  ## Ejecuta la llamada a detalle_banco.to_excel.
        revision.to_excel(escritor, sheet_name="Revisión manual", index=False)  ## Ejecuta la llamada a revision.to_excel.
        pendientes.to_excel(escritor, sheet_name="Pendientes", index=False)  ## Ejecuta la llamada a pendientes.to_excel.
        ##Formato sencillo para facilitar la lectura y la revisión del resultado.
        from openpyxl.styles import Font, PatternFill  ## Importa Font, PatternFill desde el módulo openpyxl.styles para usar esas herramientas en el programa.

        hoja = escritor.book["Informe"]  ## Asigna un valor a hoja para usarlo más adelante.
        hoja["A1"] = "Informe de conciliación bancaria"  ## Asigna un valor a hoja['A1'] para usarlo más adelante.
        hoja["A1"].font = Font(name="Arial", size=14, bold=True, color="17365D")  ## Guarda en hoja['A1'].font el resultado de llamar a Font.
        hoja["A2"] = "Tolerancia de fecha: 3 días. Tolerancia de importe: 0,01 €."  ## Asigna un valor a hoja['A2'] para usarlo más adelante.
        for nombre in escritor.book.sheetnames:  ## Repite el bloque una vez por cada elemento de escritor.book.sheetnames.
            hoja_actual = escritor.book[nombre]  ## Asigna un valor a hoja_actual para usarlo más adelante.
            hoja_actual.freeze_panes = "A2" if nombre != "Informe" else "A4"  ## Asigna un valor a hoja_actual.freeze_panes para usarlo más adelante.
            fila_encabezado = 3 if nombre == "Informe" else 1  ## Asigna un valor a fila_encabezado para usarlo más adelante.
            for celda in hoja_actual[fila_encabezado]:  ## Repite el bloque una vez por cada elemento de hoja_actual[fila_encabezado].
                celda.font = Font(name="Arial", bold=True, color="FFFFFF")  ## Guarda en celda.font el resultado de llamar a Font.
                celda.fill = PatternFill("solid", fgColor="1F4E78")  ## Guarda en celda.fill el resultado de llamar a PatternFill.
            if nombre != "Informe":  ## Comprueba una condición; si se cumple, ejecuta el bloque indentado: nombre != 'Informe'.
                hoja_actual.auto_filter.ref = hoja_actual.dimensions  ## Asigna un valor a hoja_actual.auto_filter.ref para usarlo más adelante.
            for columna in hoja_actual.columns:  ## Repite el bloque una vez por cada elemento de hoja_actual.columns.
                letra = columna[0].column_letter  ## Asigna un valor a letra para usarlo más adelante.
                ancho = min(max(max(len(str(celda.value or "")) for celda in columna) + 2, 12), 42)  ## Guarda en ancho el resultado de llamar a min.
                hoja_actual.column_dimensions[letra].width = ancho  ## Asigna un valor a hoja_actual.column_dimensions[letra].width para usarlo más adelante.
            for fila in hoja_actual.iter_rows(min_row=fila_encabezado + 1):  ## Repite el bloque una vez por cada elemento de hoja_actual.iter_rows(min_row=fila_encabezado + 1).
                for celda in fila:  ## Repite el bloque una vez por cada elemento de fila.
                    if isinstance(celda.value, pd.Timestamp):  ## Comprueba una condición; si se cumple, ejecuta el bloque indentado: isinstance(celda.value, pd.Timestamp).
                        celda.number_format = "dd/mm/yyyy"  ## Asigna un valor a celda.number_format para usarlo más adelante.
                    if isinstance(celda.value, (int, float)) and any(  ## Comprueba una condición; si se cumple, ejecuta el bloque indentado: isinstance(celda.value, (int, float)) and any((palabra in str(hoja_actual.cell(fila_encabezado, celda.column).value or '').lower() for palabra in ('importe', 'resultado'))).
                        palabra in str(hoja_actual.cell(fila_encabezado, celda.column).value or "").lower()  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
                        for palabra in ("importe", "resultado")  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
                    ):  ## Continúa la instrucción multilínea que empezó arriba; esta parte completa sus argumentos o datos.
                        celda.number_format = '#,##0.00;[Red]-#,##0.00'  ## Asigna un valor a celda.number_format para usarlo más adelante.


def ejecutar():  ## Define la función ejecutar; recibirá ningún parámetro y ejecutará el bloque indentado.
    ##2. Carga los archivos y normaliza sus datos.
    contabilidad = cargar_archivos("movimientos*.xlsx", "contabilidad")  ## Guarda en contabilidad el resultado de llamar a cargar_archivos.
    banco = cargar_archivos("banco*.xlsx", "banco")  ## Guarda en banco el resultado de llamar a cargar_archivos.

    ##3. Concilia por referencia, importes, terceros y fechas.
    detalle_contable, detalle_banco = conciliar(contabilidad, banco)  ## Guarda en (detalle_contable, detalle_banco) el resultado de llamar a conciliar.

    ##4. Genera el informe y muestra un resumen en pantalla.
    generar_informe(detalle_contable, detalle_banco)  ## Ejecuta la llamada a generar_informe.
    print(f"Informe generado: {ARCHIVO_RESULTADO}")  ## Ejecuta la llamada a print.
    print(detalle_contable["Estado"].value_counts().to_string())  ## Ejecuta la llamada a print.
    print(f"Movimientos sin correspondencia: {(detalle_banco['Estado'] == 'SIN CORRESPONDENCIA').sum()}")  ## Ejecuta la llamada a print.


if __name__ == "__main__":  ## Comprueba una condición; si se cumple, ejecuta el bloque indentado: __name__ == '__main__'.
    ejecutar()  ## Ejecuta la llamada a ejecutar.
