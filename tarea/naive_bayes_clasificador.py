"""
═══════════════════════════════════════════════════════════════════════════════
  CLASIFICADOR NAÏVE BAYES
  Harrison capia tintaya · FINESI · Universidad Nacional del Altiplano (Puno)
═══════════════════════════════════════════════════════════════════════════════
  Instalar para poder ejecutar
    pip install pandas numpy openpyxl odfpy
═══════════════════════════════════════════════════════════════════════════════
"""

import os
import sys
from pathlib import Path
from datetime import datetime

import numpy as np
import pandas as pd

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# tkinter para diálogo de archivo (incluido en Python; opcional)
try:
    import tkinter as tk
    from tkinter import filedialog, messagebox
    HAS_TK = True
except Exception:
    HAS_TK = False

# Activar colores ANSI en Windows 10+
if sys.platform == "win32":
    os.system("")

# Detectar si se está ejecutando dentro de IDLE (no soporta ANSI)
def _ansi_soportado():
    """Devuelve True solo si la terminal puede renderizar colores ANSI."""
    # IDLE define la variable de entorno IDLE o reemplaza stdout
    if "idlelib" in sys.modules:
        return False
    if os.environ.get("TERM_PROGRAM") == "idlelib":
        return False
    # En Windows sin terminal real (ej. IDLE) stdout no tiene fileno ANSI
    try:
        import io
        if isinstance(sys.stdout, io.StringIO):
            return False
        fd = sys.stdout.fileno()
        return os.isatty(fd)
    except Exception:
        return False

_USE_COLOR = _ansi_soportado()


# =====================================================================
# COLORES Y FORMATO PARA LA CONSOLA
# =====================================================================
def _c(code):
    """Retorna el código ANSI solo si la terminal lo soporta."""
    return code if _USE_COLOR else ""

class C:
    R     = _c("\033[0m")            # reset
    B     = _c("\033[1m")            # bold
    DIM   = _c("\033[2m")            # dim
    ITAL  = _c("\033[3m")
    NAVY  = _c("\033[38;5;25m")
    TEAL  = _c("\033[38;5;30m")
    MINT  = _c("\033[38;5;78m")
    GREEN = _c("\033[38;5;34m")
    CORAL = _c("\033[38;5;167m")
    RED   = _c("\033[38;5;160m")
    GOLD  = _c("\033[38;5;214m")
    GRAY  = _c("\033[38;5;245m")


def banner(titulo):
    """Cabecera grande para cada sección."""
    print()
    print(C.B + C.TEAL + "═" * 78 + C.R)
    print(C.B + C.NAVY + f"  {titulo}" + C.R)
    print(C.B + C.TEAL + "═" * 78 + C.R)


def subsec(titulo):
    """Subtítulo dentro de una sección."""
    print()
    print(C.B + C.GOLD + "▶ " + titulo + C.R)
    print(C.GOLD + "─" * (len(titulo) + 2) + C.R)


def info(texto):
    """Texto informativo (en cursiva, gris)."""
    print(C.ITAL + C.GRAY + "  " + texto + C.R)


def imprimir_df(df, max_filas=None):
    """Imprime un DataFrame de forma compacta."""
    if max_filas is None:
        max_filas = len(df)
    txt = df.head(max_filas).to_string(index=True if df.index.name else False)
    for linea in txt.splitlines():
        print("  " + linea)


# =====================================================================
# 1.  CARGA DEL ARCHIVO EXCEL
# =====================================================================
def pedir_archivo():
    """Devuelve la ruta del Excel a usar: argumento, diálogo, o input."""

    # 1. Si vino por línea de comandos
    if len(sys.argv) > 1:
        return sys.argv[1]

    # 2. Diálogo gráfico
    if HAS_TK:
        try:
            root = tk.Tk()
            root.withdraw()
            root.attributes("-topmost", True)
            ruta = filedialog.askopenfilename(
                title="Selecciona el archivo Excel con los datos",
                filetypes=[("Excel", "*.xlsx *.xls"), ("Todos", "*.*")],
            )
            root.destroy()
            if ruta:
                return ruta
        except Exception:
            pass

    # 3. Pedir por consola
    print(C.B + "Ingresa la ruta del archivo Excel:" + C.R, end=" ")
    ruta = input().strip().strip('"').strip("'")
    return ruta


def cargar_datos(ruta):
    """Lee el archivo (Excel, CSV o ODS) y procesa los datos."""
    p = Path(ruta)
    if not p.exists():
        print(C.RED + f"❌  Archivo no encontrado: {ruta}" + C.R)
        sys.exit(1)

    # 1. Soporte dinámico para múltiples formatos (incluido .ods)
    ruta_str = str(ruta).lower()
    try:
        if ruta_str.endswith('.ods'):
            df = pd.read_excel(ruta, engine="odf")
        elif ruta_str.endswith('.csv'):
            df = pd.read_csv(ruta)
        else:
            df = pd.read_excel(ruta, sheet_name=0)
    except Exception as e:
         print(C.RED + f"❌  Error al leer el archivo: {e}" + C.R)
         sys.exit(1)

    df.columns = [str(c).strip() for c in df.columns]

    # 2. PREPROCESAMIENTO AUTOMÁTICO SI ES LA BASE DEL SIEN
    # Si detectamos que tiene estas columnas, armamos el formato para Naïve Bayes
    if 'Suplementacion' in df.columns and 'Dx_anemia' in df.columns and 'EdadMeses' in df.columns:
        print(C.B + C.MINT + "⚙️  Detectada base de datos SIEN. Preprocesando variables..." + C.R)
        
        # Filtrar solo las columnas de interés
        cols = ['EdadMeses', 'Dx_anemia', 'Sexo', 'Juntos', 'Suplementacion']
        df = df[cols].copy()
        df = df.dropna()
        
        # Transformar Edad (Meses continuos) a Rangos (Categóricos)
        df['EdadMeses'] = pd.to_numeric(df['EdadMeses'], errors='coerce')
        bins = [0, 5.99, 11.99, 35.99, 60]
        labels = ['0_a_5_meses', '6_a_11_meses', '12_a_35_meses', '36_a_59_meses']
        df['Rango_Edad'] = pd.cut(df['EdadMeses'], bins=bins, labels=labels, include_lowest=True)
        
        # Formatear los 1 y 0 a textos legibles
        df['Juntos'] = df['Juntos'].astype(str).str.strip().replace({'1': 'Si', '0': 'No', 'nan': 'No', '': 'No', ' ': 'No'})
        df['Suplementacion'] = df['Suplementacion'].astype(str).str.strip().replace({'1': 'Si', '0': 'No', 'nan': 'No', '': 'No', ' ': 'No'})
        
        # Reestructurar: [ID, ...Predictoras..., Clase Objetivo]
        df['ID_Paciente'] = range(1, len(df) + 1)
        df = df[['ID_Paciente', 'Rango_Edad', 'Dx_anemia', 'Sexo', 'Juntos', 'Suplementacion']]

    # Limpiar valores (a string, sin espacios)
    for col in df.columns:
        if df[col].dtype == object or isinstance(df[col].dtype, pd.CategoricalDtype):
            df[col] = df[col].astype(str).str.strip()

    # Asumimos estructura estricta: [ID, ...features..., clase]
    col_id = df.columns[0]
    col_clase = df.columns[-1]
    col_features = list(df.columns[1:-1])

    if len(col_features) == 0:
        print(C.RED + "❌  El archivo debe tener al menos una columna predictora "
              "entre el ID y la clase." + C.R)
        sys.exit(1)

    return df, col_id, col_features, col_clase


# =====================================================================
# 2.  CLASIFICADOR NAÏVE BAYES (genérico)
# =====================================================================
def calcular_priores(df, col_clase):
    """P(C) para cada clase."""
    n = len(df)
    return {c: (df[col_clase] == c).sum() / n for c in sorted(df[col_clase].unique())}


def calcular_condicionales(df, col_features, col_clase):
    """
    Devuelve un diccionario:
      cond[clase][variable][valor] = {"num", "den", "prob"}
    """
    cond = {}
    for clase in sorted(df[col_clase].unique()):
        sub = df[df[col_clase] == clase]
        n_c = len(sub)
        cond[clase] = {}
        for var in col_features:
            cond[clase][var] = {}
            for val in sorted(df[var].unique().tolist()):
                num = int((sub[var] == val).sum())
                cond[clase][var][val] = {
                    "num":  num,
                    "den":  n_c,
                    "prob": num / n_c if n_c else 0.0,
                }
    return cond


def predecir(paciente, priores, cond, col_features):
    """
    Aplica Naïve Bayes a un caso y devuelve TODO el detalle del cálculo.
    paciente: dict {variable: valor}
    """
    detalle = {"clases": {}}
    for clase, prior in priores.items():
        factores, likelihood = [], 1.0
        for var in col_features:
            val = paciente[var]
            info_v = cond[clase].get(var, {}).get(val)
            p_v = info_v["prob"] if info_v else 0.0
            num = info_v["num"] if info_v else 0
            den = info_v["den"] if info_v else 0
            factores.append({"var": var, "valor": val,
                             "num": num, "den": den, "prob": p_v})
            likelihood *= p_v
        detalle["clases"][clase] = {
            "factores":   factores,
            "likelihood": likelihood,
            "prior":      prior,
            "numerador":  likelihood * prior,
        }

    total = sum(c["numerador"] for c in detalle["clases"].values())
    detalle["P_X"] = total
    for clase in detalle["clases"]:
        detalle["clases"][clase]["posterior"] = (
            detalle["clases"][clase]["numerador"] / total if total > 0 else 0
        )

    detalle["prediccion"] = max(
        detalle["clases"], key=lambda c: detalle["clases"][c]["posterior"]
    )
    return detalle


# =====================================================================
# 3.  MOSTRAR EL PROCESO EN CONSOLA
# =====================================================================
def mostrar_introduccion(df, col_id, col_features, col_clase):
    banner("CLASIFICADOR  NAÏVE  BAYES")
    print(C.GRAY + "  Diagnóstico automático basado en el Teorema de Bayes" + C.R)
    print(C.GRAY + "  harrison capia tintaya — FINESI · UNA Puno" + C.R)

    subsec("¿En qué se basa Naïve Bayes?")
    print("""
  El clasificador aplica el  Teorema de Bayes  con un supuesto adicional:
  
        P(C | X) = P(X | C) · P(C)  /  P(X)
  
  donde C es la clase a predecir y X = (X₁, X₂, …, Xₖ) son los atributos.
  
  El supuesto NAÏVE (ingenuo) es que los atributos son
  condicionalmente independientes dada la clase, lo que permite escribir:
  
        P(X | C) = P(X₁|C) · P(X₂|C) · … · P(Xₖ|C)
  
  Para cada caso se calcula P(C | X) para todas las clases y se elige la
  que tenga mayor probabilidad posterior.
""")

    subsec("Datos cargados")
    info(f"Identificador (no se usa para clasificar):  {col_id}")
    info(f"Variables predictoras ({len(col_features)}):  "
         + ", ".join(col_features))
    info(f"Variable de clase:  {col_clase}")
    info(f"Total de casos:  {len(df)}")
    print()
    imprimir_df(df)


def mostrar_priores(priores):
    subsec("Paso 1 — Probabilidades a priori   P(C)")
    print("""
  Contamos cuántos casos del conjunto pertenecen a cada clase y
  dividimos entre el total.  Estas probabilidades reflejan la
  frecuencia base de cada clase ANTES de mirar los síntomas.
""")
    for c, p in priores.items():
        color = C.GREEN if str(c).lower() in ("si", "sí", "yes", "1") else C.CORAL
        print(f"  {color}● P({c}) = {p:.4f}   ({p*100:5.2f} %){C.R}")


def mostrar_condicionales(cond, col_features):
    subsec("Paso 2 — Probabilidades condicionales   P(Xᵢ = v | C)")
    print("""
  Para cada combinación de  (variable, valor, clase)  calculamos:

        número de casos con esa clase que tienen ese valor
        ─────────────────────────────────────────────────
              número total de casos de esa clase
""")

    for clase in cond:
        color = C.GREEN if str(clase).lower() in ("si", "sí", "yes", "1") else C.CORAL
        print(f"\n  {color}{C.B}Dado  C = {clase}{C.R}")
        print(C.GRAY + "  " + "─" * 50 + C.R)
        for var in col_features:
            print(f"  {C.B}{var}{C.R}")
            for val, info_v in cond[clase][var].items():
                print(f"      P({val:<10} | {clase}) = "
                      f"{info_v['num']}/{info_v['den']} = "
                      f"{C.B}{info_v['prob']:.4f}{C.R}")


def mostrar_calculo_caso(idx, paciente, real, detalle, col_features, col_clase):
    """Imprime el cálculo completo de un caso."""
    pred = detalle["prediccion"]
    correcto = (pred == real)
    estado_color = C.MINT if correcto else C.CORAL
    estado_txt   = "✓ CORRECTO" if correcto else "✗ INCORRECTO"

    print()
    print(C.B + C.NAVY + f"  ┌─ Caso  {idx}  " + "─" * 56 + "┐" + C.R)

    # Características del paciente
    desc = "  │  " + "   ".join(f"{v}={paciente[v]}" for v in col_features)
    print(C.NAVY + desc + " " * max(0, 70 - len(desc)) + " │" + C.R)
    print(C.NAVY + "  └" + "─" * 70 + "┘" + C.R)

    # Para cada clase: P(X|C), prior, numerador
    for clase, dc in detalle["clases"].items():
        color = C.GREEN if str(clase).lower() in ("si", "sí", "yes", "1") else C.CORAL
        fracs = " × ".join(f"{f['num']}/{f['den']}" for f in dc["factores"])
        print(f"    {color}{C.B}► P(X | {clase}){C.R} = {fracs}  =  "
              f"{C.B}{dc['likelihood']:.5f}{C.R}")
        print(f"      P({clase} | X) ∝ {dc['likelihood']:.5f} × {dc['prior']:.4f} = "
              f"{C.B}{dc['numerador']:.5f}{C.R}")

    # Normalización
    print(f"    {C.GOLD}► Evidencia P(X) = {detalle['P_X']:.5f}{C.R}")
    for clase, dc in detalle["clases"].items():
        color = C.GREEN if str(clase).lower() in ("si", "sí", "yes", "1") else C.CORAL
        print(f"      {color}P({clase} | X) = "
              f"{dc['numerador']:.5f} / {detalle['P_X']:.5f} = "
              f"{dc['posterior']:.4f}  ({dc['posterior']*100:5.2f} %){C.R}")

    # Decisión
    color_pred = C.MINT if str(pred).lower() in ("si", "sí", "yes", "1") else C.CORAL
    color_real = C.MINT if str(real).lower() in ("si", "sí", "yes", "1") else C.CORAL
    print(f"    {C.B}► Predicción: {color_pred}{col_clase} = {pred}{C.R}    "
          f"Real: {color_real}{real}{C.R}    "
          f"{estado_color}{C.B}{estado_txt}{C.R}")


def calcular_matriz_metricas(df, predicciones, col_clase):
    """Calcula matriz de confusión y métricas para clasificación binaria/multi."""
    clases = sorted(df[col_clase].unique())
    n_clases = len(clases)
    matriz = np.zeros((n_clases, n_clases), dtype=int)

    for real, pred in zip(df[col_clase], predicciones):
        i = clases.index(real)
        j = clases.index(pred)
        matriz[i, j] += 1

    n_total = matriz.sum()
    aciertos = np.trace(matriz)
    accuracy = aciertos / n_total

    # Para binaria: tomar la PRIMERA clase como positiva (o "Si" si existe)
    metricas_por_clase = {}
    for idx, clase in enumerate(clases):
        TP = matriz[idx, idx]
        FN = matriz[idx, :].sum() - TP
        FP = matriz[:, idx].sum() - TP
        TN = n_total - TP - FN - FP
        precision = TP / (TP + FP) if (TP + FP) > 0 else 0
        recall    = TP / (TP + FN) if (TP + FN) > 0 else 0
        especif   = TN / (TN + FP) if (TN + FP) > 0 else 0
        f1 = 2 * precision * recall / (precision + recall) if (precision + recall) > 0 else 0
        metricas_por_clase[clase] = {
            "TP": int(TP), "FN": int(FN), "FP": int(FP), "TN": int(TN),
            "precision": precision, "recall": recall,
            "especificidad": especif, "f1": f1,
        }

    return {
        "clases": clases,
        "matriz": matriz,
        "accuracy": accuracy,
        "error": 1 - accuracy,
        "aciertos": int(aciertos),
        "n_total": int(n_total),
        "por_clase": metricas_por_clase,
    }


def mostrar_matriz(resumen, col_clase):
    subsec("Paso 4 — Matriz de confusión")
    print(f"""
  Compara cada predicción con el valor real. La diagonal contiene los
  ACIERTOS, fuera de la diagonal están los ERRORES.
""")

    clases = resumen["clases"]
    matriz = resumen["matriz"]
    anchos = max(8, max(len(str(c)) for c in clases) + 2)

    # Cabecera
    print(C.B + "  " + " " * anchos + "│", end="")
    for c in clases:
        print(f" Pred={c:<{anchos-6}} ", end="")
    print(C.R)
    print("  " + "─" * (anchos + 1 + (anchos + 2) * len(clases)))

    # Filas
    for i, c_real in enumerate(clases):
        print(f"  {C.B}Real={c_real:<{anchos-5}}{C.R}│", end="")
        for j in range(len(clases)):
            val = matriz[i, j]
            color = C.GREEN if i == j else C.CORAL
            print(f"  {color}{C.B}{val:^{anchos-2}}{C.R}  ", end="")
        print()


def mostrar_metricas(resumen, col_clase):
    subsec("Paso 5 — Métricas de desempeño")
    n_total = resumen["n_total"]
    aciertos = resumen["aciertos"]
    print(f"""
  Accuracy global (exactitud) = aciertos / total
                              = {aciertos}/{n_total}
                              = {C.B}{C.GOLD}{resumen['accuracy']*100:.2f} %{C.R}

  Tasa de error              = 1 − Accuracy = {resumen['error']*100:.2f} %
""")

    print(f"  {C.B}Métricas por clase{C.R}")
    print("  " + "─" * 70)
    print(f"  {'Clase':<10} {'Precisión':<12} {'Recall':<12} "
          f"{'Especif.':<12} {'F1':<10}")
    print("  " + "─" * 70)
    for clase, m in resumen["por_clase"].items():
        print(f"  {str(clase):<10} "
              f"{m['precision']*100:>8.2f} %  "
              f"{m['recall']*100:>8.2f} %  "
              f"{m['especificidad']*100:>8.2f} %  "
              f"{m['f1']:>8.4f}")


# =====================================================================
# 4.  ESCRIBIR EXCEL DE RESULTADO  (con formato)
# =====================================================================

# Estilos
NAVY_FILL   = PatternFill("solid", fgColor="0B2545")
TEAL_FILL   = PatternFill("solid", fgColor="0891B2")
MINT_FILL   = PatternFill("solid", fgColor="10B981")
CORAL_FILL  = PatternFill("solid", fgColor="DC2626")
GOLD_FILL   = PatternFill("solid", fgColor="F59E0B")
SOFT_GREEN  = PatternFill("solid", fgColor="DBF4EA")
SOFT_RED    = PatternFill("solid", fgColor="FEE2E2")
SOFT_BLUE   = PatternFill("solid", fgColor="EFF6FF")
SOFT_GOLD   = PatternFill("solid", fgColor="FEF3C7")
GRAY_FILL   = PatternFill("solid", fgColor="F1F5F9")

WHITE_BOLD  = Font(color="FFFFFF", bold=True, size=11, name="Calibri")
INK_BOLD    = Font(color="0F172A", bold=True, size=11, name="Calibri")
INK_NORMAL  = Font(color="0F172A", size=11, name="Calibri")
MINT_BOLD   = Font(color="047857", bold=True, size=11)
CORAL_BOLD  = Font(color="991B1B", bold=True, size=11)
CENTER      = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT        = Alignment(horizontal="left",   vertical="center", wrap_text=True)
THIN_BORDER = Border(*[Side(style="thin", color="CBD5E1")] * 4)


def es_clase_positiva(valor):
    """Heurística: ¿este valor representa la clase positiva?"""
    return str(valor).strip().lower() in ("si", "sí", "yes", "1", "true", "positivo", "positive")


def aplicar_estilo(celda, fill=None, font=INK_NORMAL, align=CENTER, border=THIN_BORDER):
    if fill: celda.fill = fill
    celda.font = font
    celda.alignment = align
    if border is not None:
        celda.border = border


def ajustar_anchos(ws, anchos):
    for i, w in enumerate(anchos, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


def hoja_datos(wb, df, col_id, col_features, col_clase, predicciones):
    """Hoja 1: datos originales + columna NB + columna ✓/✗"""
    ws = wb.create_sheet("Datos + NB")

    # Cabecera
    headers = [col_id] + col_features + [col_clase, "NB", "¿Acierto?"]
    for j, h in enumerate(headers, 1):
        celda = ws.cell(row=1, column=j, value=h)
        aplicar_estilo(celda, fill=NAVY_FILL, font=WHITE_BOLD)

    # Filas
    for i, (_, row) in enumerate(df.iterrows(), start=2):
        valores = [row[col_id]] + [row[v] for v in col_features] + \
                  [row[col_clase], predicciones[i-2],
                   "✓" if row[col_clase] == predicciones[i-2] else "✗"]
        for j, v in enumerate(valores, 1):
            celda = ws.cell(row=i, column=j, value=v)
            font = INK_NORMAL
            fill = None

            # Color en la columna de clase real
            if j == len(headers) - 2:
                fill = SOFT_GREEN if es_clase_positiva(v) else SOFT_RED
                font = MINT_BOLD if es_clase_positiva(v) else CORAL_BOLD
            # Color en la columna NB (predicción)
            elif j == len(headers) - 1:
                fill = SOFT_GREEN if es_clase_positiva(v) else SOFT_RED
                font = MINT_BOLD if es_clase_positiva(v) else CORAL_BOLD
            # Color en la columna ¿Acierto?
            elif j == len(headers):
                acierto = v == "✓"
                fill = MINT_FILL if acierto else CORAL_FILL
                font = WHITE_BOLD

            aplicar_estilo(celda, fill=fill, font=font)

    # Anchos
    ajustar_anchos(ws, [10] + [14] * len(col_features) + [12, 12, 12])
    ws.freeze_panes = "A2"
    return ws


def hoja_priores(wb, priores, col_clase, df):
    ws = wb.create_sheet("Prob. a priori")

    ws.cell(row=1, column=1, value="Probabilidades a priori P(C)").font = Font(
        bold=True, size=14, color="0B2545"
    )
    ws.merge_cells("A1:D1")

    # Cabecera
    for j, h in enumerate(["Clase", "Frecuencia", "Total", "P(C)"], 1):
        c = ws.cell(row=3, column=j, value=h)
        aplicar_estilo(c, fill=NAVY_FILL, font=WHITE_BOLD)

    n_total = len(df)
    for i, (clase, p) in enumerate(priores.items(), start=4):
        n_c = (df[col_clase] == clase).sum()
        fill = SOFT_GREEN if es_clase_positiva(clase) else SOFT_RED
        font_clase = MINT_BOLD if es_clase_positiva(clase) else CORAL_BOLD
        aplicar_estilo(ws.cell(row=i, column=1, value=clase),
                       fill=fill, font=font_clase)
        aplicar_estilo(ws.cell(row=i, column=2, value=int(n_c)), fill=fill)
        aplicar_estilo(ws.cell(row=i, column=3, value=int(n_total)), fill=fill)
        celda_p = ws.cell(row=i, column=4, value=round(p, 6))
        celda_p.number_format = "0.0000"
        aplicar_estilo(celda_p, fill=fill, font=font_clase)

    # Nota explicativa
    fila_nota = 4 + len(priores) + 2
    nota = ws.cell(row=fila_nota, column=1,
                   value=f"P(C) = (casos de la clase C) ÷ (total de casos N = {n_total})")
    nota.font = Font(italic=True, color="64748B", size=10)
    ws.merge_cells(start_row=fila_nota, start_column=1, end_row=fila_nota, end_column=4)

    ajustar_anchos(ws, [14, 14, 10, 12])


def hoja_condicionales(wb, cond, col_features):
    ws = wb.create_sheet("Prob. condicionales")

    ws.cell(row=1, column=1, value="Probabilidades condicionales P(Xᵢ = v | C)").font = Font(
        bold=True, size=14, color="0B2545"
    )
    ws.merge_cells("A1:F1")

    fila = 3
    for clase, vars_dict in cond.items():
        # Banner por clase
        fill = MINT_FILL if es_clase_positiva(clase) else CORAL_FILL
        c = ws.cell(row=fila, column=1, value=f"Dado  C = {clase}")
        aplicar_estilo(c, fill=fill, font=WHITE_BOLD,
                       align=Alignment(horizontal="left", vertical="center"))
        ws.merge_cells(start_row=fila, start_column=1, end_row=fila, end_column=5)
        fila += 1

        # Cabecera de columnas
        for j, h in enumerate(["Variable", "Valor", "Frecuencia",
                               "Total clase", "P(Xᵢ = v | C)"], 1):
            celda = ws.cell(row=fila, column=j, value=h)
            aplicar_estilo(celda, fill=TEAL_FILL, font=WHITE_BOLD)
        fila += 1

        for var in col_features:
            primera = True
            for val, info_v in cond[clase][var].items():
                soft = SOFT_GREEN if es_clase_positiva(clase) else SOFT_RED
                font_p = MINT_BOLD if es_clase_positiva(clase) else CORAL_BOLD

                aplicar_estilo(ws.cell(row=fila, column=1, value=var if primera else ""),
                               font=INK_BOLD if primera else INK_NORMAL,
                               align=LEFT)
                aplicar_estilo(ws.cell(row=fila, column=2, value=val))
                aplicar_estilo(ws.cell(row=fila, column=3, value=info_v["num"]))
                aplicar_estilo(ws.cell(row=fila, column=4, value=info_v["den"]))
                celda_p = ws.cell(row=fila, column=5, value=round(info_v["prob"], 6))
                celda_p.number_format = "0.0000"
                aplicar_estilo(celda_p, fill=soft, font=font_p)
                fila += 1
                primera = False

        fila += 1  # separación

    ajustar_anchos(ws, [16, 14, 12, 12, 16])


def hoja_calculos(wb, casos_detalle, col_features, col_clase):
    """Una fila por caso con todos los pasos del cálculo."""
    ws = wb.create_sheet("Cálculos por caso")

    ws.cell(row=1, column=1,
            value="Detalle del cálculo Naïve Bayes por cada caso").font = Font(
        bold=True, size=14, color="0B2545"
    )
    ws.merge_cells("A1:H1")

    headers = ["#"] + col_features + ["Real"]
    # Para cada clase agregar columnas P(X|C), P(C|X)
    clases_orden = list(casos_detalle[0]["detalle"]["clases"].keys())
    for cl in clases_orden:
        headers += [f"P(X|{cl})", f"P({cl}|X) %"]
    headers += ["NB", "Acierto"]

    for j, h in enumerate(headers, 1):
        c = ws.cell(row=3, column=j, value=h)
        aplicar_estilo(c, fill=NAVY_FILL, font=WHITE_BOLD)

    for i, item in enumerate(casos_detalle, start=4):
        idx = item["idx"]
        paciente = item["paciente"]
        real = item["real"]
        pred = item["detalle"]["prediccion"]
        correcto = pred == real

        col = 1
        aplicar_estilo(ws.cell(row=i, column=col, value=idx), font=INK_BOLD); col += 1
        for v in col_features:
            aplicar_estilo(ws.cell(row=i, column=col, value=paciente[v])); col += 1

        # Real
        fill_r = SOFT_GREEN if es_clase_positiva(real) else SOFT_RED
        font_r = MINT_BOLD if es_clase_positiva(real) else CORAL_BOLD
        aplicar_estilo(ws.cell(row=i, column=col, value=real),
                       fill=fill_r, font=font_r); col += 1

        # P(X|C) y P(C|X) por clase
        for cl in clases_orden:
            dc = item["detalle"]["clases"][cl]
            cell_lik = ws.cell(row=i, column=col, value=round(dc["likelihood"], 6))
            cell_lik.number_format = "0.00000"
            aplicar_estilo(cell_lik); col += 1

            post_pct = dc["posterior"] * 100
            cell_post = ws.cell(row=i, column=col, value=round(post_pct, 2))
            cell_post.number_format = "0.00"
            soft = SOFT_GREEN if es_clase_positiva(cl) else SOFT_RED
            font_p = MINT_BOLD if es_clase_positiva(cl) else CORAL_BOLD
            aplicar_estilo(cell_post, fill=soft, font=font_p); col += 1

        # NB (predicción)
        fill_p = SOFT_GREEN if es_clase_positiva(pred) else SOFT_RED
        font_p = MINT_BOLD if es_clase_positiva(pred) else CORAL_BOLD
        aplicar_estilo(ws.cell(row=i, column=col, value=pred),
                       fill=fill_p, font=font_p); col += 1

        # Acierto
        fill_a = MINT_FILL if correcto else CORAL_FILL
        aplicar_estilo(ws.cell(row=i, column=col, value="✓" if correcto else "✗"),
                       fill=fill_a, font=WHITE_BOLD)

    anchos = [6] + [12] * len(col_features) + [10] + [12] * (2 * len(clases_orden)) + [10, 10]
    ajustar_anchos(ws, anchos)
    ws.freeze_panes = "B4"


def hoja_matriz(wb, resumen, col_clase):
    ws = wb.create_sheet("Matriz confusión")

    ws.cell(row=1, column=1, value="Matriz de Confusión").font = Font(
        bold=True, size=14, color="0B2545"
    )
    ws.merge_cells("A1:F1")
    ws.cell(row=2, column=1,
            value="Filas = clase REAL  ·  Columnas = PREDICCIÓN").font = Font(
        italic=True, color="64748B", size=10
    )
    ws.merge_cells("A2:F2")

    clases = resumen["clases"]
    n = len(clases)
    matriz = resumen["matriz"]

    # Encabezado superior "Predicción"
    cell = ws.cell(row=4, column=3, value="PREDICCIÓN")
    aplicar_estilo(cell, fill=TEAL_FILL, font=WHITE_BOLD)
    ws.merge_cells(start_row=4, start_column=3, end_row=4, end_column=2 + n)

    # Headers de columna
    for j, cl in enumerate(clases, start=3):
        aplicar_estilo(ws.cell(row=5, column=j, value=str(cl)),
                       fill=NAVY_FILL, font=WHITE_BOLD)

    # Header lateral "Real"
    cell = ws.cell(row=6, column=1, value="R\nE\nA\nL")
    aplicar_estilo(cell, fill=TEAL_FILL, font=WHITE_BOLD)
    ws.merge_cells(start_row=6, start_column=1, end_row=5 + n, end_column=1)

    # Filas
    for i, cl_real in enumerate(clases):
        aplicar_estilo(ws.cell(row=6 + i, column=2, value=str(cl_real)),
                       fill=NAVY_FILL, font=WHITE_BOLD)
        for j, cl_pred in enumerate(clases):
            val = int(matriz[i, j])
            es_acierto = (i == j)
            fill = SOFT_GREEN if es_acierto else SOFT_RED
            font = Font(bold=True, size=20,
                        color="047857" if es_acierto else "991B1B")
            aplicar_estilo(ws.cell(row=6 + i, column=3 + j, value=val),
                           fill=fill, font=font)
            ws.row_dimensions[6 + i].height = 50

    # Resumen al lado
    fila_res = 5 + n + 3
    ws.cell(row=fila_res, column=1, value="Conteos (clase positiva)").font = Font(
        bold=True, size=12, color="0B2545"
    )
    ws.merge_cells(start_row=fila_res, start_column=1, end_row=fila_res, end_column=4)

    # Usar la primera clase como positiva (o "Si" si existe)
    clase_pos = next((c for c in clases if es_clase_positiva(c)), clases[0])
    m = resumen["por_clase"][clase_pos]
    datos_res = [
        ("VP — Verdaderos Positivos", m["TP"], MINT_FILL),
        ("VN — Verdaderos Negativos", m["TN"], MINT_FILL),
        ("FP — Falsos Positivos",     m["FP"], CORAL_FILL),
        ("FN — Falsos Negativos",     m["FN"], CORAL_FILL),
    ]
    for i, (lbl, val, fill) in enumerate(datos_res, start=fila_res + 1):
        aplicar_estilo(ws.cell(row=i, column=1, value=lbl),
                       font=INK_BOLD, align=LEFT)
        ws.merge_cells(start_row=i, start_column=1, end_row=i, end_column=3)
        aplicar_estilo(ws.cell(row=i, column=4, value=val),
                       fill=fill, font=WHITE_BOLD)

    ajustar_anchos(ws, [4, 12] + [12] * n + [10])


def hoja_metricas(wb, resumen, col_clase):
    ws = wb.create_sheet("Métricas")

    ws.cell(row=1, column=1, value="Métricas de desempeño").font = Font(
        bold=True, size=14, color="0B2545"
    )
    ws.merge_cells("A1:E1")

    # Accuracy grande
    aplicar_estilo(ws.cell(row=3, column=1, value="ACCURACY (Exactitud global)"),
                   fill=NAVY_FILL, font=WHITE_BOLD,
                   align=Alignment(horizontal="center", vertical="center"))
    ws.merge_cells("A3:E3")

    cell_acc = ws.cell(row=4, column=1, value=f"{resumen['accuracy']*100:.2f} %")
    cell_acc.font = Font(bold=True, size=36, color="0891B2")
    cell_acc.alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells("A4:E4")
    ws.row_dimensions[4].height = 50

    ws.cell(row=5, column=1,
            value=f"{resumen['aciertos']} de {resumen['n_total']} casos correctos  ·  "
                  f"Tasa de error = {resumen['error']*100:.2f} %").font = Font(
        italic=True, color="64748B", size=11
    )
    ws.cell(row=5, column=1).alignment = Alignment(horizontal="center")
    ws.merge_cells("A5:E5")

    # Tabla métricas por clase
    fila = 7
    aplicar_estilo(ws.cell(row=fila, column=1, value="Métricas por clase"),
                   font=Font(bold=True, size=12, color="0B2545"), align=LEFT, border=None)
    ws.merge_cells(start_row=fila, start_column=1, end_row=fila, end_column=5)
    fila += 1

    headers = ["Clase", "Precisión", "Recall (Sensibilidad)", "Especificidad", "F1-Score"]
    for j, h in enumerate(headers, 1):
        aplicar_estilo(ws.cell(row=fila, column=j, value=h),
                       fill=NAVY_FILL, font=WHITE_BOLD)
    fila += 1

    for clase, m in resumen["por_clase"].items():
        fill = SOFT_GREEN if es_clase_positiva(clase) else SOFT_RED
        font_c = MINT_BOLD if es_clase_positiva(clase) else CORAL_BOLD

        aplicar_estilo(ws.cell(row=fila, column=1, value=str(clase)),
                       fill=fill, font=font_c)
        for j, val in enumerate(
            [m["precision"]*100, m["recall"]*100, m["especificidad"]*100, m["f1"]],
            start=2,
        ):
            c = ws.cell(row=fila, column=j,
                        value=round(val, 4) if j == 5 else round(val, 2))
            c.number_format = "0.0000" if j == 5 else '0.00"%"'
            aplicar_estilo(c, fill=fill)
        fila += 1

    # Definiciones
    fila += 2
    definiciones = [
        ("Precisión",     "VP / (VP + FP)",
         "De los predichos como positivos, ¿cuántos eran realmente positivos?"),
        ("Recall",        "VP / (VP + FN)",
         "De los positivos reales, ¿cuántos detecté?"),
        ("Especificidad", "VN / (VN + FP)",
         "De los negativos reales, ¿cuántos identifiqué correctamente?"),
        ("F1-Score",      "2·P·R / (P + R)",
         "Equilibrio entre precisión y recall (media armónica)."),
    ]
    aplicar_estilo(ws.cell(row=fila, column=1, value="Definiciones"),
                   font=Font(bold=True, size=12, color="0B2545"),
                   align=LEFT, border=None)
    ws.merge_cells(start_row=fila, start_column=1, end_row=fila, end_column=5)
    fila += 1
    for nombre, formula, expl in definiciones:
        aplicar_estilo(ws.cell(row=fila, column=1, value=nombre),
                       font=INK_BOLD, fill=SOFT_BLUE, align=LEFT)
        aplicar_estilo(ws.cell(row=fila, column=2, value=formula),
                       fill=SOFT_BLUE, font=Font(italic=True, color="0F172A"))
        aplicar_estilo(ws.cell(row=fila, column=3, value=expl),
                       fill=SOFT_BLUE, align=LEFT)
        ws.merge_cells(start_row=fila, start_column=3, end_row=fila, end_column=5)
        fila += 1

    ajustar_anchos(ws, [16, 16, 22, 16, 14])


def guardar_excel(df, col_id, col_features, col_clase,
                  priores, cond, casos_detalle, predicciones,
                  resumen, ruta_origen):
    """Crea el Workbook y lo guarda junto al archivo de entrada."""
    wb = Workbook()
    wb.remove(wb.active)  # quitar hoja default

    hoja_datos(wb, df, col_id, col_features, col_clase, predicciones)
    hoja_priores(wb, priores, col_clase, df)
    hoja_condicionales(wb, cond, col_features)
    hoja_calculos(wb, casos_detalle, col_features, col_clase)
    hoja_matriz(wb, resumen, col_clase)
    hoja_metricas(wb, resumen, col_clase)

    p = Path(ruta_origen)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    salida = p.parent / f"{p.stem}_NaiveBayes_{timestamp}.xlsx"
    wb.save(salida)
    return salida


# =====================================================================
# 5.  FUNCIÓN PRINCIPAL
# =====================================================================
def main():
    # ---- 1. Cargar archivo
    print(C.B + C.TEAL + "\n  Clasificador Naïve Bayes — selecciona tu archivo…\n" + C.R)
    ruta = pedir_archivo()
    if not ruta:
        print(C.RED + "❌  No se seleccionó ningún archivo. Saliendo." + C.R)
        return

    df, col_id, col_features, col_clase = cargar_datos(ruta)

    # ---- 2. Introducción + datos
    mostrar_introduccion(df, col_id, col_features, col_clase)

    # ---- 3. Priores
    priores = calcular_priores(df, col_clase)
    mostrar_priores(priores)

    # ---- 4. Condicionales
    cond = calcular_condicionales(df, col_features, col_clase)
    mostrar_condicionales(cond, col_features)

    # ---- 5. Resolución de cada caso
    banner("PASO 3 — RESOLUCIÓN DE CADA CASO")
    info("Aplicamos la regla de Bayes con el supuesto de independencia condicional")
    info("para cada paciente y comparamos la predicción con la clase real.")

    predicciones = []
    casos_detalle = []
    for i, (_, row) in enumerate(df.iterrows(), start=1):
        paciente = {v: row[v] for v in col_features}
        real = row[col_clase]
        detalle = predecir(paciente, priores, cond, col_features)
        predicciones.append(detalle["prediccion"])
        casos_detalle.append({
            "idx": row[col_id],
            "paciente": paciente,
            "real": real,
            "detalle": detalle,
        })
        mostrar_calculo_caso(row[col_id], paciente, real, detalle,
                             col_features, col_clase)

    # ---- 6. Matriz + métricas
    resumen = calcular_matriz_metricas(df, predicciones, col_clase)
    mostrar_matriz(resumen, col_clase)
    mostrar_metricas(resumen, col_clase)

    # ---- 7. Conclusión + guardar Excel
    banner("EXPORTANDO RESULTADOS")
    salida = guardar_excel(df, col_id, col_features, col_clase,
                            priores, cond, casos_detalle, predicciones,
                            resumen, ruta)

    print()
    print(C.B + C.MINT + f"  ✅  Archivo Excel generado:" + C.R)
    print(C.B + f"     {salida}" + C.R)
    print()
    print(C.GRAY + "  Contiene las siguientes hojas:" + C.R)
    print(C.GRAY + "    1. Datos + NB        → tabla original + columna predicción" + C.R)
    print(C.GRAY + "    2. Prob. a priori    → P(C) para cada clase" + C.R)
    print(C.GRAY + "    3. Prob. condicion.  → P(Xᵢ = v | C)" + C.R)
    print(C.GRAY + "    4. Cálculos por caso → detalle paso a paso" + C.R)
    print(C.GRAY + "    5. Matriz confusión  → predicción vs. real" + C.R)
    print(C.GRAY + "    6. Métricas          → accuracy, precisión, recall…" + C.R)
    print()


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print(C.RED + "\n\nInterrumpido por el usuario." + C.R)
    except Exception as e:
        print(C.RED + f"\n❌  Error: {e}" + C.R)
        import traceback
        traceback.print_exc()
        sys.exit(1)
