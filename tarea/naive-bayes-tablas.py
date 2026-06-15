import pandas as pd
from sklearn.model_selection import train_test_split
from sklearn.naive_bayes import CategoricalNB
from sklearn.metrics import classification_report, confusion_matrix
from sklearn.preprocessing import OrdinalEncoder

# 1. Cargar datos
df = pd.read_excel("puno_enaho_2025.ods", engine="odf")

# Columnas: P301A (Nivel edu), P300A (Alfabetismo), P207 (Sexo), P208A (Edad), P314A (Internet)
columnas = ['P301A', 'P300A', 'P207', 'P208A', 'P314A']
df = df[columnas].copy()

# Convertir a numérico y eliminar valores vacíos (NaN)
for col in columnas:
    df[col] = pd.to_numeric(df[col], errors='coerce')
df = df.dropna()

# Limpiar códigos '9' y '99' comunes en categóricas de la ENAHO
# ATENCIÓN: Ver nota abajo sobre cómo esto afecta a la edad
df = df[~df.isin([9, 99]).any(axis=1)]
df = df.astype(int)

# 2. Separar X e Y
X = df.drop('P314A', axis=1)
# Recodificamos: 1 = Sí usó internet, 0 = No usó
y = df['P314A'].apply(lambda x: 1 if x == 1 else 0)

# CategoricalNB requiere que los factores inicien en 0
enc = OrdinalEncoder()
X_encoded = enc.fit_transform(X)

# 3. División en entrenamiento y prueba
X_train, X_test, y_train, y_test = train_test_split(X_encoded, y, test_size=0.3, random_state=42)

# 4. Entrenar modelo Bayesiano
modelo_nb = CategoricalNB()
modelo_nb.fit(X_train, y_train)

# 5. Predicción y Métricas
y_pred = modelo_nb.predict(X_test)

print("--- MATRIZ DE CONFUSIÓN ---")
print(confusion_matrix(y_test, y_pred))

print("\n--- REPORTE DE CLASIFICACIÓN ---")
print(classification_report(y_test, y_pred))

# 6. Tabla de Comparación: Real vs Predicción
resultados = pd.DataFrame({
    'Real (y_test)': y_test,
    'Predicción (y_pred)': y_pred
})

# Añadimos una columna lógica para identificar visualmente los aciertos
resultados['Acierto'] = resultados['Real (y_test)'] == resultados['Predicción (y_pred)']

# Determinamos el tamaño de muestra dinámico para evitar errores si hay menos de 15 filas
n_muestra = min(15, len(resultados))

print(f"\n--- TABLA DE COMPARACIÓN (Muestra de {n_muestra} casos) ---")
print(resultados.sample(n_muestra, random_state=42))

print("\n--- RESUMEN TOTAL DE ACIERTOS ---")
print(resultados['Acierto'].value_counts())
print(f"\nPorcentaje de acierto simple: {resultados['Acierto'].mean() * 100:.2f}%")