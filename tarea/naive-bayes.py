import pandas as pd
from sklearn.model_selection import train_test_split
from sklearn.naive_bayes import CategoricalNB
from sklearn.metrics import classification_report, confusion_matrix

# 1. Cargar datos y seleccionar columnas
df = pd.read_excel("puno_enaho_2025.ods", engine="odf")
columnas = ['ESTRATO', 'P101', 'P105A', 'P1142', 'P1143', 'P1144']
df = df[columnas].dropna() # Asumiendo que has limpiado los '9' y '99'

# 2. Separar X e Y
X = df.drop('P1144', axis=1)
y = df['P1144']

# 3. División en entrenamiento y prueba (ej. 80/20)
X_train, X_test, y_train, y_test = train_test_split(X, y, test_size=0.2, random_state=42)

# 4. Entrenar modelo (CategoricalNB es el matemáticamente correcto aquí)
modelo_nb = CategoricalNB()
modelo_nb.fit(X_train, y_train)

# 5. Predicción
y_pred = modelo_nb.predict(X_test)