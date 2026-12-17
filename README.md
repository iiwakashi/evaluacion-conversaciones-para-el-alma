# Evaluación Conversaciones para el alma

Aplicación Streamlit para comparar las mediciones de entrada y salida de Conversaciones para el alma por persona.

## Funcionamiento

1. Carga y valida el Excel de entrada.
2. Carga y valida el Excel de salida.
3. Lee únicamente la hoja `Sheet1` de cada archivo; las demás hojas se ignoran.
4. Cruza las personas por `Número de documento`; el nombre (`Nombre2`) se usa solamente como filtro visible.
5. Clasifica cada respuesta con las reglas incluidas en `bienestar/rules.py`: rojo = 1, amarillo = 2 y verde = 3.
6. Muestra todos los indicadores con un círculo pequeño para entrada y uno grande para salida.
7. Calcula cuatro métricas para la persona seleccionada: mejoran, empeoran, siguen igual y resultado neto.
8. Oculta los controles de carga después de validar ambos archivos y permite reemplazarlos con `Cambiar archivos`.
9. Filtra por territorio (columna `Ciudad`); si cambia entre entrada y salida, usa el de salida y avisa.
10. Descarga la vista individual en PDF carta horizontal.
11. Descarga un Excel con nombre, cédula, territorio y las cuatro métricas de las personas del territorio elegido, o de todas.

El resultado neto es `indicadores que mejoran - indicadores que empeoran`.

## Validaciones

La visualización solo se habilita cuando ambos archivos cumplen las condiciones necesarias:

- existe la hoja `Sheet1`;
- están las 17 columnas predeterminadas del formulario (lista en `bienestar/rules.py`); las adicionales se ignoran;
- todas las personas tienen documento, nombre y ciudad;
- hay una fila por persona y momento;
- todas las respuestas corresponden a rojo, amarillo o verde;
- existe al menos una persona en ambos momentos.

Las filas completamente vacías se ignoran. Las personas cuyo documento está en un solo archivo no se comparan: la app dice cuántas son por territorio y muestra la lista.

## Corrección de documentos

Los documentos mal digitados que ya se verificaron se corrigen al leer el archivo, sin modificar el Excel.
Se configuran en los secretos de Streamlit (en línea: **Settings → Secrets**; local: `.streamlit/secrets.toml`,
que no se sube al repositorio). Nunca deben escribirse en el código:

```toml
[[document_corrections]]
name = "Nombre como aparece en el archivo"
wrong = "documento errado"
correct = "documento correcto"
```

Solo se aplica si coinciden el nombre y el documento errado. La app avisa cuántos documentos corrigió.

## Ejecución local

```powershell
py -m venv .venv
.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
streamlit run app.py
```

La aplicación procesa los archivos en memoria. No los guarda en disco ni los incluye en el repositorio.

## Pruebas

```powershell
python -m pip install pytest
python -m pytest
```

Las pruebas crean libros sintéticos; no utilizan información personal ni archivos de producción.
