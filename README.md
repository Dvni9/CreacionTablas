# CreacionTablas — Cruce y Generación de Excels

Aplicación en Python para cruzar hojas de cálculo Excel y generar tablas consolidadas listas para informes.

> **Categoría:** Procesamiento de Datos · Automatización Excel  
> **Stack principal:** Python 3 · Excel / Pandas · Batch  
> **Autor:** Daniel San Miguel López  
> **Portfolio:** https://danielsanmiguel.vercel.app

---

## 1. Funcionalidades principales

1. **Cruce automatizado de archivos Excel:**
   - Lectura, emparejamiento y consolidación de registros desde múltiples hojas mediante `Creartablas.py`.
   - Lanzador `Iniciar_Cruce_Excels.bat` para ejecución directa por usuarios no técnicos.

---

## 2. Arquitectura del repositorio

```text
CreacionTablas/
├── .gitignore
├── Creartablas.py
└── Iniciar_Cruce_Excels.bat
```

---

## 3. Puesta en marcha

```bash
# Clonar el repositorio
git clone https://github.com/Dvni9/CreacionTablas.git
cd CreacionTablas

# Ejecutar
Iniciar_Cruce_Excels.bat
# o desde terminal:
python Creartablas.py
```

---

## 4. Tecnologías utilizadas

| Capa | Tecnología | Uso |
|---|---|---|
| Lenguaje | Python 3 | Cruce y transformación de tablas |
| Automatización | Batch (.bat) | Arranque en un clic en Windows |
