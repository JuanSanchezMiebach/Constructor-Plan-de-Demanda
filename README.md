# S&OP Demand Translator - Streamlit

Aplicación Streamlit para convertir una **Salida Numérica** a la estructura estándar de **Plan de Demanda**.

## Qué hace

- Lee un archivo tipo `!PROYECTO PILOTO 1 INBRISA Salida Numérica 18.03.xlsx`
- Detecta automáticamente el horizonte mensual (`2026-mar`, `2026-abr`, etc.)
- Convierte el archivo a formato largo con `Periodo = YYYY-MM`
- Genera la estructura estándar de salida:
  - `Periodo`
  - `Compañía`
  - `País`
  - `Categoría`
  - `Marca`
  - `Marca BU`
  - `SKU`
  - `Descripción`
  - `Plan de Demanda Ajustada (V2) - Cajas`
  - `Precio Unitario $USD`
  - `Costo Unitario $USD`
  - `Fill Rate Objetivo`
- Permite enriquecer la demanda con:
  - archivo de **precios por SKU**
  - archivo **ABCXYZ por SKU**
  - archivo **maestro de homologación**
- Calcula el `Fill Rate Objetivo` a partir de una tabla editable de políticas ABCXYZ
- Exporta un Excel final con hojas de `Plan_Demanda`, `Alertas`, `Trazabilidad` y `Politica_ABCXYZ`

## Archivos recomendados

### 1) Archivo fuente
Excel con una hoja principal de salida numérica y columnas de meses tipo `YYYY-mmm`.

### 2) Archivo de precios
Columnas mínimas:
- `SKU`
- `Precio Unitario $USD`

### 3) Archivo ABCXYZ
Columnas mínimas:
- `SKU`
- `ABCXYZ`

### 4) Archivo maestro homologación
Columnas sugeridas:
- `SKU`
- `Compañía`
- `País`
- `Categoría`
- `Marca`
- `Marca BU`
- `Descripción`
- `Costo Unitario $USD`

## Estructura del repo

- `app.py`
- `requirements.txt`
- `.streamlit/config.toml`
- `templates/` con ejemplos auxiliares

## Cómo ejecutar localmente

```bash
pip install -r requirements.txt
streamlit run app.py
```

## Cómo desplegar en Streamlit Community Cloud

1. Crear un repositorio nuevo en GitHub.
2. Subir el contenido completo de esta carpeta.
3. En Streamlit Community Cloud, seleccionar el repo.
4. Definir `app.py` como archivo principal.
5. Deploy.

## Notas funcionales

- El traductor no altera la lógica del ecosistema futuro; solo normaliza la demanda.
- La clasificación ABCXYZ se usa únicamente en esta etapa para derivar el `Fill Rate Objetivo`.
- El archivo exportado queda listo para conectar después con MPS / MRP / PP.

## Cambios recientes

- La app ya no depende de rutas absolutas como `/mnt/data/...`; ahora usa las plantillas incluidas dentro del repositorio.
- Se agregó una pestaña **Descarga de plantillas** para bajar la plantilla objetivo y los archivos auxiliares antes de diligenciarlos.


## Politica ABCXYZ incluida
La politica por defecto incorpora las clases SAX, SAY y SAZ, ademas de AX, AY, AZ, BX, BY, BZ, CX, CY y CZ.
