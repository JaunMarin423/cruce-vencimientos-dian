# Cruce Vencimientos DIAN

> Automatiza la asignación de fechas de declaración y pago de renta cruzando los últimos dígitos de la cédula con el calendario tributario DIAN.

## ¿Qué hace?

Toma dos archivos Excel —listado de contribuyentes y calendario de vencimientos— y genera un tercero con la columna **"Fecha declaración y pago"** asignada automáticamente según los últimos 2 dígitos de cada cédula.

## Archivos del proyecto

| Archivo | Descripción |
|---|---|
| `procesador.py` | Módulo core (lógica de cruce) |
| `app.py` | Servidor web Flask |
| `templates/index.html` | Interfaz de usuario |
| `requirements.txt` | Dependencias Python |
| `start.sh` | Script de inicio |
| `dist/ProcesadorDIAN` | ✅ Ejecutable portátil (no requiere Python) |

## Cómo usar

### Opción 1 — Ejecutable portátil (recomendado)

```bash
./start.sh
# Abre http://localhost:5000
```

No requiere Python ni instalar nada. El ejecutable está en `dist/ProcesadorDIAN`.

### Opción 2 — Python

```bash
pip install -r requirements.txt
python3 app.py
```

### Opción 3 — Línea de comandos

```bash
python3 procesador.py VENCIMIENTOS.xlsx "Calendario Tributario 2026.xlsx"
```

## Build del ejecutable

```bash
pip install pyinstaller
pyinstaller --onefile --add-data "templates:templates" --name "ProcesadorDIAN" app.py
```

## Subir a GitHub

### Nombre sugerido para el repo

**`cruce-vencimientos-dian`**

Alternativas: `procesador-vencimientos-dian`, `dian-fecha-declaracion`

### .gitignore sugerido

```gitignore
__pycache__/
*.pyc
build/
dist/
*.spec
*.xlsx
```

> Los archivos `.xlsx` (contribuyentes y calendario) deben estar en `.gitignore` porque contienen datos sensibles. Cada usuario usa los suyos.

## Tecnologías

- Python 3.8+
- Flask (web)
- Pandas / OpenPyXL (Excel)
- PyInstaller (ejecutable portátil)
