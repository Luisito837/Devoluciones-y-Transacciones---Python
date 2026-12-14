# Devoluciones y Transacciones — Mobilvendor (Fase 1)

Aplicación de escritorio en Python (`Tkinter` + `Pandas` + `OpenPyXL`) para gestionar credenciales de 3 contextos de Mobilvendor, leer exportaciones Excel (`RefundModel.xlsx`), aplicar filtros configurables de rango de fechas (`Hasta ayer`, `Hasta la semana`, `Hasta el mes completo` —últimos 30 días—, o `Revisar todos`) y exclusión de descuentos, cruzar devoluciones entre los 3 contextos y exportar la comparación a `.xlsx`.

## Requisitos e instalación

1. Tener **Python 3.10+** instalado (incluye `tkinter` en instalaciones estándar de Windows).
2. Instalar las dependencias:

```bash
pip install -r requirements.txt
```

## Ejecución

Desde la raíz del proyecto:

```bash
python main.py
```

- En el primer arranque solicitará de forma obligatoria los nombres, usuarios y claves de los **3 contextos** y los guardará en `config_contextos.json`.
- Luego podrás abrir **Configuración / Usuarios y Claves** en cualquier momento para ver (mostrar/ocultar claves) y modificar los datos.
- Carga los 3 archivos Excel (`Cargar Excel 1`, `Cargar Excel 2`, `Cargar Excel 3`) y pulsa **Procesar / Comparar**.

## Pruebas automatizadas

```bash
pytest
```
