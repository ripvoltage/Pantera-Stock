# Pantera Stock

Sistema de gestión de inventario por consola, escrito en Python puro (sin dependencias obligatorias). Permite administrar productos, controlar entradas/salidas de stock y llevar un historial de movimientos, con persistencia automática en un archivo JSON local.

## Características

- **Gestión de productos**: agregar, eliminar y listar productos con ID autogenerado, nombre, stock y precio.
- **Control de stock**: registrar entradas y salidas con validación de stock disponible.
- **Historial de movimientos**: registro con fecha y hora de cada entrada/salida, incluyendo el motivo.
- **Búsqueda**: por ID o nombre.
- **Valorización**: muestra el valor total del inventario en cada listado.
- **Importar/Exportar Excel**: carga masiva de productos desde `.xlsx` y exportación del inventario (requiere `openpyxl`).
- **Persistencia**: guarda automáticamente los datos en `pantera_stock.json`, tolerando archivos corruptos.

## Requisitos

- Python 3.x
- `openpyxl` (solo para importación/exportación de Excel):

```bash
pip install openpyxl
```

## Uso

```bash
python3 pantera_stock.py
```

Se presenta un menú interactivo:

```
============= PANTERA STOCK ============
1) Ver inventario
2) Agregar producto
3) Ingresar stock (entrada)
4) Quitar stock (salida)
5) Eliminar producto
6) Historial de movimientos
7) Buscar producto (por ID o nombre)
8) Importar productos desde Excel
9) Exportar inventario a Excel
0) Salir
```

### Importación desde Excel

El archivo `.xlsx` debe tener como primera fila exactamente:

| ID | NOMBRE | STOCK | PRECIO |
|----|--------|-------|--------|

Las filas con datos inválidos se omiten; si el ID ya existe, el producto se actualiza.
