#!/usr/bin/env python3
"""Pantera Stock - Sistema de gestión de inventario."""

import json
import os
from datetime import datetime

ARCHIVO_DATOS = os.path.join(os.path.dirname(os.path.abspath(__file__)), "pantera_stock.json")
ANCHO_NOMBRE = 24


class Producto:
    def __init__(self, pid, nombre, stock, precio):
        self.id = pid
        self.nombre = nombre
        self.stock = stock
        self.precio = precio

    def fila(self):
        nombre = self.nombre[:ANCHO_NOMBRE]
        return f"{self.id:<6}| {nombre:<{ANCHO_NOMBRE}} | {self.stock:>7} | {self.precio:>10.2f}"


class Inventario:
    def __init__(self):
        self.productos = {}
        self.movimientos = []
        self.siguiente_id = 1

    def cargar(self):
        if not os.path.exists(ARCHIVO_DATOS):
            return
        try:
            with open(ARCHIVO_DATOS, "r", encoding="utf-8") as f:
                datos = json.load(f)
            self.siguiente_id = datos.get("siguiente_id", 1)
            for p in datos.get("productos", []):
                self.productos[p["id"]] = Producto(p["id"], p["nombre"], p["stock"], p["precio"])
            self.movimientos = datos.get("movimientos", [])
        except (json.JSONDecodeError, KeyError, TypeError):
            print("Advertencia: archivo de datos corrupto, se inicia con inventario vacío.")

    def guardar(self):
        datos = {
            "siguiente_id": self.siguiente_id,
            "productos": [
                {"id": p.id, "nombre": p.nombre, "stock": p.stock, "precio": p.precio}
                for p in self.productos.values()
            ],
            "movimientos": self.movimientos,
        }
        with open(ARCHIVO_DATOS, "w", encoding="utf-8") as f:
            json.dump(datos, f, ensure_ascii=False, indent=2)

    def agregar_producto(self, nombre, stock, precio):
        pid = self.siguiente_id
        self.siguiente_id += 1
        self.productos[pid] = Producto(pid, nombre, stock, precio)
        if stock > 0:
            self.registrar_movimiento("ENTRADA", pid, stock, "Alta de producto")
        self.guardar()
        return pid

    def eliminar_producto(self, pid):
        if pid not in self.productos:
            return False
        del self.productos[pid]
        self.guardar()
        return True

    def entrada_stock(self, pid, cantidad, motivo="Ingreso de inventario"):
        producto = self.productos.get(pid)
        if producto is None:
            return False
        producto.stock += cantidad
        self.registrar_movimiento("ENTRADA", pid, cantidad, motivo)
        self.guardar()
        return True

    def cambiar_precio(self, pid, precio):
        producto = self.productos.get(pid)
        if producto is None:
            return False
        producto.precio = precio
        self.guardar()
        return True

    def salida_stock(self, pid, cantidad, motivo="Retiro de inventario"):
        producto = self.productos.get(pid)
        if producto is None or cantidad > producto.stock:
            return False
        producto.stock -= cantidad
        self.registrar_movimiento("SALIDA", pid, cantidad, motivo)
        self.guardar()
        return True

    def registrar_movimiento(self, tipo, pid, cantidad, motivo):
        self.movimientos.append({
            "fecha": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "tipo": tipo,
            "id": pid,
            "cantidad": cantidad,
            "motivo": motivo,
        })

    def nombre_producto(self, pid):
        producto = self.productos.get(pid)
        return producto.nombre if producto else "(eliminado)"


def leer_entero(mensaje, minimo=None):
    while True:
        texto = input(mensaje).strip()
        try:
            valor = int(texto)
        except ValueError:
            print("  Debe ingresar un número entero.")
            continue
        if minimo is not None and valor < minimo:
            print(f"  El valor debe ser mayor o igual a {minimo}.")
            continue
        return valor


def leer_decimal(mensaje, minimo=None):
    while True:
        texto = input(mensaje).strip().replace(",", ".")
        try:
            valor = float(texto)
        except ValueError:
            print("  Debe ingresar un número válido.")
            continue
        if minimo is not None and valor < minimo:
            print(f"  El valor debe ser mayor o igual a {minimo}.")
            continue
        return valor


def leer_texto(mensaje):
    while True:
        texto = input(mensaje).strip()
        if texto:
            return texto
        print("  No puede estar vacío.")


def imprimir_tabla(productos):
    linea = "-" * (6 + 2 + ANCHO_NOMBRE + 3 + 7 + 3 + 10)
    print(f"{'ID':<6}| {'NOMBRE':<{ANCHO_NOMBRE}} | {'STOCK':>7} | {'PRECIO':>10}")
    print(linea)
    total = 0.0
    for p in productos:
        print(p.fila())
        total += p.stock * p.precio
    print(linea)
    print(f"{len(productos)} producto(s), valor total: {total:.2f}")


def mostrar_inventario(inv):
    print()
    if not inv.productos:
        print("No hay productos en el inventario.")
        return
    imprimir_tabla(list(inv.productos.values()))


def buscar_productos(inv):
    termino = leer_texto("Buscar por ID o nombre: ").lower()
    resultados = [p for p in inv.productos.values()
                  if termino in str(p.id) or termino in p.nombre.lower()]
    print()
    if not resultados:
        print("No se encontraron coincidencias.")
        return
    imprimir_tabla(resultados)


def mostrar_historial(inv):
    print()
    if not inv.movimientos:
        print("No hay movimientos registrados.")
        return
    for m in reversed(inv.movimientos):
        signo = "+" if m["tipo"] == "ENTRADA" else "-"
        print(f"[{m['fecha']}] {m['tipo']:<8} #{m['id']} {inv.nombre_producto(m['id'])}: "
              f"{signo}{m['cantidad']} ({m['motivo']})")


def importar_excel(inv):
    print()
    try:
        from openpyxl import load_workbook
    except ImportError:
        print("Falta la librería 'openpyxl'. Instálala con: pip install openpyxl")
        return
    ruta = leer_texto("Ruta del archivo Excel: ").strip('"').strip("'")
    if not os.path.exists(ruta):
        print("El archivo no existe.")
        return
    try:
        hoja = load_workbook(ruta, data_only=True).active
    except Exception:
        print("No se pudo abrir el archivo Excel (.xlsx).")
        return
    filas = list(hoja.iter_rows(values_only=True))
    if not filas:
        print("El archivo está vacío.")
        return
    cabecera = [str(c).strip().upper() for c in filas[0] if c is not None]
    esperada = ["ID", "NOMBRE", "STOCK", "PRECIO"]
    if cabecera != esperada:
        print(f"La primera fila debe ser exactamente: {' | '.join(esperada)}")
        return
    nuevos = actualizados = omitidos = 0
    for fila in filas[1:]:
        if fila is None or all(c is None for c in fila[:4]):
            continue
        try:
            pid = int(str(fila[0]).strip())
            if fila[1] is None:
                raise ValueError
            nombre = str(fila[1]).strip()
            stock = int(float(str(fila[2]).strip()))
            precio = float(str(fila[3]).strip().replace(",", "."))
            if pid <= 0 or not nombre or stock < 0 or precio < 0:
                raise ValueError
        except (ValueError, TypeError, IndexError):
            omitidos += 1
            continue
        existente = inv.productos.get(pid)
        if existente is not None:
            existente.nombre, existente.stock, existente.precio = nombre, stock, precio
            actualizados += 1
        else:
            inv.productos[pid] = Producto(pid, nombre, stock, precio)
            if stock > 0:
                inv.registrar_movimiento("ENTRADA", pid, stock, "Importación desde Excel")
            nuevos += 1
        inv.siguiente_id = max(inv.siguiente_id, pid + 1)
    inv.guardar()
    print(f"Importación completada: {nuevos} nuevo(s), {actualizados} actualizado(s), {omitidos} omitido(s).")


def exportar_excel(inv):
    print()
    if not inv.productos:
        print("No hay productos en el inventario.")
        return
    try:
        from openpyxl import Workbook
    except ImportError:
        print("Falta la librería 'openpyxl'. Instálala con: pip install openpyxl")
        return
    ruta = leer_texto("Ruta del archivo Excel de destino: ").strip('"').strip("'")
    if not ruta.lower().endswith(".xlsx"):
        ruta += ".xlsx"
    wb = Workbook()
    hoja = wb.active
    hoja.title = "Inventario"
    hoja.append(["ID", "NOMBRE", "STOCK", "PRECIO"])
    for p in inv.productos.values():
        hoja.append([p.id, p.nombre, p.stock, p.precio])
    try:
        wb.save(ruta)
    except OSError:
        print(f"No se pudo guardar el archivo en '{ruta}'.")
        return
    print(f"Exportación completada: {len(inv.productos)} producto(s) guardados en '{ruta}'.")


def main():
    inv = Inventario()
    inv.cargar()
    while True:
        print()
        print("============= PANTERA STOCK ============")
        print("1) Ver inventario")
        print("2) Agregar producto")
        print("3) Ingresar stock (entrada)")
        print("4) Quitar stock (salida)")
        print("5) Cambiar precio de producto")
        print("6) Eliminar producto")
        print("7) Historial de movimientos")
        print("8) Buscar producto (por ID o nombre)")
        print("9) Importar productos desde Excel")
        print("10) Exportar inventario a Excel")
        print("0) Salir")
        opcion = input("Seleccione una opción: ").strip()

        if opcion == "1":
            mostrar_inventario(inv)
        elif opcion == "2":
            nombre = leer_texto("Nombre del producto: ")
            stock = leer_entero("Stock inicial: ", 0)
            precio = leer_decimal("Precio unitario: ", 0)
            pid = inv.agregar_producto(nombre, stock, precio)
            print(f"Producto agregado con ID {pid}.")
        elif opcion == "3":
            mostrar_inventario(inv)
            if not inv.productos:
                continue
            pid = leer_entero("ID del producto: ")
            if pid not in inv.productos:
                print("No existe un producto con ese ID.")
                continue
            cantidad = leer_entero("Cantidad a ingresar: ", 1)
            inv.entrada_stock(pid, cantidad)
            print(f"Entrada de {cantidad} unidades registrada.")
        elif opcion == "4":
            mostrar_inventario(inv)
            if not inv.productos:
                continue
            pid = leer_entero("ID del producto: ")
            if pid not in inv.productos:
                print("No existe un producto con ese ID.")
                continue
            disponible = inv.productos[pid].stock
            cantidad = leer_entero(f"Cantidad a quitar (disponible: {disponible}): ", 1)
            if inv.salida_stock(pid, cantidad):
                print(f"Salida de {cantidad} unidades registrada.")
            else:
                print("Stock insuficiente para realizar la salida.")
        elif opcion == "5":
            mostrar_inventario(inv)
            if not inv.productos:
                continue
            pid = leer_entero("ID del producto: ")
            if pid not in inv.productos:
                print("No existe un producto con ese ID.")
                continue
            producto = inv.productos[pid]
            nuevo = leer_decimal(f"Precio actual: {producto.precio:.2f}. Nuevo precio: ", 0)
            inv.cambiar_precio(pid, nuevo)
            print(f"Precio de '{producto.nombre}' actualizado a {nuevo:.2f}.")
        elif opcion == "6":
            mostrar_inventario(inv)
            if not inv.productos:
                continue
            pid = leer_entero("ID del producto a eliminar: ")
            if inv.eliminar_producto(pid):
                print("Producto eliminado.")
            else:
                print("No existe un producto con ese ID.")
        elif opcion == "7":
            mostrar_historial(inv)
        elif opcion == "8":
            buscar_productos(inv)
        elif opcion == "9":
            importar_excel(inv)
        elif opcion == "10":
            exportar_excel(inv)
        elif opcion == "0":
            print("¡Hasta luego!")
            break
        else:
            print("Opción no válida.")


if __name__ == "__main__":
    main()
