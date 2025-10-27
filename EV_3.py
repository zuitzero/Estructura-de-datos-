import sqlite3
import csv
import json
from datetime import datetime, timedelta
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, Border, Side, Alignment

DB_NAME = "reservas.db"

def conectar_db():
    conn = sqlite3.connect(DB_NAME)
    conn.row_factory = sqlite3.Row
    return conn

def inicializar_db():
    conn = conectar_db()
    cur = conn.cursor()
    cur.executescript("""
    CREATE TABLE IF NOT EXISTS clientes (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        nombre TEXT NOT NULL,
        apellidos TEXT NOT NULL
    );
    CREATE TABLE IF NOT EXISTS salas (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        nombre TEXT NOT NULL,
        cupo INTEGER NOT NULL
    );
    CREATE TABLE IF NOT EXISTS reservaciones (
        folio INTEGER PRIMARY KEY AUTOINCREMENT,
        cliente_id INTEGER NOT NULL,
        sala_id INTEGER NOT NULL,
        fecha TEXT NOT NULL,  -- almacenada como mm-dd-YYYY
        turno TEXT NOT NULL,
        nombre_evento TEXT NOT NULL,
        FOREIGN KEY (cliente_id) REFERENCES clientes(id),
        FOREIGN KEY (sala_id) REFERENCES salas(id)
    );
    """)
    conn.commit()
    conn.close()

def fetchall_dicts(cursor):
    rows = cursor.fetchall()
    return [dict(row) for row in rows]

def listar_clientes(ordenado=True):
    conn = conectar_db()
    cur = conn.cursor()
    if ordenado:
        cur.execute("SELECT id, nombre, apellidos FROM clientes ORDER BY LOWER(apellidos), LOWER(nombre)")
    else:
        cur.execute("SELECT id, nombre, apellidos FROM clientes")
    res = fetchall_dicts(cur)
    conn.close()
    return res

def buscar_cliente_por_id(id_cliente):
    conn = conectar_db()
    cur = conn.cursor()
    cur.execute("SELECT id, nombre, apellidos FROM clientes WHERE id = ?", (id_cliente,))
    row = cur.fetchone()
    conn.close()
    return dict(row) if row else None

def crear_cliente(nombre, apellidos):
    conn = conectar_db()
    cur = conn.cursor()
    cur.execute("INSERT INTO clientes (nombre, apellidos) VALUES (?, ?)", (nombre, apellidos))
    conn.commit()
    idn = cur.lastrowid
    conn.close()
    return {"id": idn, "nombre": nombre, "apellidos": apellidos}

def listar_salas():
    conn = conectar_db()
    cur = conn.cursor()
    cur.execute("SELECT id, nombre, cupo FROM salas ORDER BY id")
    res = fetchall_dicts(cur)
    conn.close()
    return res

def buscar_sala_por_id(id_sala):
    conn = conectar_db()
    cur = conn.cursor()
    cur.execute("SELECT id, nombre, cupo FROM salas WHERE id = ?", (id_sala,))
    row = cur.fetchone()
    conn.close()
    return dict(row) if row else None

def crear_sala(nombre, cupo):
    conn = conectar_db()
    cur = conn.cursor()
    cur.execute("INSERT INTO salas (nombre, cupo) VALUES (?, ?)", (nombre, cupo))
    conn.commit()
    idn = cur.lastrowid
    conn.close()
    return {"id": idn, "nombre": nombre, "cupo": cupo}

TURNOS = ["matutino", "vespertino", "nocturno"]

def reservas_para_fecha(fecha_str):
    conn = conectar_db()
    cur = conn.cursor()
    cur.execute("""
        SELECT r.folio, r.fecha, r.turno, r.nombre_evento,
               c.id as cliente_id, c.nombre as cliente_nombre, c.apellidos as cliente_apellidos,
               s.id as sala_id, s.nombre as sala_nombre, s.cupo as sala_cupo
        FROM reservaciones r
        JOIN clientes c ON r.cliente_id = c.id
        JOIN salas s ON r.sala_id = s.id
        WHERE r.fecha = ?
        ORDER BY s.id, r.turno
    """, (fecha_str,))
    rows = fetchall_dicts(cur)
    conn.close()
    reservas = []
    for row in rows:
        reservas.append({
            "folio": row["folio"],
            "fecha": row["fecha"],
            "turno": row["turno"],
            "nombre_evento": row["nombre_evento"],
            "cliente": {"id": row["cliente_id"], "nombre": row["cliente_nombre"], "apellidos": row["cliente_apellidos"]},
            "sala": {"id": row["sala_id"], "nombre": row["sala_nombre"], "cupo": row["sala_cupo"]}
        })
    return reservas

def turnos_disponibles_para_sala_y_fecha(sala_id, fecha_str):
    conn = conectar_db()
    cur = conn.cursor()
    cur.execute("SELECT turno FROM reservaciones WHERE sala_id = ? AND fecha = ?", (sala_id, fecha_str))
    ocupados = [r["turno"] for r in cur.fetchall()]
    conn.close()
    return [t for t in TURNOS if t not in ocupados]

def salas_disponibles_para_fecha(fecha_str):
    salas = listar_salas()
    disponibles = []
    for s in salas:
        turnos_disp = turnos_disponibles_para_sala_y_fecha(s["id"], fecha_str)
        if turnos_disp:
            disponibles.append({"sala": s, "turnos_disponibles": turnos_disp})
    return disponibles

def crear_reservacion(cliente_id, sala_id, fecha_str, turno, nombre_evento):
    conn = conectar_db()
    cur = conn.cursor()
    cur.execute("""
        INSERT INTO reservaciones (cliente_id, sala_id, fecha, turno, nombre_evento)
        VALUES (?, ?, ?, ?, ?)
    """, (cliente_id, sala_id, fecha_str, turno, nombre_evento))
    conn.commit()
    folio = cur.lastrowid
    cliente = buscar_cliente_por_id(cliente_id)
    sala = buscar_sala_por_id(sala_id)
    conn.close()
    return {
        "folio": folio,
        "cliente": cliente,
        "sala": sala,
        "fecha": fecha_str,
        "turno": turno,
        "nombre_evento": nombre_evento
    }

def editar_nombre_evento(folio, nuevo_nombre):
    conn = conectar_db()
    cur = conn.cursor()
    cur.execute("UPDATE reservaciones SET nombre_evento = ? WHERE folio = ?", (nuevo_nombre, folio))
    conn.commit()
    conn.close()

def obtener_reservaciones_rango(fecha_inicio_str, fecha_fin_str):
    """
    Recibe fechas en mm-dd-YYYY, retorna reservaciones cuya fecha esté entre los dos extremos (inclusive).
    """
    fi = datetime.strptime(fecha_inicio_str, "%m-%d-%Y").date()
    ff = datetime.strptime(fecha_fin_str, "%m-%d-%Y").date()
    conn = conectar_db()
    cur = conn.cursor()
    cur.execute("""
        SELECT r.folio, r.fecha, r.turno, r.nombre_evento,
               c.id as cliente_id, c.nombre as cliente_nombre, c.apellidos as cliente_apellidos,
               s.id as sala_id, s.nombre as sala_nombre, s.cupo as sala_cupo
        FROM reservaciones r
        JOIN clientes c ON r.cliente_id = c.id
        JOIN salas s ON r.sala_id = s.id
        ORDER BY r.fecha, s.id
    """)
    all_rows = fetchall_dicts(cur)
    conn.close()
    resultados = []
    for row in all_rows:
        fecha_row = datetime.strptime(row["fecha"], "%m-%d-%Y").date()
        if fi <= fecha_row <= ff:
            resultados.append({
                "folio": row["folio"],
                "fecha": row["fecha"],
                "turno": row["turno"],
                "nombre_evento": row["nombre_evento"],
                "cliente": {"id": row["cliente_id"], "nombre": row["cliente_nombre"], "apellidos": row["cliente_apellidos"]},
                "sala": {"id": row["sala_id"], "nombre": row["sala_nombre"], "cupo": row["sala_cupo"]}
            })
    return resultados

def formato_fecha_obj_a_str(dt):
    return dt.strftime("%m-%d-%Y")

def solicitar_fecha_input(mensaje="Ingrese la fecha (MM-DD-AAAA) o 'C' para cancelar: "):
    while True:
        fecha_str = input(mensaje).strip()
        if fecha_str.upper() == "C":
            return None
        try:
            fecha_obj = datetime.strptime(fecha_str, "%m-%d-%Y").date()
            return fecha_obj
        except ValueError:
            print("Formato de fecha inválido. Use MM-DD-AAAA.")

def mostrar_clientes_ordenados():
    clientes = listar_clientes(ordenado=True)
    if not clientes:
        print("No hay clientes registrados.")
        return
    print("\n--- LISTADO DE CLIENTES (ID - Apellidos, Nombre) ---")
    print(f"{'ID':<6}{'APELLIDOS':<25}{'NOMBRE':<25}")
    print("-" * 56)
    for c in clientes:
        print(f"{c['id']:<6}{c['apellidos']:<25}{c['nombre']:<25}")
    print("-" * 56)

def definir_cliente():
    nombre = input("Ingrese el nombre del cliente: ").strip()
    apellidos = input("Ingrese los apellidos del cliente: ").strip()
    if not nombre or not apellidos:
        print("Nombre y apellidos son obligatorios.")
        return None
    cliente = crear_cliente(nombre, apellidos)
    print(f"Cliente creado: ID {cliente['id']} - {cliente['apellidos']}, {cliente['nombre']}")
    return cliente

def definir_sala():
    nombre = input("Ingrese el nombre de la sala: ").strip()
    try:
        cupo = int(input("Ingrese el cupo de la sala: ").strip())
        if cupo <= 0:
            print("El cupo debe ser mayor que 0.")
            return None
    except ValueError:
        print("Cupo inválido.")
        return None
    sala = crear_sala(nombre, cupo)
    print(f"Sala creada: ID {sala['id']} - {sala['nombre']} (Cupo {sala['cupo']})")
    return sala

def reservar_sala():
    clientes = listar_clientes()
    if not clientes:
        print("No hay clientes registrados. Registre al menos un cliente antes de reservar.")
        return None
    salas = listar_salas()
    if not salas:
        print("No hay salas registradas. Registre al menos una sala antes de reservar.")
        return None

    while True:
        mostrar_clientes_ordenados()
        entrada = input("Ingrese el ID del cliente que reservará (o 'C' para cancelar): ").strip()
        if entrada.upper() == "C":
            print("Operación cancelada.")
            return None
        try:
            id_cliente = int(entrada)
        except ValueError:
            print("ID inválido. Intente de nuevo.")
            continue
        cliente = buscar_cliente_por_id(id_cliente)
        if not cliente:
            print("No se encontró el ID. Vuelva a elegir o cancele (C).")
            continue
        break

    while True:
        fecha_obj = solicitar_fecha_input("Ingrese la fecha de reservación (MM-DD-AAAA) o 'C' para cancelar: ")
        if fecha_obj is None:
            print("Operación cancelada.")
            return None
        hoy = datetime.today().date()
        if fecha_obj < hoy + timedelta(days=2):
            print("La reservación debe hacerse al menos con 2 días de anticipación.")
            continue
        if fecha_obj.weekday() == 6:
            lunes = fecha_obj + timedelta(days=1)
            print(f"La fecha seleccionada cae en domingo. Se propone el lunes siguiente: {formato_fecha_obj_a_str(lunes)}")
            aceptar = input("¿Desea aceptar esta fecha? (S/N): ").strip().upper()
            if aceptar == "S":
                fecha_obj = lunes
            else:
                continue
        break

    fecha_str = formato_fecha_obj_a_str(fecha_obj)

    disponibles = salas_disponibles_para_fecha(fecha_str)
    if not disponibles:
        print(f"No hay salas con turnos disponibles para {fecha_str}.")
        return None

    print("\nSalas con disponibilidad para esa fecha:")
    print(f"{'ID':<6}{'NOMBRE':<30}{'CUPO':<6}{'TURNOS DISPONIBLES'}")
    print("-" * 70)
    for item in disponibles:
        s = item["sala"]
        t = ", ".join(item["turnos_disponibles"])
        print(f"{s['id']:<6}{s['nombre']:<30}{s['cupo']:<6}{t}")
    print("-" * 70)

    while True:
        entrada = input("Ingrese el ID de la sala que desea reservar (o 'C' para cancelar): ").strip()
        if entrada.upper() == "C":
            print("Operación cancelada.")
            return None
        try:
            id_sala = int(entrada)
        except ValueError:
            print("ID inválido.")
            continue
        sala = buscar_sala_por_id(id_sala)
        if not sala:
            print("No existe esa sala. Intente de nuevo.")
            continue
        turnos_disp = turnos_disponibles_para_sala_y_fecha(id_sala, fecha_str)
        if not turnos_disp:
            print("Esa sala no tiene turnos disponibles para la fecha elegida. Elija otra sala.")
            continue
        break

    while True:
        print("Turnos disponibles para la sala seleccionada:", ", ".join(turnos_disp))
        turno = input("Ingrese el turno (matutino/vespertino/nocturno) o 'C' para cancelar: ").strip().lower()
        if turno.upper() == "C":
            print("Operación cancelada.")
            return None
        if turno not in turnos_disp:
            print("Turno inválido o no disponible. Elija uno de los mostrados.")
            continue
        break

    while True:
        nombre_evento = input("Ingrese el nombre del evento: ").strip()
        if not nombre_evento:
            print("El nombre del evento no puede estar vacío.")
            continue
        break

    ocupados = [r["turno"] for r in reservas_para_fecha(fecha_str) if r["sala"]["id"] == sala["id"]]
    if turno in ocupados:
        print("Error: Esa sala ya fue reservada en ese turno y fecha (ocurrió antes de guardar). Operación cancelada.")
        return None

    reserva = crear_reservacion(cliente["id"], sala["id"], fecha_str, turno, nombre_evento)
    print("\n--- Reservación creada ---")
    print(f"Folio: {reserva['folio']}")
    print(f"Cliente: {cliente['nombre']} {cliente['apellidos']} (ID {cliente['id']})")
    print(f"Sala: {sala['nombre']} (ID {sala['id']}) - Cupo: {sala['cupo']}")
    print(f"Fecha: {reserva['fecha']}")
    print(f"Turno: {turno}")
    print(f"Evento: {nombre_evento}")
    return reserva

def editar_evento():
    conn = conectar_db()
    cur = conn.cursor()
    cur.execute("SELECT COUNT(*) as cnt FROM reservaciones")
    total = cur.fetchone()["cnt"]
    conn.close()
    if total == 0:
        print("No hay reservaciones registradas.")
        return

    while True:
        rango_inicio_obj = solicitar_fecha_input("Ingrese la fecha inicial del rango (MM-DD-AAAA) o 'C' para cancelar: ")
        if rango_inicio_obj is None:
            print("Operación cancelada.")
            return
        rango_fin_obj = solicitar_fecha_input("Ingrese la fecha final del rango (MM-DD-AAAA) o 'C' para cancelar: ")
        if rango_fin_obj is None:
            print("Operación cancelada.")
            return
        if rango_fin_obj < rango_inicio_obj:
            print("La fecha final no puede ser anterior a la inicial.")
            continue
        break

    fecha_inicio_str = formato_fecha_obj_a_str(rango_inicio_obj)
    fecha_fin_str = formato_fecha_obj_a_str(rango_fin_obj)

    reservas_rango = obtener_reservaciones_rango(fecha_inicio_str, fecha_fin_str)
    if not reservas_rango:
        print("No hay eventos registrados en ese rango de fechas.")
        return

    print("\nEventos en el rango seleccionado:")
    print(f"{'FOLIO':<8}{'FECHA':<12}{'SALA(ID)':<20}{'TURNO':<12}{'CLIENTE':<25}{'EVENTO'}")
    print("-" * 100)
    for r in reservas_rango:
        cliente_nombre = f"{r['cliente']['apellidos']}, {r['cliente']['nombre']}"
        sala_nombre = f"{r['sala']['nombre']} (ID {r['sala']['id']})"
        print(f"{r['folio']:<8}{r['fecha']:<12}{sala_nombre:<20}{r['turno']:<12}{cliente_nombre:<25}{r['nombre_evento']}")
    print("-" * 100)

    folios_validos = {r["folio"] for r in reservas_rango}
    while True:
        entrada = input("Ingrese el folio del evento que desea modificar (o 'C' para cancelar): ").strip()
        if entrada.upper() == "C":
            print("Operación cancelada.")
            return
        try:
            folio_sel = int(entrada)
        except ValueError:
            print("Folio inválido.")
            continue
        if folio_sel not in folios_validos:
            print("El folio no pertenece al rango mostrado. Vuelva a intentarlo o cancele.")
            continue
        break

    reserva_seleccionada = next(r for r in reservas_rango if r["folio"] == folio_sel)
    print(f"Evento seleccionado: {reserva_seleccionada['nombre_evento']} (Folio {reserva_seleccionada['folio']}) - Fecha {reserva_seleccionada['fecha']}")
    while True:
        nuevo_nombre = input("Ingrese el nuevo nombre del evento (no puede quedar vacío) o 'C' para cancelar: ").strip()
        if nuevo_nombre.upper() == "C":
            print("Operación cancelada.")
            return
        if not nuevo_nombre:
            print("El nombre no puede quedar vacío.")
            continue
        break

    editar_nombre_evento(folio_sel, nuevo_nombre)
    print("Nombre del evento actualizado correctamente.")

def reporte_reservas():
    fecha_obj = solicitar_fecha_input("Ingrese la fecha del reporte (MM-DD-AAAA) o presione Enter para usar la fecha actual: ")
    if fecha_obj is None:
        print("Operación cancelada.")
        return
    fecha_str = formato_fecha_obj_a_str(fecha_obj)

    reservas_dia = reservas_para_fecha(fecha_str)
    if not reservas_dia:
        print(f"No hay reservaciones para el día {fecha_str}.")
        return

    print("\n" + "*" * 80)
    print(f"REPORTE DE RESERVACIONES PARA EL DÍA {fecha_str}")
    print("*" * 80)
    print(f"{'FOLIO':<8}{'SALA(ID)':<20}{'CLIENTE':<30}{'EVENTO':<30}{'TURNO':<12}")
    print("-" * 120)
    for r in reservas_dia:
        cliente_nombre = f"{r['cliente']['apellidos']}, {r['cliente']['nombre']}"
        sala_info = f"{r['sala']['nombre']} (ID {r['sala']['id']})"
        print(f"{r['folio']:<8}{sala_info:<20}{cliente_nombre:<30}{r['nombre_evento']:<30}{r['turno']:<12}")
    print("-" * 120)

    while True:
        print("\n¿Desea exportar este reporte?")
        print("1. CSV")
        print("2. JSON")
        print("3. Excel (XLSX)")
        print("4. No exportar / Cancelar")
        opcion = input("Seleccione una opción: ").strip()
        if opcion == "1":
            nombre_archivo = f"reporte_{fecha_obj.strftime('%Y%m%d')}.csv"
            try:
                with open(nombre_archivo, "w", encoding="utf-8", newline="") as f:
                    writer = csv.writer(f)
                    writer.writerow(["folio", "fecha", "sala_id", "sala_nombre", "cupo", "cliente_id", "cliente_apellidos", "cliente_nombre", "evento", "turno"])
                    for r in reservas_dia:
                        writer.writerow([
                            r["folio"],
                            r["fecha"],
                            r["sala"]["id"],
                            r["sala"]["nombre"],
                            r["sala"]["cupo"],
                            r["cliente"]["id"],
                            r["cliente"]["apellidos"],
                            r["cliente"]["nombre"],
                            r["nombre_evento"],
                            r["turno"]
                        ])
                print(f"Reporte exportado a CSV: {nombre_archivo}")
            except Exception as e:
                print("Error exportando CSV:", e)
            break
        elif opcion == "2":
            nombre_archivo = f"reporte_{fecha_obj.strftime('%Y%m%d')}.json"
            try:
                data = []
                for r in reservas_dia:
                    data.append({
                        "folio": r["folio"],
                        "fecha": r["fecha"],
                        "sala": r["sala"],
                        "cliente": r["cliente"],
                        "evento": r["nombre_evento"],
                        "turno": r["turno"]
                    })
                with open(nombre_archivo, "w", encoding="utf-8") as f:
                    json.dump(data, f, ensure_ascii=False, indent=4)
                print(f"Reporte exportado a JSON: {nombre_archivo}")
            except Exception as e:
                print("Error exportando JSON:", e)
            break
        elif opcion == "3":
            nombre_archivo = f"reporte_{fecha_obj.strftime('%Y%m%d')}.xlsx"
            try:
                wb = Workbook()
                ws = wb.active
                ws.title = f"Reporte_{fecha_str}"
                ws.merge_cells("A1:J1")
                ws["A1"] = f"REPORTE DE RESERVACIONES - {fecha_str}"
                ws["A1"].font = Font(bold=True, size=14)
                ws["A1"].alignment = Alignment(horizontal="center")

                headers = ["Folio", "Fecha", "Sala ID", "Sala Nombre", "Cupo", "Cliente ID", "Cliente Apellidos", "Cliente Nombre", "Evento", "Turno"]
                for col_idx, h in enumerate(headers, start=1):
                    cell = ws.cell(row=2, column=col_idx, value=h)
                    cell.font = Font(bold=True)
                    side = Side(border_style="thick")
                    cell.border = Border(bottom=side)
                    cell.alignment = Alignment(horizontal="center")

                for row_idx, r in enumerate(reservas_dia, start=3):
                    ws.cell(row=row_idx, column=1, value=r["folio"])
                    ws.cell(row=row_idx, column=2, value=r["fecha"])
                    ws.cell(row=row_idx, column=3, value=r["sala"]["id"])
                    ws.cell(row=row_idx, column=4, value=r["sala"]["nombre"])
                    ws.cell(row=row_idx, column=5, value=r["sala"]["cupo"])
                    ws.cell(row=row_idx, column=6, value=r["cliente"]["id"])
                    ws.cell(row=row_idx, column=7, value=r["cliente"]["apellidos"])
                    ws.cell(row=row_idx, column=8, value=r["cliente"]["nombre"])
                    ws.cell(row=row_idx, column=9, value=r["nombre_evento"])
                    ws.cell(row=row_idx, column=10, value=r["turno"])
                    for col_idx in range(1, 11):
                        ws.cell(row=row_idx, column=col_idx).alignment = Alignment(horizontal="center")

                for col in ws.columns:
                    max_length = 0
                    column = col[0].column_letter
                    for cell in col:
                        try:
                            if cell.value:
                                max_length = max(max_length, len(str(cell.value)))
                        except:
                            pass
                    adjusted_width = (max_length + 2)
                    ws.column_dimensions[column].width = adjusted_width

                wb.save(nombre_archivo)
                print(f"Reporte exportado a Excel: {nombre_archivo}")
            except Exception as e:
                print("Error exportando Excel:", e)
            break
        elif opcion == "4":
            print("No se exportó el reporte.")
            break
        else:
            print("Opción inválida. Intente de nuevo.")

def menu():
    inicializar_db()
    while True:
        print("\n--- MENÚ PRINCIPAL ---")
        print("1. Registrar la reservación de una sala")
        print("2. Registrar nuevo cliente")
        print("3. Registrar nueva sala")
        print("4. Editar nombre del evento")
        print("5. Consultar reservaciones por fecha (reporte y exportar)")
        print("6. Listar clientes (ordenados)")
        print("7. Listar salas")
        print("8. Salir\n")

        opcion = input("Seleccione una opción: ").strip()

        if opcion == "1":
            reservar_sala()

        elif opcion == "2":
            definir_cliente()

        elif opcion == "3":
            definir_sala()

        elif opcion == "4":
            editar_evento()

        elif opcion == "5":
            entrada = input("Ingrese la fecha del reporte (MM-DD-AAAA) o presione Enter para usar la fecha actual: ").strip()
            if entrada == "":
                fecha_obj = datetime.today().date()
                fecha_str = formato_fecha_obj_a_str(fecha_obj)
                reservas_dia = reservas_para_fecha(fecha_str)
                if not reservas_dia:
                    print(f"No hay reservaciones para el día {fecha_str}.")
                else:
                    print("\n" + "*" * 80)
                    print(f"REPORTE DE RESERVACIONES PARA EL DÍA {fecha_str}")
                    print("*" * 80)
                    print(f"{'FOLIO':<8}{'SALA(ID)':<20}{'CLIENTE':<30}{'EVENTO':<30}{'TURNO':<12}")
                    print("-" * 120)
                    for r in reservas_dia:
                        cliente_nombre = f"{r['cliente']['apellidos']}, {r['cliente']['nombre']}"
                        sala_info = f"{r['sala']['nombre']} (ID {r['sala']['id']})"
                        print(f"{r['folio']:<8}{sala_info:<20}{cliente_nombre:<30}{r['nombre_evento']:<30}{r['turno']:<12}")
                    print("-" * 120)

                    while True:
                        print("\n¿Desea exportar este reporte?")
                        print("1. CSV")
                        print("2. JSON")
                        print("3. Excel (XLSX)")
                        print("4. No exportar / Cancelar")
                        opcion2 = input("Seleccione una opción: ").strip()
                        if opcion2 == "1":
                            nombre_archivo = f"reporte_{fecha_obj.strftime('%Y%m%d')}.csv"
                            try:
                                with open(nombre_archivo, "w", encoding="utf-8", newline="") as f:
                                    writer = csv.writer(f)
                                    writer.writerow(["folio", "fecha", "sala_id", "sala_nombre", "cupo", "cliente_id", "cliente_apellidos", "cliente_nombre", "evento", "turno"])
                                    for r in reservas_dia:
                                        writer.writerow([
                                            r["folio"],
                                            r["fecha"],
                                            r["sala"]["id"],
                                            r["sala"]["nombre"],
                                            r["sala"]["cupo"],
                                            r["cliente"]["id"],
                                            r["cliente"]["apellidos"],
                                            r["cliente"]["nombre"],
                                            r["nombre_evento"],
                                            r["turno"]
                                        ])
                                print(f"Reporte exportado a CSV: {nombre_archivo}")
                            except Exception as e:
                                print("Error exportando CSV:", e)
                            break
                        elif opcion2 == "2":
                            nombre_archivo = f"reporte_{fecha_obj.strftime('%Y%m%d')}.json"
                            try:
                                data = []
                                for r in reservas_dia:
                                    data.append({
                                        "folio": r["folio"],
                                        "fecha": r["fecha"],
                                        "sala": r["sala"],
                                        "cliente": r["cliente"],
                                        "evento": r["nombre_evento"],
                                        "turno": r["turno"]
                                    })
                                with open(nombre_archivo, "w", encoding="utf-8") as f:
                                    json.dump(data, f, ensure_ascii=False, indent=4)
                                print(f"Reporte exportado a JSON: {nombre_archivo}")
                            except Exception as e:
                                print("Error exportando JSON:", e)
                            break
                        elif opcion2 == "3":
                            nombre_archivo = f"reporte_{fecha_obj.strftime('%Y%m%d')}.xlsx"
                            try:
                                wb = Workbook()
                                ws = wb.active
                                ws.title = f"Reporte_{fecha_str}"
                                ws.merge_cells("A1:J1")
                                ws["A1"] = f"REPORTE DE RESERVACIONES - {fecha_str}"
                                ws["A1"].font = Font(bold=True, size=14)
                                ws["A1"].alignment = Alignment(horizontal="center")

                                headers = ["Folio", "Fecha", "Sala ID", "Sala Nombre", "Cupo", "Cliente ID", "Cliente Apellidos", "Cliente Nombre", "Evento", "Turno"]
                                for col_idx, h in enumerate(headers, start=1):
                                    cell = ws.cell(row=2, column=col_idx, value=h)
                                    cell.font = Font(bold=True)
                                    side = Side(border_style="thick")
                                    cell.border = Border(bottom=side)
                                    cell.alignment = Alignment(horizontal="center")

                                for row_idx, r in enumerate(reservas_dia, start=3):
                                    ws.cell(row=row_idx, column=1, value=r["folio"])
                                    ws.cell(row=row_idx, column=2, value=r["fecha"])
                                    ws.cell(row=row_idx, column=3, value=r["sala"]["id"])
                                    ws.cell(row=row_idx, column=4, value=r["sala"]["nombre"])
                                    ws.cell(row=row_idx, column=5, value=r["sala"]["cupo"])
                                    ws.cell(row=row_idx, column=6, value=r["cliente"]["id"])
                                    ws.cell(row=row_idx, column=7, value=r["cliente"]["apellidos"])
                                    ws.cell(row=row_idx, column=8, value=r["cliente"]["nombre"])
                                    ws.cell(row=row_idx, column=9, value=r["nombre_evento"])
                                    ws.cell(row=row_idx, column=10, value=r["turno"])
                                    for col_idx in range(1, 11):
                                        ws.cell(row=row_idx, column=col_idx).alignment = Alignment(horizontal="center")

                                for col in ws.columns:
                                    max_length = 0
                                    column = col[0].column_letter
                                    for cell in col:
                                        try:
                                            if cell.value:
                                                max_length = max(max_length, len(str(cell.value)))
                                        except:
                                            pass
                                    adjusted_width = (max_length + 2)
                                    ws.column_dimensions[column].width = adjusted_width

                                wb.save(nombre_archivo)
                                print(f"Reporte exportado a Excel: {nombre_archivo}")
                            except Exception as e:
                                print("Error exportando Excel:", e)
                            break
                        elif opcion2 == "4":
                            print("No se exportó el reporte.")
                            break
                        else:
                            print("Opción inválida. Intente de nuevo.")
            else:
                try:
                    fecha_obj = datetime.strptime(entrada, "%m-%d-%Y").date()
                except ValueError:
                    print("Formato inválido. Use MM-DD-AAAA.")
                    continue

                fecha_str = formato_fecha_obj_a_str(fecha_obj)
                reservas_dia = reservas_para_fecha(fecha_str)
                if not reservas_dia:
                    print(f"No hay reservaciones para el día {fecha_str}.")
                else:
                    print("\n" + "*" * 80)
                    print(f"REPORTE DE RESERVACIONES PARA EL DÍA {fecha_str}")
                    print("*" * 80)
                    print(f"{'FOLIO':<8}{'SALA(ID)':<20}{'CLIENTE':<30}{'EVENTO':<30}{'TURNO':<12}")
                    print("-" * 120)
                    for r in reservas_dia:
                        cliente_nombre = f"{r['cliente']['apellidos']}, {r['cliente']['nombre']}"
                        sala_info = f"{r['sala']['nombre']} (ID {r['sala']['id']})"
                        print(f"{r['folio']:<8}{sala_info:<20}{cliente_nombre:<30}{r['nombre_evento']:<30}{r['turno']:<12}")
                    print("-" * 120)
                    
                    while True:
                        print("\n¿Desea exportar este reporte?")
                        print("1. CSV")
                        print("2. JSON")
                        print("3. Excel (XLSX)")
                        print("4. No exportar / Cancelar")
                        opcion2 = input("Seleccione una opción: ").strip()
                        if opcion2 == "1":
                            nombre_archivo = f"reporte_{fecha_obj.strftime('%Y%m%d')}.csv"
                            try:
                                with open(nombre_archivo, "w", encoding="utf-8", newline="") as f:
                                    writer = csv.writer(f)
                                    writer.writerow(["folio", "fecha", "sala_id", "sala_nombre", "cupo", "cliente_id", "cliente_apellidos", "cliente_nombre", "evento", "turno"])
                                    for r in reservas_dia:
                                        writer.writerow([
                                            r["folio"],
                                            r["fecha"],
                                            r["sala"]["id"],
                                            r["sala"]["nombre"],
                                            r["sala"]["cupo"],
                                            r["cliente"]["id"],
                                            r["cliente"]["apellidos"],
                                            r["cliente"]["nombre"],
                                            r["nombre_evento"],
                                            r["turno"]
                                        ])
                                print(f"Reporte exportado a CSV: {nombre_archivo}")
                            except Exception as e:
                                print("Error exportando CSV:", e)
                            break
                        elif opcion2 == "2":
                            nombre_archivo = f"reporte_{fecha_obj.strftime('%Y%m%d')}.json"
                            try:
                                data = []
                                for r in reservas_dia:
                                    data.append({
                                        "folio": r["folio"],
                                        "fecha": r["fecha"],
                                        "sala": r["sala"],
                                        "cliente": r["cliente"],
                                        "evento": r["nombre_evento"],
                                        "turno": r["turno"]
                                    })
                                with open(nombre_archivo, "w", encoding="utf-8") as f:
                                    json.dump(data, f, ensure_ascii=False, indent=4)
                                print(f"Reporte exportado a JSON: {nombre_archivo}")
                            except Exception as e:
                                print("Error exportando JSON:", e)
                            break
                        elif opcion2 == "3":
                            nombre_archivo = f"reporte_{fecha_obj.strftime('%Y%m%d')}.xlsx"
                            try:
                                wb = Workbook()
                                ws = wb.active
                                ws.title = f"Reporte_{fecha_str}"
                                ws.merge_cells("A1:J1")
                                ws["A1"] = f"REPORTE DE RESERVACIONES - {fecha_str}"
                                ws["A1"].font = Font(bold=True, size=14)
                                ws["A1"].alignment = Alignment(horizontal="center")

                                headers = ["Folio", "Fecha", "Sala ID", "Sala Nombre", "Cupo", "Cliente ID", "Cliente Apellidos", "Cliente Nombre", "Evento", "Turno"]
                                for col_idx, h in enumerate(headers, start=1):
                                    cell = ws.cell(row=2, column=col_idx, value=h)
                                    cell.font = Font(bold=True)
                                    side = Side(border_style="thick")
                                    cell.border = Border(bottom=side)
                                    cell.alignment = Alignment(horizontal="center")

                                for row_idx, r in enumerate(reservas_dia, start=3):
                                    ws.cell(row=row_idx, column=1, value=r["folio"])
                                    ws.cell(row=row_idx, column=2, value=r["fecha"])
                                    ws.cell(row=row_idx, column=3, value=r["sala"]["id"])
                                    ws.cell(row=row_idx, column=4, value=r["sala"]["nombre"])
                                    ws.cell(row=row_idx, column=5, value=r["sala"]["cupo"])
                                    ws.cell(row=row_idx, column=6, value=r["cliente"]["id"])
                                    ws.cell(row=row_idx, column=7, value=r["cliente"]["apellidos"])
                                    ws.cell(row=row_idx, column=8, value=r["cliente"]["nombre"])
                                    ws.cell(row=row_idx, column=9, value=r["nombre_evento"])
                                    ws.cell(row=row_idx, column=10, value=r["turno"])
                                    for col_idx in range(1, 11):
                                        ws.cell(row=row_idx, column=col_idx).alignment = Alignment(horizontal="center")

                                for col in ws.columns:
                                    max_length = 0
                                    column = col[0].column_letter
                                    for cell in col:
                                        try:
                                            if cell.value:
                                                max_length = max(max_length, len(str(cell.value)))
                                        except:
                                            pass
                                    adjusted_width = (max_length + 2)
                                    ws.column_dimensions[column].width = adjusted_width

                                wb.save(nombre_archivo)
                                print(f"Reporte exportado a Excel: {nombre_archivo}")
                            except Exception as e:
                                print("Error exportando Excel:", e)
                            break
                        elif opcion2 == "4":
                            print("No se exportó el reporte.")
                            break
                        else:
                            print("Opción inválida. Intente de nuevo.")
        elif opcion == "6":
            mostrar_clientes_ordenados()
        elif opcion == "7":
            salas = listar_salas()
            if not salas:
                print("No hay salas registradas.")
            else:
                print(f"{'ID':<6}{'NOMBRE':<30}{'CUPO':<6}")
                print("-" * 44)
                for s in salas:
                    print(f"{s['id']:<6}{s['nombre']:<30}{s['cupo']:<6}")
                print("-" * 44)
        elif opcion == "8":
            confirmar = input("¿Confirma que desea salir? (S/N): ").strip().upper()
            if confirmar == "S":
                print("Saliendo del programa...")
                break
            else:
                print("Salida cancelada. Regresando al menú principal.")
        else:
            print("Opción inválida, intente de nuevo.")

if __name__ == "__main__":
    menu()