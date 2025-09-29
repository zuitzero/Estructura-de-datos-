from datetime import datetime, timedelta

clientes = []
salas = []
reservaciones = []
folio_actual = 1

def generar_folio():
    global folio_actual
    folio = folio_actual
    folio_actual += 1
    return folio

def definir_cliente():
    id_cliente = len(clientes) + 1
    nombre = input("Ingrese el nombre del cliente: ").strip()
    apellidos = input("Ingrese los apellidos del cliente: ").strip()

    cliente = {
        "id": id_cliente,
        "nombre": nombre,
        "apellidos": apellidos
    }
    clientes.append(cliente)
    return cliente

def definir_sala():
    id_sala = len(salas) + 1
    nombre = input("Ingrese el nombre de la sala: ").strip()
    cupo = int(input("Ingrese el cupo de la sala: "))

    sala = {
        "id": id_sala,
        "nombre": nombre,
        "cupo": cupo
    }
    salas.append(sala)
    return sala

def reservar_sala():
    while True:
        try:
            id_cliente = int(input("Ingrese el ID del cliente: "))
            id_sala = int(input("Ingrese el ID de la sala: "))

            cliente = next((c for c in clientes if c["id"] == id_cliente), None)
            sala = next((s for s in salas if s["id"] == id_sala), None)

            if not cliente or not sala:
                raise ValueError("El ID del cliente o sala no existe")

            fecha_str = input("Ingrese la fecha de reservación (YYYY-MM-DD): ").strip()
            fecha_reserva = datetime.strptime(fecha_str, "%Y-%m-%d").date()
            hoy = datetime.today().date()

            if fecha_reserva < hoy + timedelta(days=2):
                raise ValueError("La reservación debe hacerse al menos con 2 días de anticipación")

            turnos = ["matutino", "vespertino", "nocturno"]
            turno = input("Ingrese el turno (matutino/vespertino/nocturno): ").strip().lower()
            if turno not in turnos:
                raise ValueError("Turno inválido, elija entre: matutino, vespertino o nocturno")

            for r in reservaciones:
                if r["sala"]["id"] == sala["id"] and r["fecha"] == fecha_reserva and r["turno"] == turno:
                    raise ValueError("Esa sala ya está reservada en esa fecha y turno")

            nombre_evento = input("Ingrese el nombre del evento: ").strip()
            if not nombre_evento:
                raise ValueError("El nombre del evento es obligatorio")

        except ValueError as e:
            print(f"Error: {e}")
        else:
            folio = generar_folio()
            reserva = {
                "folio": folio,
                "cliente": cliente,
                "sala": sala,
                "fecha": fecha_reserva,
                "turno": turno,
                "nombre_evento": nombre_evento
            }
            reservaciones.append(reserva)
            return reserva

def editar_evento():
    try:
        id_cliente = int(input("Ingrese el ID del cliente que hizo la reservación: "))
        reserva = None
        for r in reservaciones:
            if r["cliente"]["id"] == id_cliente:
                reserva = r
                break

        if not reserva:
            raise ValueError("No se encontró ninguna reservación con ese cliente")

        nuevo_nombre = input("Ingrese el nuevo nombre del evento: ").strip()
        if not nuevo_nombre:
            raise ValueError("El nombre no puede estar vacío")

        reserva["nombre_evento"] = nuevo_nombre
        print("Nombre del evento actualizado correctamente")

    except ValueError as e:
        print(f"Error: {e}")

def reporte_reservas():
    if not reservaciones:
        print("********")
        print("* NO HAY RESERVACIONES REGISTRADAS *")
        print("********")
        return

    fecha_str = input("Ingrese la fecha del reporte (YYYY-MM-DD): ").strip()
    try:
        fecha = datetime.strptime(fecha_str, "%Y-%m-%d").date()
    except ValueError:
        print("Formato de fecha inválido. Use YYYY-MM-DD.")
        return

    reservas_dia = [r for r in reservaciones if r["fecha"] == fecha]

    if not reservas_dia:
        print("********")
        print(f"* NO HAY RESERVACIONES PARA EL DÍA {fecha.strftime('%d/%m/%Y')} *")
        print("********")
        return

    print("*" * 80)
    print(f"{'REPORTE DE RESERVACIONES PARA EL DÍA ' + fecha.strftime('%d/%m/%Y'):^76}")
    print("*" * 80)
    print(f"{'SALA':<6}{'CLIENTE':<20}{'EVENTO':<35}{'TURNO':<15}")
    print("*" * 80)

    for r in reservas_dia:
        cliente_nombre = f"{r['cliente']['nombre']} {r['cliente']['apellidos']}"
        print(f"{r['sala']['id']:<6}{cliente_nombre:<20}{r['nombre_evento']:<35}{r['turno'].upper():<15}")

    print("*" * 80)
    print(f"{'* FIN DEL REPORTE *':^80}")
    print("*" * 80)

def menu():
    while True:
        print("\n--- MENÚ PRINCIPAL ---")
        print("1. Definir cliente")
        print("2. Definir sala")
        print("3. Reservar sala")
        print("4. Editar nombre del evento")
        print("5. Reporte por fecha")
        print("6. Salir\n")

        opcion = input("Seleccione una opción: ").strip()

        if opcion == "1":
            c = definir_cliente()
            print(f"\n--- Cliente creado ---\nID: {c['id']}\nNombre: {c['nombre']} {c['apellidos']}\n")

        elif opcion == "2":
            s = definir_sala()
            print(f"\n--- Sala creada ---\nID: {s['id']}\nNombre: {s['nombre']}\nCupo: {s['cupo']}\n")

        elif opcion == "3":
            r = reservar_sala()
            print(f"\n--- Reservación creada ---\nFolio: {r['folio']}\nCliente: {r['cliente']['nombre']} {r['cliente']['apellidos']} "
                  f"(ID {r['cliente']['id']})\nSala: {r['sala']['nombre']} (ID {r['sala']['id']})\n"
                  f"Fecha: {r['fecha'].strftime('%Y-%m-%d')}\nTurno: {r['turno']}\nEvento: {r['nombre_evento']}\n")

        elif opcion == "4":
            editar_evento()

        elif opcion == "5":
            reporte_reservas()

        elif opcion == "6":
            print("Saliendo del programa...")
            break

        else:
            print("Opción inválida, intente de nuevo")

menu()