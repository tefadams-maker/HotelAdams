# ==============================================================================
# HOTEL ADAMS - SISTEMA DE GESTIÓN
# Backend: Flask + SQLAlchemy + SQLite
# ==============================================================================

from flask import (
    Flask, render_template, request, redirect, url_for,
    flash, session, send_file, abort,
)
from sqlalchemy import or_, func
from database import (
    db, Habitacion, Huesped, Reserva, Usuario,
    Producto, CargoExtra, VentaBar, Servicio,
    OrdenServicio, DetalleOrdenServicio, Egreso,
    HistorialLimpieza,
)
from datetime import datetime, timedelta
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from io import BytesIO
from functools import wraps
import os
import secrets
import shutil

# ==============================================================================
# CONFIGURACIÓN
# ==============================================================================

app = Flask(__name__)
app.config["SECRET_KEY"] = os.environ.get("SECRET_KEY", secrets.token_hex(32))
app.config["SQLALCHEMY_DATABASE_URI"] = "sqlite:///hotel_adams.db"
app.config["SQLALCHEMY_TRACK_MODIFICATIONS"] = False

db.init_app(app)

# ==============================================================================
# DATOS INICIALES
# ==============================================================================

HABITACIONES_DATA = [
    # Piso 2do
    ("200", "S", "2do", 40), ("201", "Q+M", "2do", 110), ("202", "M", "2do", 55),
    ("203", "M+S", "2do", 85), ("204", "M", "2do", 55), ("205", "M+S", "2do", 85),
    ("206", "S", "2do", 45), ("207", "M", "2do", 55),
    # Piso 3ro
    ("300", "C", "3ro", 80), ("301", "J", "3ro", 100), ("302", "Q+S", "3ro", 95),
    ("303", "Q+S", "3ro", 95), ("304", "M", "3ro", 55), ("305", "Q+S", "3ro", 95),
    ("306", "M", "3ro", 55), ("307", "Q+S", "3ro", 95), ("308", "M", "3ro", 55),
    ("309", "S", "3ro", 45),
    # Piso 4to
    ("400", "C", "4to", 80), ("401", "J", "4to", 100), ("402", "Q+M", "4to", 110),
    ("403", "Q", "4to", 65), ("404", "M", "4to", 55), ("405", "Q", "4to", 65),
    ("406", "M", "4to", 55), ("407", "Q", "4to", 65), ("408", "M", "4to", 55),
    ("409", "S", "4to", 45),
    # Piso 5to
    ("500", "C", "5to", 80), ("501", "J", "5to", 100), ("502", "Q+M", "5to", 110),
    ("503", "Q+S", "5to", 95), ("504", "M", "5to", 55), ("505", "Q+S", "5to", 95),
    ("506", "M", "5to", 55), ("507", "S+S", "5to", 80), ("508", "M", "5to", 55),
    ("509", "S", "5to", 45),
    # Piso 6to / Especiales
    ("601", "T", "6to", 120), ("602", "M", "6to", 55), ("603", "T", "6to", 120),
    ("Dpto-01", "Q", "6to", 180), ("Dpto-02", "M+S", "6to", 200),
    # Piso 7mo
    ("Dpto 1- Sala", "SALA", "7mo", 150), ("Dpto 2- Sala", "SALA", "7mo", 150),
    ("Dpto 2-A", "S", "7mo", 45), ("Dpto 2-B", "M", "7mo", 55),
]

ESTADOS_LIMPIEZA_VALIDOS = {"Limpia", "Sucia", "En Mantenimiento"}

BACKUP_INTERVALO_DIAS = 2
BACKUP_DIR = os.path.join(os.path.dirname(__file__), "backups")
DB_PATH = os.path.join(os.path.dirname(__file__), "instance", "hotel_adams.db")


def hacer_backup_si_toca():
    os.makedirs(BACKUP_DIR, exist_ok=True)
    if not os.path.exists(DB_PATH):
        return
    backups = sorted(
        [f for f in os.listdir(BACKUP_DIR) if f.endswith(".db")],
        reverse=True,
    )
    if backups:
        ultimo = backups[0]
        try:
            fecha_ultimo = datetime.strptime(ultimo[:10], "%Y-%m-%d")
            if (datetime.now() - fecha_ultimo).days < BACKUP_INTERVALO_DIAS:
                return
        except ValueError:
            pass
    nombre = datetime.now().strftime("%Y-%m-%d_%H-%M") + "_hotel_adams.db"
    shutil.copy2(DB_PATH, os.path.join(BACKUP_DIR, nombre))
    # Conservar solo los últimos 30 backups
    todos = sorted(os.listdir(BACKUP_DIR), reverse=True)
    for viejo in todos[30:]:
        os.remove(os.path.join(BACKUP_DIR, viejo))


def _migrar_columnas():
    """Agrega columnas nuevas a tablas existentes sin borrar datos."""
    migraciones = [
        ("reserva",          "registrado_por",   "VARCHAR(100)"),
        ("venta_bar",        "registrado_por",   "VARCHAR(100)"),
        ("cargo_extra",      "registrado_por",   "VARCHAR(100)"),
        ("orden_servicio",   "registrado_por",   "VARCHAR(100)"),
        ("orden_servicio",   "fecha_entrega_real","DATETIME"),
        ("habitacion",       "notas_internas",   "TEXT"),
    ]
    with db.engine.connect() as conn:
        for tabla, columna, tipo in migraciones:
            try:
                conn.execute(db.text(f"ALTER TABLE {tabla} ADD COLUMN {columna} {tipo}"))
                conn.commit()
            except Exception:
                pass  # La columna ya existe, se ignora


def inicializar_database():
    with app.app_context():
        db.create_all()
        _migrar_columnas()

        if Habitacion.query.count() == 0:
            for numero, tipo, piso, precio in HABITACIONES_DATA:
                db.session.add(
                    Habitacion(numero=numero, tipo=tipo, piso=piso, precio_base=precio)
                )
            db.session.commit()

        if Usuario.query.count() == 0:
            usuarios_seed = [
                ("Jimmy",    "jimmy@hoteladams.com",    "3652285",  "Jimmy",    "Supervisor"),
                ("Fioadmin", "fioadmin@hoteladams.com", "Bombom",   "Fioadmin", "Administrador"),
                ("Rusbel",   "rusbel@hoteladams.com",   "Burbuja",  "Rusbel",   "Recepcionista"),
                ("Elvia",    "elvia@hoteladams.com",    "Bellota",  "Elvia",    "Recepcionista"),
                ("limpieza", "limpieza@hoteladams.com", "limpieza1","Limpieza", "Limpieza"),
            ]
            for username, email, password, nombre, rol in usuarios_seed:
                db.session.add(Usuario(
                    username=username, email=email, password=password,
                    nombre_completo=nombre, rol=rol,
                ))
            db.session.commit()


# ==============================================================================
# HELPERS
# ==============================================================================

def login_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        if "user_id" not in session:
            return redirect(url_for("login"))
        return f(*args, **kwargs)
    return decorated


def rol_requerido(*roles):
    def decorator(f):
        @wraps(f)
        def decorated(*args, **kwargs):
            if session.get("usuario_rol") not in roles:
                flash("❌ No tienes permiso para acceder", "danger")
                return redirect(url_for("index"))
            return f(*args, **kwargs)
        return decorated
    return decorator


def safe_float(val):
    if val is None:
        return 0.0
    try:
        return float(str(val).strip()) if str(val).strip() else 0.0
    except (ValueError, TypeError):
        return 0.0


def _empresa_de_credito(observaciones):
    """Extrae el nombre de empresa de crédito de las observaciones."""
    if observaciones and "[CRÉDITO]" in observaciones:
        return observaciones.split("[CRÉDITO]")[1].split("|")[0].strip()
    return ""


def _construir_obs_pago(metodo, monto1=None, metodo1=None, monto2=None, metodo2=None, empresa=""):
    """Construye el string de observaciones de pago según el tipo."""
    if metodo.startswith("Mixto"):
        return f"[DIVIDIDO] S/ {monto1:.2f} ({metodo1}) + S/ {monto2:.2f} ({metodo2})"
    if metodo == "Crédito" and empresa:
        return f"[CRÉDITO] {empresa}"
    return ""


# ==============================================================================
# AUTENTICACIÓN
# ==============================================================================

@app.route("/login", methods=["GET", "POST"])
def login():
    if "user_id" in session:
        return redirect(url_for("index"))

    if request.method == "POST":
        usuario = Usuario.query.filter_by(username=request.form["username"]).first()
        if usuario and usuario.check_password(request.form["password"]) and usuario.activo:
            session.update({
                "user_id": usuario.id,
                "username": usuario.username,
                "usuario_nombre": usuario.nombre_completo,
                "usuario_rol": usuario.rol,
            })
            flash("✅ Bienvenido/a!", "success")
            return redirect(url_for("index"))
        flash("❌ Usuario o contraseña incorrectos", "danger")
    return render_template("login.html")


@app.route("/logout")
def logout():
    session.clear()
    flash("Has cerrado sesión correctamente", "info")
    return redirect(url_for("login"))


# ==============================================================================
# DASHBOARD PRINCIPAL
# ==============================================================================

@app.route("/")
@login_required
def index():
    rol_usuario = session.get("usuario_rol", "")
    filtro_piso = request.args.get("piso", "")
    filtro_tipo = request.args.get("tipo", "")

    if rol_usuario == "Limpieza":
        habitaciones = Habitacion.query.filter(
            Habitacion.estado_limpieza.in_(["Sucia", "En Mantenimiento"])
        ).order_by(Habitacion.piso, Habitacion.numero).all()
    else:
        habitaciones = Habitacion.query.order_by(Habitacion.piso, Habitacion.numero).all()

    if filtro_piso:
        habitaciones = [h for h in habitaciones if h.piso == filtro_piso]
    if filtro_tipo:
        habitaciones = [h for h in habitaciones if h.tipo.lower() == filtro_tipo.lower()]

    reservas_activas = Reserva.query.filter_by(estado="Activa").all()
    hoy = datetime.now().date()

    salen_hoy = [
        {
            "habitacion_numero": r.habitacion.numero,
            "huesped_nombre": f"{r.huesped.nombre} {r.huesped.apellido}",
            "id_reserva": r.id,
        }
        for r in reservas_activas
        if r.fecha_salida and r.fecha_salida.date() == hoy
    ]

    ocupacion = {
        r.habitacion.numero: {
            "huesped": f"{r.huesped.nombre} {r.huesped.apellido}",
            "fecha_entrada": r.fecha_entrada.strftime("%d/%m %H:%M"),
            "fecha_salida": r.fecha_salida.strftime("%d/%m") if r.fecha_salida else "-",
            "id_reserva": r.id,
        }
        for r in reservas_activas
    }

    disponibles = sum(1 for h in habitaciones if h.estado_ocupacion == "Disponible")
    ocupadas = sum(1 for h in habitaciones if h.estado_ocupacion == "Ocupada")
    sucias = sum(1 for h in habitaciones if h.estado_limpieza == "Sucia")

    # Próximas llegadas (pre-reservas de los próximos 7 días)
    proximas = Reserva.query.filter(
        Reserva.estado == "Reservada",
        Reserva.fecha_entrada >= datetime.now(),
        Reserva.fecha_entrada <= datetime.now() + timedelta(days=7),
    ).order_by(Reserva.fecha_entrada).all()

    # Datos para gráficas (últimos 7 días)
    chart_dias, chart_ingresos = [], []
    for i in range(6, -1, -1):
        dia = hoy - timedelta(days=i)
        inicio = datetime.combine(dia, datetime.min.time())
        fin = datetime.combine(dia, datetime.max.time())
        total = db.session.query(func.sum(Reserva.precio_pagado)).filter(
            Reserva.fecha_entrada.between(inicio, fin),
            Reserva.estado.in_(["Activa", "Finalizada"]),
        ).scalar() or 0
        chart_dias.append(dia.strftime("%d/%m"))
        chart_ingresos.append(round(float(total), 2))

    # Métodos de pago últimos 30 días
    hace_30 = datetime.now() - timedelta(days=30)
    metodos_raw = db.session.query(
        Reserva.metodo_pago, func.sum(Reserva.precio_pagado)
    ).filter(
        Reserva.fecha_entrada >= hace_30,
        Reserva.estado.in_(["Activa", "Finalizada"]),
    ).group_by(Reserva.metodo_pago).all()
    chart_metodos_labels = [m[0] or "Otro" for m in metodos_raw]
    chart_metodos_valores = [round(float(m[1] or 0), 2) for m in metodos_raw]

    return render_template(
        "index.html",
        habitaciones=habitaciones,
        ocupacion=ocupacion,
        salen_hoy=salen_hoy,
        disponibles=disponibles,
        ocupadas=ocupadas,
        sucias=sucias,
        proximas=proximas,
        chart_dias=chart_dias,
        chart_ingresos=chart_ingresos,
        chart_metodos_labels=chart_metodos_labels,
        chart_metodos_valores=chart_metodos_valores,
        pisos=["2do", "3ro", "4to", "5to", "6to", "7mo"],
        tipos=["S", "M", "Q", "J", "C", "T", "Q+M", "Q+S", "M+S", "S+S", "SALA"],
        usuario=session.get("usuario_nombre"),
        rol=session.get("usuario_rol"),
        filtro_piso=filtro_piso,
        filtro_tipo=filtro_tipo,
        rol_usuario=rol_usuario,
    )


# ==============================================================================
# CHECK-IN / RESERVAS
# ==============================================================================

@app.route("/checkin", methods=["GET", "POST"])
@login_required
def checkin():
    today_str = datetime.now().strftime("%Y-%m-%d")
    today_date = datetime.now().date()
    hab_id_seleccionada = request.args.get("hab", type=int)

    if request.method == "POST":
        try:
            habitacion = Habitacion.query.get(request.form["habitacion_id"])
            fecha_entrada = datetime.strptime(request.form["fecha_entrada"], "%Y-%m-%d")
            fecha_salida = datetime.strptime(request.form["fecha_salida"], "%Y-%m-%d")

            if fecha_salida <= fecha_entrada:
                flash("❌ La fecha de salida debe ser posterior", "danger")
                return redirect(url_for("checkin"))

            huesped = Huesped.query.filter_by(dni=request.form["dni"]).first()
            if not huesped:
                huesped = Huesped(
                    nombre=request.form["nombre"],
                    apellido=request.form.get("apellido", ""),
                    dni=request.form["dni"],
                    celular=request.form.get("celular", ""),
                    email=request.form.get("email", ""),
                    nacionalidad=request.form.get("nacionalidad", "Perú"),
                )
                db.session.add(huesped)
                db.session.commit()

            toggle_mixto = request.form.get("toggleMixto")
            pago_1_raw = request.form.get("pago_1")
            pago_2_raw = request.form.get("pago_2")
            es_mixto = (toggle_mixto == "on") or safe_float(pago_1_raw) > 0 or safe_float(pago_2_raw) > 0

            if es_mixto:
                monto1 = safe_float(pago_1_raw)
                monto2 = safe_float(pago_2_raw)
                metodo1 = request.form.get("metodo_1", "Efectivo")
                metodo2 = request.form.get("metodo_2", "Efectivo")
                total_pagado = monto1 + monto2
                metodo_final = f"Mixto ({metodo1} + {metodo2})"
                obs_pago = _construir_obs_pago(metodo_final, monto1, metodo1, monto2, metodo2)
                if metodo1 == "Crédito" or metodo2 == "Crédito":
                    empresa = request.form.get("empresa_credito_mixto", "").strip()
                    if not empresa:
                        flash("⚠️ Ingresa datos de empresa para crédito", "warning")
                        return redirect(url_for("checkin"))
                    obs_pago += f" | [CRÉDITO] {empresa}"
            else:
                total_pagado = safe_float(request.form.get("pago"))
                metodo_final = request.form.get("metodo_pago", "Efectivo")
                if metodo_final == "Crédito":
                    empresa = request.form.get("empresa_credito", "").strip()
                    if not empresa:
                        flash("⚠️ Ingresa datos de empresa para crédito", "warning")
                        return redirect(url_for("checkin"))
                    obs_pago = f"[CRÉDITO] {empresa}"
                else:
                    obs_pago = ""

            obs_usuario = request.form.get("observaciones", "").strip()
            observaciones_finales = (
                f"{obs_pago} | {obs_usuario}" if obs_pago and obs_usuario
                else (obs_pago or obs_usuario)
            )

            dias = max(1, (fecha_salida - fecha_entrada).days)
            descuento = safe_float(request.form.get("descuento"))
            cargo_ig = safe_float(request.form.get("cargo_ig"))
            precio_total = (habitacion.precio_base * dias) - descuento + cargo_ig

            tipo_reserva = request.form.get("tipo_reserva", "checkin")
            es_prereserva = tipo_reserva == "prereserva"
            estado = "Reservada" if es_prereserva else "Activa"

            reserva = Reserva(
                habitacion_id=habitacion.id,
                huesped_id=huesped.id,
                fecha_entrada=fecha_entrada,
                fecha_salida=fecha_salida,
                precio_total=precio_total,
                precio_pagado=total_pagado,
                metodo_pago=metodo_final if not es_prereserva else (metodo_final if total_pagado > 0 else "Pendiente"),
                observaciones=observaciones_finales,
                descuento=descuento,
                cargo_ig=cargo_ig,
                estado=estado,
                registrado_por=session.get("usuario_nombre"),
            )
            db.session.add(reserva)
            if not es_prereserva:
                habitacion.estado_ocupacion = "Ocupada"
                if fecha_entrada.date() == today_date:
                    habitacion.estado_limpieza = "Sucia"
            db.session.commit()

            if es_prereserva:
                flash(f"✅ Pre-reserva registrada para el {fecha_entrada.strftime('%d/%m/%Y')}. Hab. {habitacion.numero} — {huesped.nombre} {huesped.apellido}", "success")
            else:
                flash(f"✅ Check-in exitoso. Total: S/ {precio_total:.2f} | Pago: {metodo_final}", "success")
            return redirect(url_for("index"))
        except Exception as e:
            db.session.rollback()
            flash(f"❌ Error en check-in: {str(e)}", "danger")
            return redirect(url_for("checkin"))

    habitaciones = Habitacion.query.order_by(Habitacion.piso, Habitacion.numero).all()
    reservas_activas = Reserva.query.filter_by(estado="Activa").all()
    return render_template(
        "checkin.html",
        habitaciones=habitaciones,
        hoy=today_str,
        reservas_activas=reservas_activas,
        hab_id_seleccionada=hab_id_seleccionada,
    )


# ==============================================================================
# CHECK-OUT
# ==============================================================================

@app.route("/checkout/<int:reserva_id>", methods=["GET", "POST"])
@login_required
def checkout(reserva_id):
    reserva = Reserva.query.get_or_404(reserva_id)
    hoy_str = datetime.now().strftime("%Y-%m-%d")

    def _total_extras(r):
        extras = sum(c.cantidad * c.precio_unitario for c in r.cargos_extras)
        extras += sum(o.total for o in r.ordenes_servicio if o.cliente_tipo == "Huésped")
        return extras

    if request.method == "POST":
        fecha_real_str = request.form.get("fecha_real_salida")
        fecha_real = datetime.strptime(fecha_real_str, "%Y-%m-%d") if fecha_real_str else datetime.now()

        dias_reales = max(1, (fecha_real - reserva.fecha_entrada).days)
        precio_habitacion = reserva.habitacion.precio_base * dias_reales
        precio_final = precio_habitacion + _total_extras(reserva) - (reserva.descuento or 0.0) + (reserva.cargo_ig or 0.0)

        diferencia = reserva.precio_pagado - precio_final
        pago_adicional = safe_float(request.form.get("pago_adicional", "0"))
        reserva.precio_pagado += pago_adicional

        metodo_pago_saldo = request.form.get("metodo_pago_saldo", "Efectivo")
        if metodo_pago_saldo == "Crédito":
            empresa = request.form.get("empresa_credito_checkout", "").strip()
            if not empresa:
                flash("⚠️ Si seleccionas Crédito, ingresa los datos de la empresa", "warning")
                return redirect(url_for("checkout", reserva_id=reserva_id))
            if "[CRÉDITO]" not in (reserva.observaciones or ""):
                reserva.observaciones = f"{reserva.observaciones or ''} [CRÉDITO] {empresa}".strip()

        reserva.metodo_pago = metodo_pago_saldo
        reserva.fecha_salida = fecha_real
        reserva.precio_total = precio_final
        reserva.estado = "Finalizada"
        reserva.habitacion.estado_ocupacion = "Disponible"
        reserva.habitacion.estado_limpieza = "Sucia"
        db.session.commit()

        if diferencia > 0.5:
            flash(f"✅ Check-out realizado. ⚠️ FALTA DEVOLVER S/ {diferencia:.2f} al huésped.", "warning")
        elif diferencia < -0.5:
            flash(f"⚠️ Check-out realizado. El huésped aún debe S/ {abs(diferencia):.2f}.", "danger")
        else:
            flash("✅ Check-out realizado. Cuenta saldada perfectamente.", "success")
        return redirect(url_for("index"))

    return render_template(
        "checkout.html",
        reserva=reserva,
        hoy=hoy_str,
        total_extras=_total_extras(reserva),
        descuento=reserva.descuento or 0.0,
        cargo_ig=reserva.cargo_ig or 0.0,
    )


# ==============================================================================
# LIMPIEZA
# ==============================================================================

@app.route("/limpieza/<int:habitacion_id>/<estado>")
@login_required
def limpieza(habitacion_id, estado):
    if estado not in ESTADOS_LIMPIEZA_VALIDOS:
        flash("❌ Estado de limpieza no válido", "danger")
        return redirect(url_for("index"))
    habitacion = Habitacion.query.get_or_404(habitacion_id)
    habitacion.estado_limpieza = estado
    db.session.add(HistorialLimpieza(
        habitacion_id=habitacion_id,
        estado_nuevo=estado,
        registrado_por=session.get("usuario_nombre"),
    ))
    db.session.commit()
    flash(f"✅ Estado actualizado a: {estado}", "success")
    return redirect(url_for("index"))


# ==============================================================================
# HISTORIAL Y BÚSQUEDA
# ==============================================================================

@app.route("/historial")
@login_required
def historial():
    fecha_inicio = request.args.get("fecha_inicio")
    fecha_fin = request.args.get("fecha_fin")
    estado = request.args.get("estado")
    busqueda = request.args.get("busqueda")
    habitacion_filtro = request.args.get("habitacion")

    query = Reserva.query
    if fecha_inicio:
        query = query.filter(Reserva.fecha_entrada >= datetime.strptime(fecha_inicio, "%Y-%m-%d"))
    if fecha_fin:
        query = query.filter(Reserva.fecha_entrada <= datetime.strptime(fecha_fin, "%Y-%m-%d"))
    if estado:
        if estado == "Crédito":
            query = query.filter(Reserva.metodo_pago == "Crédito")
        else:
            query = query.filter(Reserva.estado == estado)
    if habitacion_filtro:
        query = query.join(Habitacion).filter(Habitacion.numero.contains(habitacion_filtro))
    if busqueda:
        query = query.join(Huesped).filter(
            or_(Huesped.nombre.contains(busqueda), Huesped.apellido.contains(busqueda), Huesped.dni.contains(busqueda))
        )
    reservas = query.order_by(Reserva.fecha_entrada.desc()).all()
    return render_template("historial.html", reservas=reservas)


@app.route("/buscar")
@login_required
def buscar():
    query = request.args.get("q", "")
    resultados = []
    if query:
        for h in Huesped.query.filter(
            (Huesped.nombre.contains(query)) | (Huesped.dni.contains(query))
        ).all():
            resultados.extend(h.reservas)
    return render_template("buscar.html", resultados=resultados, query=query)


# ==============================================================================
# CALENDARIO
# ==============================================================================

@app.route("/calendario")
@login_required
def calendario():
    hoy = datetime.now()
    fin_periodo = hoy + timedelta(days=30)
    habitaciones = Habitacion.query.order_by(Habitacion.numero).all()
    dias = [(hoy + timedelta(days=i)).strftime("%d/%m") for i in range(30)]

    # Solo carga reservas activas que se solapan con el periodo visible
    reservas = Reserva.query.filter(
        Reserva.estado == "Activa",
        Reserva.fecha_entrada <= fin_periodo,
        or_(Reserva.fecha_salida >= hoy, Reserva.fecha_salida.is_(None)),
    ).all()

    # Indexa por número de habitación para O(1) en el bucle
    reservas_por_hab = {}
    for r in reservas:
        reservas_por_hab.setdefault(r.habitacion.numero, []).append(r)

    ocupacion = {}
    for hab in habitaciones:
        ocupacion[hab.numero] = []
        hab_reservas = reservas_por_hab.get(hab.numero, [])
        for i in range(30):
            fecha = hoy + timedelta(days=i)
            ocupada = any(
                r.fecha_entrada.date() <= fecha.date()
                and (not r.fecha_salida or r.fecha_salida.date() >= fecha.date())
                for r in hab_reservas
            )
            if ocupada:
                ocupacion[hab.numero].append("ocupado")
            elif hab.estado_limpieza == "Sucia":
                ocupacion[hab.numero].append("sucia")
            else:
                ocupacion[hab.numero].append("disponible")

    return render_template("calendario.html", habitaciones=habitaciones, dias=dias, ocupacion=ocupacion)


# ==============================================================================
# PANEL DE ADMINISTRACIÓN
# ==============================================================================

@app.route("/admin")
@login_required
@rol_requerido("Supervisor", "Administrador")
def admin():
    # Supervisor no aparece en la lista de gestión
    usuarios = Usuario.query.filter(Usuario.rol != "Supervisor").all()
    return render_template(
        "admin.html",
        habitaciones=Habitacion.query.order_by(Habitacion.numero).all(),
        usuarios=usuarios,
    )


@app.route("/crear_usuario", methods=["GET", "POST"])
@login_required
@rol_requerido("Supervisor")
def crear_usuario():
    if request.method == "POST":
        if Usuario.query.filter_by(username=request.form["username"]).first():
            flash("⚠️ Este usuario ya existe", "warning")
            return redirect(url_for("admin"))
        db.session.add(Usuario(
            username=request.form["username"],
            email=request.form["email"],
            password=request.form["password"],
            nombre_completo=request.form["nombre_completo"],
            rol=request.form["rol"],
        ))
        db.session.commit()
        flash("✅ Usuario creado exitosamente", "success")
    return redirect(url_for("admin"))


@app.route("/eliminar_usuario/<int:user_id>", methods=["GET", "POST"])
@login_required
@rol_requerido("Supervisor")
def eliminar_usuario(user_id):
    if user_id == session["user_id"]:
        flash("⚠️ No puedes eliminarte a ti mismo", "warning")
        return redirect(url_for("admin"))
    db.session.delete(Usuario.query.get_or_404(user_id))
    db.session.commit()
    flash("✅ Usuario eliminado correctamente", "success")
    return redirect(url_for("admin"))


@app.route("/actualizar_precio/<int:hab_id>", methods=["GET", "POST"])
@login_required
@rol_requerido("Supervisor", "Administrador")
def actualizar_precio(hab_id):
    if request.method == "POST":
        habitacion = Habitacion.query.get_or_404(hab_id)
        habitacion.precio_base = float(request.form["precio_nuevo"])
        db.session.commit()
        flash(f'✅ Precio actualizado a S/ {request.form["precio_nuevo"]}', "success")
    return redirect(url_for("admin"))


@app.route("/actualizar_tipo/<int:hab_id>", methods=["POST"])
@login_required
@rol_requerido("Supervisor", "Administrador")
def actualizar_tipo(hab_id):
    habitacion = Habitacion.query.get_or_404(hab_id)
    habitacion.tipo = request.form["nuevo_tipo"]
    db.session.commit()
    flash(f'✅ Tipo actualizado a: {request.form["nuevo_tipo"]}', "success")
    return redirect(url_for("admin"))


# ==============================================================================
# EXPORTAR REPORTES A EXCEL
# ==============================================================================

def _estilo_encabezado(cell, color="4472C4"):
    cell.font = Font(bold=True, color="FFFFFF")
    cell.fill = PatternFill(start_color=color, end_color=color, fill_type="solid")


def _generar_excel_reservas(reservas, titulo, nombre_archivo):
    wb = Workbook()
    ws = wb.active
    ws.title = titulo
    headers = ["ID", "Habitación", "Huésped", "Entrada", "Salida", "Total S/", "Pagado S/", "Método", "Estado"]
    for col, h in enumerate(headers, 1):
        ws.cell(row=1, column=col, value=h).font = Font(bold=True)
    for row, r in enumerate(reservas, 2):
        ws.cell(row=row, column=1, value=r.id)
        ws.cell(row=row, column=2, value=r.habitacion.numero)
        ws.cell(row=row, column=3, value=f"{r.huesped.nombre} {r.huesped.apellido}")
        ws.cell(row=row, column=4, value=r.fecha_entrada.strftime("%d/%m %H:%M"))
        ws.cell(row=row, column=5, value=r.fecha_salida.strftime("%d/%m %H:%M") if r.fecha_salida else "-")
        ws.cell(row=row, column=6, value=f"S/ {r.precio_total:.2f}")
        ws.cell(row=row, column=7, value=f"S/ {r.precio_pagado:.2f}")
        ws.cell(row=row, column=8, value=r.metodo_pago)
        ws.cell(row=row, column=9, value=r.estado)
    for col in range(1, 10):
        ws.column_dimensions[get_column_letter(col)].width = 15
    path = os.path.join("reportes", f'{nombre_archivo}_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx')
    os.makedirs("reportes", exist_ok=True)
    wb.save(path)
    return path


@app.route("/export/reportes-excel")
@login_required
@rol_requerido("Supervisor", "Administrador")
def export_reportes_excel():
    fecha_inicio = request.args.get("fecha_inicio")
    fecha_fin = request.args.get("fecha_fin")
    f_ini = datetime.strptime(fecha_inicio, "%Y-%m-%d") if fecha_inicio else datetime.now()
    f_fin = datetime.strptime(fecha_fin, "%Y-%m-%d") if fecha_fin else datetime.now()

    resumen_metodos = (
        db.session.query(
            Reserva.metodo_pago,
            func.count(Reserva.id),
            func.sum(Reserva.precio_pagado),
            func.sum(Reserva.precio_total),
        )
        .filter(Reserva.estado == "Finalizada", Reserva.fecha_salida.between(f_ini, f_fin))
        .group_by(Reserva.metodo_pago).all()
    )

    detalle_checkouts = (
        db.session.query(
            Reserva.id, Reserva.fecha_salida, Habitacion.numero.label("habitacion"),
            Huesped.nombre, Huesped.apellido, Reserva.precio_total, Reserva.precio_pagado,
            (Reserva.precio_total - Reserva.precio_pagado).label("pendiente"),
            Reserva.metodo_pago, Reserva.observaciones,
        )
        .join(Habitacion).join(Huesped)
        .filter(Reserva.estado == "Finalizada", Reserva.fecha_salida.between(f_ini, f_fin))
        .order_by(Reserva.fecha_salida.desc()).all()
    )

    consumo_bar = (
        db.session.query(
            Producto.nombre, Producto.categoria,
            func.sum(CargoExtra.cantidad),
            func.sum(CargoExtra.cantidad * CargoExtra.precio_unitario),
        )
        .join(CargoExtra, CargoExtra.producto_id == Producto.id)
        .join(Reserva, Reserva.id == CargoExtra.reserva_id)
        .filter(Reserva.estado == "Finalizada", Reserva.fecha_salida.between(f_ini, f_fin))
        .group_by(Producto.nombre, Producto.categoria).all()
    )

    deudas = (
        db.session.query(
            Habitacion.numero, Huesped.nombre, Huesped.apellido,
            (Reserva.precio_total - Reserva.precio_pagado),
            Reserva.fecha_salida, Reserva.metodo_pago, Reserva.observaciones,
        )
        .join(Habitacion).join(Huesped)
        .filter(
            Reserva.estado == "Finalizada",
            Reserva.precio_total > Reserva.precio_pagado,
            Reserva.fecha_salida.between(f_ini, f_fin),
        ).all()
    )

    ventas_bar_excel = (
        db.session.query(
            VentaBar.fecha, Producto.nombre, VentaBar.cantidad,
            VentaBar.precio_unitario, VentaBar.total, VentaBar.metodo_pago,
        )
        .join(Producto, VentaBar.producto_id == Producto.id)
        .filter(VentaBar.fecha >= f_ini, VentaBar.fecha <= f_fin).all()
    )

    wb = Workbook()
    wb.remove(wb.active)

    # Hoja RESUMEN
    ws_resumen = wb.create_sheet("RESUMEN")
    ws_resumen["A1"] = "REPORTE DE CAJA - HOTEL ADAMS"
    ws_resumen["A1"].font = Font(bold=True, size=14)
    ws_resumen.merge_cells("A1:D1")
    ws_resumen["A3"] = "Periodo:"
    ws_resumen["B3"] = f"{f_ini.strftime('%d/%m/%Y')} al {f_fin.strftime('%d/%m/%Y')}"
    ws_resumen["A4"] = "Generado:"
    ws_resumen["B4"] = datetime.now().strftime("%d/%m/%Y %H:%M")
    total_facturado = sum(r[3] or 0 for r in resumen_metodos)
    total_pagado = sum(r[2] or 0 for r in resumen_metodos)
    ws_resumen["A6"] = "TOTAL FACTURADO"
    ws_resumen["B6"] = total_facturado
    ws_resumen["B6"].number_format = '"S/ "#,##0.00'
    ws_resumen["B6"].font = Font(bold=True, size=12, color="0066CC")
    ws_resumen["A7"] = "TOTAL COBRADO"
    ws_resumen["B7"] = total_pagado
    ws_resumen["B7"].number_format = '"S/ "#,##0.00'
    ws_resumen["B7"].font = Font(bold=True, size=12, color="009900")
    ws_resumen["A8"] = "PENDIENTE DE COBRO"
    ws_resumen["B8"] = total_facturado - total_pagado
    ws_resumen["B8"].number_format = '"S/ "#,##0.00'
    ws_resumen["B8"].font = Font(bold=True, size=12, color="CC0000")
    ws_resumen["A10"] = "DESGLOSE POR MÉTODO DE PAGO"
    ws_resumen["A10"].font = Font(bold=True)
    for c, h in enumerate(["Método", "Transacciones", "Cobrado", "Facturado"], 1):
        _estilo_encabezado(ws_resumen.cell(row=11, column=c, value=h))
    for r_idx, (metodo, cant, cobrado, facturado) in enumerate(resumen_metodos, 12):
        ws_resumen.cell(row=r_idx, column=1, value=metodo or "No especificado")
        ws_resumen.cell(row=r_idx, column=2, value=cant or 0)
        ws_resumen.cell(row=r_idx, column=3, value=cobrado or 0).number_format = '"S/ "#,##0.00'
        ws_resumen.cell(row=r_idx, column=4, value=facturado or 0).number_format = '"S/ "#,##0.00'
    fila_total = len(resumen_metodos) + 13
    ws_resumen.cell(row=fila_total, column=1, value="TOTAL").font = Font(bold=True)
    ws_resumen.cell(row=fila_total, column=3, value=f"=SUM(C12:C{fila_total-1})").number_format = '"S/ "#,##0.00'
    ws_resumen.cell(row=fila_total, column=4, value=f"=SUM(D12:D{fila_total-1})").number_format = '"S/ "#,##0.00'
    for col in "ABCD":
        ws_resumen.column_dimensions[col].width = 18

    # Hoja Check-outs
    ws_detalle = wb.create_sheet("Check-outs")
    for c, h in enumerate(["Fecha", "Habitación", "Huésped", "Total", "Cobrado", "Pendiente", "Método", "Empresa Crédito"], 1):
        _estilo_encabezado(ws_detalle.cell(row=1, column=c, value=h))
    for r_idx, (rid, fecha, hab, nom, ape, total, cobrado, pendiente, metodo, observaciones) in enumerate(detalle_checkouts, 2):
        ws_detalle.cell(row=r_idx, column=1, value=fecha.strftime("%d/%m/%Y"))
        ws_detalle.cell(row=r_idx, column=2, value=hab)
        ws_detalle.cell(row=r_idx, column=3, value=f"{nom} {ape}")
        ws_detalle.cell(row=r_idx, column=4, value=total).number_format = '"S/ "#,##0.00'
        ws_detalle.cell(row=r_idx, column=5, value=cobrado).number_format = '"S/ "#,##0.00'
        ws_detalle.cell(row=r_idx, column=6, value=pendiente).number_format = '"S/ "#,##0.00'
        ws_detalle.cell(row=r_idx, column=7, value=metodo)
        ws_detalle.cell(row=r_idx, column=8, value=_empresa_de_credito(observaciones))
    last_row = len(detalle_checkouts) + 2
    ws_detalle.cell(row=last_row, column=1, value="TOTALES").font = Font(bold=True)
    ws_detalle.cell(row=last_row, column=4, value=f"=SUM(D2:D{last_row-1})").number_format = '"S/ "#,##0.00'
    ws_detalle.cell(row=last_row, column=5, value=f"=SUM(E2:E{last_row-1})").number_format = '"S/ "#,##0.00'
    ws_detalle.cell(row=last_row, column=6, value=f"=SUM(F2:F{last_row-1})").number_format = '"S/ "#,##0.00'
    for col in range(1, 9):
        ws_detalle.column_dimensions[get_column_letter(col)].width = 18

    # Hoja Mini-bar
    ws_bar = wb.create_sheet("Mini-bar")
    for c, h in enumerate(["Producto", "Categoría", "Unidades Vendidas", "Recaudación"], 1):
        _estilo_encabezado(ws_bar.cell(row=1, column=c, value=h))
    for r_idx, (prod, cat, cant, rec) in enumerate(consumo_bar, 2):
        ws_bar.cell(row=r_idx, column=1, value=prod)
        ws_bar.cell(row=r_idx, column=2, value=cat or "-")
        ws_bar.cell(row=r_idx, column=3, value=cant or 0)
        ws_bar.cell(row=r_idx, column=4, value=rec or 0).number_format = '"S/ "#,##0.00'
    last_bar = len(consumo_bar) + 2
    ws_bar.cell(row=last_bar, column=3, value=f"=SUM(C2:C{last_bar-1})")
    ws_bar.cell(row=last_bar, column=4, value=f"=SUM(D2:D{last_bar-1})").number_format = '"S/ "#,##0.00'
    for col in range(1, 5):
        ws_bar.column_dimensions[get_column_letter(col)].width = 20

    # Hoja Deudas
    if deudas:
        ws_deudas = wb.create_sheet("Deudas")
        for c, h in enumerate(["Habitación", "Huésped", "Monto Pendiente", "Fecha Salida", "Método", "Empresa Crédito"], 1):
            _estilo_encabezado(ws_deudas.cell(row=1, column=c, value=h), color="CC0000")
        for r_idx, (hab, nom, ape, monto, fecha, metodo, observaciones) in enumerate(deudas, 2):
            ws_deudas.cell(row=r_idx, column=1, value=hab)
            ws_deudas.cell(row=r_idx, column=2, value=f"{nom} {ape}")
            cell_monto = ws_deudas.cell(row=r_idx, column=3, value=monto)
            cell_monto.number_format = '"S/ "#,##0.00'
            cell_monto.font = Font(color="CC0000", bold=True)
            ws_deudas.cell(row=r_idx, column=4, value=fecha.strftime("%d/%m/%Y"))
            ws_deudas.cell(row=r_idx, column=5, value=metodo)
            ws_deudas.cell(row=r_idx, column=6, value=_empresa_de_credito(observaciones))
        for col in range(1, 7):
            ws_deudas.column_dimensions[get_column_letter(col)].width = 20

    # Hoja Ventas Bar
    ws_ventas_bar = wb.create_sheet("Ventas Bar")
    for col, titulo in enumerate(["Fecha", "Producto", "Cantidad", "P.Unit.", "Total", "Método"], 1):
        ws_ventas_bar.cell(row=1, column=col, value=titulo).font = Font(bold=True)
    for fila, v in enumerate(ventas_bar_excel, 2):
        ws_ventas_bar.cell(row=fila, column=1, value=v.fecha.strftime("%d/%m/%Y %H:%M"))
        ws_ventas_bar.cell(row=fila, column=2, value=v.nombre)
        ws_ventas_bar.cell(row=fila, column=3, value=v.cantidad)
        ws_ventas_bar.cell(row=fila, column=4, value=v.precio_unitario).number_format = '"S/ "#,##0.00'
        ws_ventas_bar.cell(row=fila, column=5, value=v.total).number_format = '"S/ "#,##0.00'
        ws_ventas_bar.cell(row=fila, column=6, value=v.metodo_pago)

    # Hoja Servicios Adicionales
    ws_serv = wb.create_sheet("Servicios Adic.")
    for c, h in enumerate(["Fecha", "Tipo", "Cliente/Hab", "Categoría", "Servicio", "Cant.", "P.Unit.", "Subtotal", "Método", "Estado"], 1):
        _estilo_encabezado(ws_serv.cell(row=1, column=c, value=h), color="17A2B8")
    servicios_excel_data = (
        db.session.query(
            OrdenServicio.fecha_solicitud, OrdenServicio.cliente_tipo, OrdenServicio.nombre_externo,
            Reserva.habitacion_id, Servicio.categoria, Servicio.nombre.label("servicio_nombre"),
            DetalleOrdenServicio.cantidad, DetalleOrdenServicio.precio_unitario, DetalleOrdenServicio.subtotal,
            OrdenServicio.metodo_pago, OrdenServicio.estado,
        )
        .join(DetalleOrdenServicio, DetalleOrdenServicio.orden_id == OrdenServicio.id)
        .join(Servicio, Servicio.id == DetalleOrdenServicio.servicio_id)
        .outerjoin(Reserva, Reserva.id == OrdenServicio.reserva_id)
        .filter(OrdenServicio.fecha_solicitud.between(f_ini, f_fin)).all()
    )
    for r_idx, (fec, tipo, nom_ext, hab_id, cat, serv_nom, cant, pu, sub, met, est) in enumerate(servicios_excel_data, 2):
        hab_label = nom_ext if tipo == "Externo" else (
            f"Hab. {Habitacion.query.get(hab_id).numero}" if hab_id else "-"
        )
        ws_serv.cell(row=r_idx, column=1, value=fec.strftime("%d/%m/%Y %H:%M"))
        ws_serv.cell(row=r_idx, column=2, value=tipo)
        ws_serv.cell(row=r_idx, column=3, value=hab_label)
        ws_serv.cell(row=r_idx, column=4, value=cat)
        ws_serv.cell(row=r_idx, column=5, value=serv_nom)
        ws_serv.cell(row=r_idx, column=6, value=cant)
        ws_serv.cell(row=r_idx, column=7, value=pu).number_format = '"S/ "#,##0.00'
        ws_serv.cell(row=r_idx, column=8, value=sub).number_format = '"S/ "#,##0.00'
        ws_serv.cell(row=r_idx, column=9, value=met or "Pendiente")
        ws_serv.cell(row=r_idx, column=10, value=est)
    last_serv = len(servicios_excel_data) + 2
    ws_serv.cell(row=last_serv, column=7, value="TOTAL:").font = Font(bold=True)
    ws_serv.cell(row=last_serv, column=8, value=f"=SUM(H2:H{last_serv-1})").number_format = '"S/ "#,##0.00'
    ws_serv.cell(row=last_serv, column=8).font = Font(bold=True, color="009900")
    for col in range(1, 11):
        ws_serv.column_dimensions[get_column_letter(col)].width = 14

    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return send_file(
        output,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        as_attachment=True,
        download_name=f"Reporte_Caja_{datetime.now().strftime('%Y%m%d')}.xlsx",
    )


@app.route("/export/reservas")
@login_required
def export_reservas_excel():
    path = _generar_excel_reservas(
        Reserva.query.order_by(Reserva.fecha_entrada.desc()).all(),
        "Reservas - Hotel Adams",
        "Reservas",
    )
    flash(f"✅ Reporte generado: {os.path.basename(path)}", "success")
    return redirect(url_for("historial"))


@app.route("/export/huespedes")
@login_required
def export_huespedes_excel():
    wb = Workbook()
    ws = wb.active
    ws.title = "Huéspedes - Hotel Adams"
    for col, h in enumerate(["ID", "Nombre", "Apellido", "DNI", "Celular", "Email", "Nacionalidad"], 1):
        ws.cell(row=1, column=col, value=h).font = Font(bold=True)
    for row, h in enumerate(Huesped.query.all(), 2):
        for col, val in enumerate([h.id, h.nombre, h.apellido, h.dni, h.celular or "-", h.email or "-", h.nacionalidad], 1):
            ws.cell(row=row, column=col, value=val)
    path = os.path.join("reportes", f'Huespedes_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx')
    os.makedirs("reportes", exist_ok=True)
    wb.save(path)
    flash(f"✅ Reporte generado: {os.path.basename(path)}", "success")
    return redirect(url_for("buscar"))


@app.route("/export/ingresos", methods=["GET", "POST"])
@login_required
def export_ingresos_excel():
    fecha_inicio, fecha_fin = None, None
    if request.form.get("fecha_inicio"):
        try:
            fecha_inicio = datetime.strptime(request.form["fecha_inicio"], "%Y-%m-%d").date()
        except ValueError:
            pass
    if request.form.get("fecha_fin"):
        try:
            fecha_fin = datetime.strptime(request.form["fecha_fin"], "%Y-%m-%d").date()
        except ValueError:
            pass

    query = Reserva.query.filter_by(estado="Finalizada")
    if fecha_inicio:
        query = query.filter(Reserva.fecha_entrada >= fecha_inicio)
    if fecha_fin:
        query = query.filter(Reserva.fecha_entrada <= fecha_fin)
    reservas = query.order_by(Reserva.fecha_entrada.desc()).all()

    wb = Workbook()
    ws = wb.active
    ws.title = "Ingresos - Hotel Adams"
    ws["A1"] = "--- REPORTE DE INGRESOS ---"
    ws["A2"] = f"Desde: {fecha_inicio or 'Todo'}"
    ws["A3"] = f"Hasta: {fecha_fin or 'Hoy'}"
    ws.merge_cells("A1:H1")
    ws["A1"].font = Font(bold=True)
    for col, h in enumerate(["Fecha", "Habitación", "Huésped", "Días", "Método", "Total", "Pagado", "Saldo"], 1):
        cell = ws.cell(row=5, column=col, value=h)
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center")

    total_general, total_pagado_sum = 0, 0
    row_tot = 8
    for row, r in enumerate(reservas, 6):
        dias = 1 if not r.fecha_salida else (r.fecha_salida - r.fecha_entrada).days + 1
        saldo = r.precio_total - r.precio_pagado
        for col, val in enumerate([
            r.fecha_entrada.strftime("%d/%m/%Y"), r.habitacion.numero,
            f"{r.huesped.nombre} {r.huesped.apellido}", dias, r.metodo_pago,
            f"S/ {r.precio_total:.2f}", f"S/ {r.precio_pagado:.2f}", f"S/ {saldo:.2f}",
        ], 1):
            ws.cell(row=row, column=col, value=val)
        total_general += r.precio_total
        total_pagado_sum += r.precio_pagado

    ws["J5"] = "--- TOTALES POR MÉTODO ---"
    ws.merge_cells("J5:L5")
    ws["J5"].font = Font(bold=True)
    ws["J7"], ws["K7"], ws["L7"] = "Método", "Total", "%"
    totales = {}
    for r in reservas:
        metodo = r.metodo_pago or "No especificado"
        totales[metodo] = totales.get(metodo, 0) + r.precio_pagado
    for row_tot, (metodo, monto) in enumerate(sorted(totales.items()), 8):
        pct = (monto / total_general * 100) if total_general > 0 else 0
        ws.cell(row=row_tot, column=10, value=metodo)
        ws.cell(row=row_tot, column=11, value=f"S/ {monto:.2f}")
        ws.cell(row=row_tot, column=12, value=f"{pct:.1f}%")
    ws.cell(row=row_tot + 2, column=12, value=f"S/ {total_pagado_sum:.2f}")
    ws.cell(row=row_tot + 4, column=12, value=f"S/ {total_general - total_pagado_sum:.2f}")

    for col in range(1, 9):
        max_len = max((len(str(cell.value)) for cell in ws[get_column_letter(col)] if cell.value), default=0)
        ws.column_dimensions[get_column_letter(col)].width = max_len + 2

    path = os.path.join("reportes", f'Finanzas_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx')
    os.makedirs("reportes", exist_ok=True)
    wb.save(path)
    flash(f"✅ Reporte financiero generado: {os.path.basename(path)}", "success")
    return redirect(url_for("index"))


# ==============================================================================
# FICHA DEL HUÉSPED Y PANEL LIMPIEZA
# ==============================================================================

@app.route("/ficha/<int:huesped_id>")
@login_required
def ficha_huesped(huesped_id):
    huesped = Huesped.query.get_or_404(huesped_id)
    reservas = Reserva.query.filter_by(huesped_id=huesped_id).order_by(Reserva.fecha_entrada.desc()).all()
    return render_template("ficha_huesped.html", huesped=huesped, reservas=reservas)


@app.route("/panel-limpieza")
@login_required
def panel_limpieza():
    sucias = Habitacion.query.filter_by(estado_limpieza="Sucia").order_by(Habitacion.piso, Habitacion.numero).all()
    limpias = Habitacion.query.filter_by(estado_limpieza="Limpia").order_by(Habitacion.piso, Habitacion.numero).all()
    return render_template("panel_limpieza.html", sucias=sucias, limpias=limpias)


# ==============================================================================
# INVENTARIO Y CARGO DE EXTRAS
# ==============================================================================

@app.route("/productos")
@login_required
@rol_requerido("Supervisor", "Administrador")
def productos():
    prods = Producto.query.order_by(Producto.nombre).all()
    return render_template("productos.html", productos=prods)


@app.route("/productos/crear", methods=["POST"])
@login_required
@rol_requerido("Supervisor", "Administrador")
def crear_producto():
    db.session.add(Producto(
        nombre=request.form["nombre"],
        precio=float(request.form["precio"]),
        stock=int(request.form["stock"]),
        categoria=request.form.get("categoria", "General"),
    ))
    db.session.commit()
    flash("✅ Producto agregado al inventario", "success")
    return redirect(url_for("productos"))


@app.route("/productos/editar/<int:prod_id>", methods=["POST"])
@login_required
@rol_requerido("Supervisor", "Administrador")
def editar_producto(prod_id):
    prod = Producto.query.get_or_404(prod_id)
    prod.nombre = request.form["nombre"]
    prod.precio = float(request.form["precio"])
    prod.stock = int(request.form["stock"])
    prod.categoria = request.form.get("categoria", "General")
    db.session.commit()
    flash("✅ Producto actualizado", "success")
    return redirect(url_for("productos"))


@app.route("/productos/eliminar/<int:prod_id>")
@login_required
@rol_requerido("Supervisor")
def eliminar_producto(prod_id):
    db.session.delete(Producto.query.get_or_404(prod_id))
    db.session.commit()
    flash("🗑️ Producto eliminado", "info")
    return redirect(url_for("productos"))


@app.route("/cargo-extra/<int:reserva_id>", methods=["GET", "POST"])
@login_required
def cargo_extra(reserva_id):
    reserva = Reserva.query.get_or_404(reserva_id)
    if reserva.estado != "Activa":
        flash("❌ No se pueden agregar extras a reservas finalizadas", "danger")
        return redirect(url_for("index"))
    if request.method == "POST":
        prod_id = int(request.form["producto_id"])
        cantidad = int(request.form["cantidad"])
        prod = Producto.query.get(prod_id)
        if not prod or prod.stock < cantidad:
            flash("❌ Stock insuficiente", "danger")
            return redirect(url_for("cargo_extra", reserva_id=reserva_id))
        db.session.add(CargoExtra(
            reserva_id=reserva_id, producto_id=prod_id,
            cantidad=cantidad, precio_unitario=prod.precio,
            registrado_por=session.get("usuario_nombre"),
        ))
        prod.stock -= cantidad
        db.session.commit()
        flash(f"✅ Se cargó {cantidad}x {prod.nombre} (+S/ {cantidad * prod.precio:.2f}) a la cuenta", "success")
        return redirect(url_for("checkout", reserva_id=reserva_id))
    prods_disponibles = Producto.query.filter(Producto.stock > 0).all()
    return render_template("cargo_extra.html", reserva=reserva, productos=prods_disponibles)


# ==============================================================================
# VENTAS DE BAR
# ==============================================================================

@app.route("/bar")
@login_required
def bar():
    productos = Producto.query.filter(Producto.stock > 0).order_by(Producto.categoria, Producto.nombre).all()
    ventas_hoy = VentaBar.query.filter(
        VentaBar.fecha >= datetime.now().replace(hour=0, minute=0, second=0)
    ).order_by(VentaBar.fecha.desc()).all()
    total_hoy = sum(v.total for v in ventas_hoy)
    return render_template(
        "bar.html", productos=productos, ventas_hoy=ventas_hoy,
        total_hoy=total_hoy, usuario=session.get("usuario_nombre"),
    )


@app.route("/bar/vender", methods=["POST"])
@login_required
def bar_vender():
    producto_id = int(request.form["producto_id"])
    cantidad = int(request.form["cantidad"])
    observaciones = request.form.get("observaciones", "")

    producto = Producto.query.get(producto_id)
    if not producto or producto.stock < cantidad:
        flash("❌ Stock insuficiente", "danger")
        return redirect(url_for("bar"))

    total_venta = producto.precio * cantidad
    es_mixto = request.form.get("bar_toggle_mixto") == "on"

    if es_mixto:
        m1 = request.form.get("bar_metodo_1", "Efectivo")
        m2 = request.form.get("bar_metodo_2", "Efectivo")
        p1 = safe_float(request.form.get("bar_pago_1"))
        p2 = safe_float(request.form.get("bar_pago_2"))
        metodo_pago = f"Mixto ({m1} + {m2})"
        obs_pago = f"[DIVIDIDO] S/ {p1:.2f} ({m1}) + S/ {p2:.2f} ({m2})"
    else:
        metodo_pago = request.form.get("metodo_pago", "Efectivo")
        obs_pago = ""

    obs_final = f"{obs_pago} | {observaciones}".strip(" |") if obs_pago and observaciones else (obs_pago or observaciones)

    producto.stock -= cantidad
    db.session.add(VentaBar(
        producto_id=producto_id, cantidad=cantidad,
        precio_unitario=producto.precio, total=total_venta,
        metodo_pago=metodo_pago, observaciones=obs_final,
        registrado_por=session.get("usuario_nombre"),
    ))
    db.session.commit()

    flash(f"✅ Venta registrada: {cantidad}x {producto.nombre} | S/ {total_venta:.2f} ({metodo_pago})", "success")
    return redirect(url_for("bar"))


@app.route("/bar/eliminar/<int:venta_id>")
@login_required
@rol_requerido("Supervisor")
def bar_eliminar(venta_id):
    venta = VentaBar.query.get_or_404(venta_id)
    db.session.delete(venta)
    db.session.commit()
    flash("🗑️ Venta eliminada", "info")
    return redirect(url_for("bar"))


# ==============================================================================
# REPORTES WEB
# ==============================================================================

@app.route("/reportes")
@login_required
@rol_requerido("Supervisor", "Administrador")
def reportes():
    fecha_inicio = request.args.get("fecha_inicio", datetime.now().strftime("%Y-%m-%d"))
    fecha_fin = request.args.get("fecha_fin", datetime.now().strftime("%Y-%m-%d"))
    solo_hoy = request.args.get("solo_hoy", "false") == "true"
    if solo_hoy:
        fecha_inicio = fecha_fin = datetime.now().strftime("%Y-%m-%d")
    try:
        f_ini = datetime.strptime(fecha_inicio, "%Y-%m-%d")
        f_fin = datetime.strptime(fecha_fin, "%Y-%m-%d")
    except ValueError:
        f_ini = f_fin = datetime.now()

    resumen_metodos = (
        db.session.query(
            Reserva.metodo_pago,
            func.count(Reserva.id).label("cantidad"),
            func.sum(Reserva.precio_pagado).label("total_pagado"),
            func.sum(Reserva.precio_total).label("total_facturado"),
        )
        .filter(Reserva.estado == "Finalizada", Reserva.fecha_salida.between(f_ini, f_fin))
        .group_by(Reserva.metodo_pago).all()
    )

    detalle_checkouts = (
        db.session.query(
            Reserva.id, Reserva.fecha_salida, Habitacion.numero.label("habitacion"),
            Huesped.nombre, Huesped.apellido, Reserva.precio_total, Reserva.precio_pagado,
            (Reserva.precio_total - Reserva.precio_pagado).label("pendiente"),
            Reserva.metodo_pago,
        )
        .join(Habitacion).join(Huesped)
        .filter(Reserva.estado == "Finalizada", Reserva.fecha_salida.between(f_ini, f_fin))
        .order_by(Reserva.fecha_salida.desc()).all()
    )

    consumo_bar = (
        db.session.query(
            Producto.nombre, Producto.categoria,
            func.sum(CargoExtra.cantidad).label("unidades"),
            func.sum(CargoExtra.cantidad * CargoExtra.precio_unitario).label("recaudacion"),
        )
        .join(CargoExtra, CargoExtra.producto_id == Producto.id)
        .join(Reserva, Reserva.id == CargoExtra.reserva_id)
        .filter(Reserva.estado == "Finalizada", Reserva.fecha_salida.between(f_ini, f_fin))
        .group_by(Producto.nombre, Producto.categoria)
        .order_by(func.sum(CargoExtra.cantidad * CargoExtra.precio_unitario).desc()).all()
    )

    deudas_pendientes = (
        db.session.query(
            Reserva.id, Habitacion.numero.label("habitacion"),
            Huesped.nombre, Huesped.apellido, Huesped.celular,
            (Reserva.precio_total - Reserva.precio_pagado).label("monto_pendiente"),
            Reserva.fecha_salida, Reserva.metodo_pago, Reserva.observaciones,
        )
        .join(Habitacion).join(Huesped)
        .filter(
            Reserva.estado == "Finalizada",
            Reserva.precio_total > Reserva.precio_pagado,
            Reserva.fecha_salida.between(f_ini, f_fin),
        )
        .order_by((Reserva.precio_total - Reserva.precio_pagado).desc()).all()
    )

    ventas_bar_periodo = VentaBar.query.filter(
        VentaBar.fecha >= f_ini, VentaBar.fecha <= f_fin
    ).order_by(VentaBar.fecha.desc()).all()

    servicios_periodo = OrdenServicio.query.filter(
        OrdenServicio.fecha_solicitud >= f_ini,
        OrdenServicio.fecha_solicitud <= f_fin,
    ).order_by(OrdenServicio.fecha_solicitud.desc()).all()

    total_facturado = sum(r.total_facturado or 0 for r in resumen_metodos)
    total_pagado = sum(r.total_pagado or 0 for r in resumen_metodos)

    return render_template(
        "reportes.html",
        fecha_inicio=fecha_inicio, fecha_fin=fecha_fin, solo_hoy=solo_hoy,
        resumen_metodos=resumen_metodos, detalle_checkouts=detalle_checkouts,
        consumo_bar=consumo_bar, deudas_pendientes=deudas_pendientes,
        total_facturado=total_facturado, total_pagado=total_pagado,
        total_pendiente=total_facturado - total_pagado,
        total_bar=sum(c.recaudacion or 0 for c in consumo_bar),
        ventas_bar_periodo=ventas_bar_periodo,
        total_ventas_bar=sum(v.total for v in ventas_bar_periodo),
        servicios_periodo=servicios_periodo,
        total_servicios=sum(s.total for s in servicios_periodo),
    )


# ==============================================================================
# SERVICIOS ADICIONALES
# ==============================================================================

@app.route("/servicios")
@login_required
def servicios():
    ordenes = OrdenServicio.query.order_by(OrdenServicio.fecha_solicitud.desc()).all()
    categorias = [c[0] for c in db.session.query(Servicio.categoria).filter_by(activo=True).distinct().all()]
    reservas_activas = Reserva.query.filter_by(estado="Activa").all()
    return render_template("servicios.html", ordenes=ordenes, categorias=categorias, reservas_activas=reservas_activas)


@app.route("/servicios/guardar", methods=["POST"])
@login_required
def servicios_guardar():
    tipo_cliente = request.form["tipo_cliente"]
    nombre_externo = request.form.get("nombre_externo", "")
    dni_externo = request.form.get("dni_externo", "")
    reserva_id = request.form.get("reserva_id") if tipo_cliente == "Huésped" else None

    total_orden = 0
    detalles_a_guardar = []
    for sid, cant in zip(request.form.getlist("servicio_id"), request.form.getlist("cantidad")):
        cantidad = int(cant)
        if cantidad > 0:
            serv = Servicio.query.get(int(sid))
            if serv:
                subtotal = serv.precio_base * cantidad
                total_orden += subtotal
                detalles_a_guardar.append({
                    "servicio_id": int(sid), "cantidad": cantidad,
                    "precio_unitario": serv.precio_base, "subtotal": subtotal,
                })

    if total_orden == 0:
        flash("⚠️ Agrega al menos un servicio con cantidad > 0", "warning")
        return redirect(url_for("servicios"))

    nueva_orden = OrdenServicio(
        cliente_tipo=tipo_cliente, reserva_id=reserva_id,
        nombre_externo=nombre_externo if tipo_cliente == "Externo" else None,
        dni_externo=dni_externo if tipo_cliente == "Externo" else None,
        estado="Pendiente", total=total_orden,
        observaciones=request.form.get("observaciones", ""),
        registrado_por=session.get("usuario_nombre"),
    )
    db.session.add(nueva_orden)
    db.session.flush()
    for item in detalles_a_guardar:
        db.session.add(DetalleOrdenServicio(orden_id=nueva_orden.id, **item))

    if tipo_cliente == "Huésped" and request.form.get("forma_pago") == "habitacion":
        reserva = Reserva.query.get(reserva_id)
        reserva.precio_total += total_orden
        reserva.observaciones = (reserva.observaciones or "") + f"\n📦 Servicios (S/ {total_orden:.2f})"
        flash(f"✅ Servicios guardados y cargados a Hab. {reserva.habitacion.numero}", "success")
    else:
        flash(f"✅ Orden registrada por S/ {total_orden:.2f}", "success")

    db.session.commit()
    return redirect(url_for("servicios"))


@app.route("/servicios/cambiar_estado/<int:id>/<estado>")
@login_required
def servicios_cambiar_estado(id, estado):
    orden = OrdenServicio.query.get_or_404(id)
    orden.estado = estado
    if estado in ("Cobrado", "Entregado"):
        orden.fecha_entrega_real = datetime.now()
    db.session.commit()
    flash(f"🔄 Estado actualizado a: {estado}", "info")
    return redirect(url_for("servicios"))


@app.route("/admin/servicios")
@login_required
@rol_requerido("Supervisor", "Administrador")
def admin_servicios():
    tipos = Servicio.query.order_by(Servicio.categoria, Servicio.nombre).all()
    return render_template("admin_servicios.html", tipos=tipos)


@app.route("/admin/servicios/guardar", methods=["POST"])
@login_required
@rol_requerido("Supervisor", "Administrador")
def admin_servicios_guardar():
    if "nuevo_nombre" in request.form:
        db.session.add(Servicio(
            nombre=request.form["nuevo_nombre"],
            precio_base=float(request.form["nuevo_precio"]),
            categoria=request.form.get("categoria", "Otros"),
        ))
    for sid, precio in zip(request.form.getlist("id"), request.form.getlist("precio")):
        serv = Servicio.query.get(int(sid))
        if serv:
            serv.precio_base = float(precio)
    db.session.commit()
    flash("✅ Precios actualizados", "success")
    return redirect(url_for("admin_servicios"))


@app.route("/api/servicios_por_categoria")
@login_required
def api_servicios():
    cat = request.args.get("cat")
    servicios = Servicio.query.filter_by(categoria=cat, activo=True).all()
    return [{"id": s.id, "nombre": s.nombre, "precio_base": s.precio_base} for s in servicios]


# ==============================================================================
# API DISPONIBILIDAD POR FECHAS
# ==============================================================================

@app.route("/api/disponibilidad")
@login_required
def api_disponibilidad():
    entrada_str = request.args.get("entrada")
    salida_str = request.args.get("salida")
    if not entrada_str or not salida_str:
        return {"ocupadas": []}
    try:
        entrada = datetime.strptime(entrada_str, "%Y-%m-%d")
        salida = datetime.strptime(salida_str, "%Y-%m-%d")
    except ValueError:
        return {"ocupadas": []}
    reservas = Reserva.query.filter(
        Reserva.estado.in_(["Activa", "Reservada"]),
        Reserva.fecha_entrada < salida,
        Reserva.fecha_salida > entrada,
    ).all()
    return {"ocupadas": [r.habitacion_id for r in reservas]}


# ==============================================================================
# CORRECCIÓN DE MÉTODO DE PAGO (solo Supervisor)
# ==============================================================================

@app.route("/reserva/corregir-pago/<int:reserva_id>", methods=["POST"])
@login_required
@rol_requerido("Supervisor")
def corregir_pago(reserva_id):
    reserva = Reserva.query.get_or_404(reserva_id)
    metodo_anterior = reserva.metodo_pago or "—"
    metodo_nuevo = request.form["metodo_pago"]
    motivo = request.form.get("motivo", "").strip()

    reserva.metodo_pago = metodo_nuevo
    nota = (
        f"\n[CORRECCIÓN {datetime.now().strftime('%d/%m/%Y %H:%M')}] "
        f"Pago cambiado de '{metodo_anterior}' a '{metodo_nuevo}' "
        f"por {session.get('usuario_nombre')}"
    )
    if motivo:
        nota += f" — Motivo: {motivo}"
    reserva.observaciones = (reserva.observaciones or "") + nota
    db.session.commit()
    flash(f"✅ Método de pago corregido: {metodo_anterior} → {metodo_nuevo}", "success")
    return redirect(url_for("historial"))


# ==============================================================================
# PRE-RESERVAS: CONFIRMAR LLEGADA / CANCELAR
# ==============================================================================

@app.route("/reserva/confirmar/<int:reserva_id>")
@login_required
def confirmar_llegada(reserva_id):
    reserva = Reserva.query.get_or_404(reserva_id)
    if reserva.estado != "Reservada":
        flash("⚠️ Esta reserva no está en estado pendiente", "warning")
        return redirect(url_for("historial"))
    reserva.estado = "Activa"
    reserva.fecha_entrada = datetime.now()
    reserva.habitacion.estado_ocupacion = "Ocupada"
    reserva.habitacion.estado_limpieza = "Sucia"
    db.session.commit()
    flash(f"✅ Llegada confirmada — Hab. {reserva.habitacion.numero} | {reserva.huesped.nombre} {reserva.huesped.apellido}", "success")
    return redirect(url_for("index"))


@app.route("/reserva/cancelar/<int:reserva_id>")
@login_required
def cancelar_reserva(reserva_id):
    reserva = Reserva.query.get_or_404(reserva_id)
    if reserva.estado not in ("Reservada", "Activa"):
        flash("⚠️ No se puede cancelar esta reserva", "warning")
        return redirect(url_for("historial"))
    if reserva.estado == "Activa":
        reserva.habitacion.estado_ocupacion = "Disponible"
        reserva.habitacion.estado_limpieza = "Sucia"
    reserva.estado = "Cancelada"
    db.session.commit()
    flash(f"🚫 Reserva cancelada — Hab. {reserva.habitacion.numero}", "info")
    return redirect(url_for("historial"))


# ==============================================================================
# CAJA DIARIA
# ==============================================================================

@app.route("/caja-diaria")
@login_required
@rol_requerido("Supervisor", "Administrador", "Recepcionista")
def caja_diaria():
    fecha_str = request.args.get("fecha", datetime.now().strftime("%Y-%m-%d"))
    try:
        fecha = datetime.strptime(fecha_str, "%Y-%m-%d")
    except ValueError:
        fecha = datetime.now()

    inicio = fecha.replace(hour=0, minute=0, second=0, microsecond=0)
    fin = fecha.replace(hour=23, minute=59, second=59)

    checkins = Reserva.query.filter(
        Reserva.fecha_entrada.between(inicio, fin),
        Reserva.estado.in_(["Activa", "Finalizada"]),
    ).all()

    checkouts = Reserva.query.filter(
        Reserva.fecha_salida.between(inicio, fin),
        Reserva.estado == "Finalizada",
    ).all()

    ventas_bar = VentaBar.query.filter(VentaBar.fecha.between(inicio, fin)).all()
    servicios = OrdenServicio.query.filter(
        OrdenServicio.fecha_solicitud.between(inicio, fin),
        OrdenServicio.estado.in_(["Cobrado", "Entregado"]),
    ).all()
    egresos_dia = Egreso.query.filter(Egreso.fecha.between(inicio, fin)).all()

    # Agrupar ingresos por método
    ingresos_metodo = {}
    for r in checkins:
        m = r.metodo_pago or "Otro"
        ingresos_metodo[m] = ingresos_metodo.get(m, 0) + r.precio_pagado
    for v in ventas_bar:
        m = v.metodo_pago or "Otro"
        ingresos_metodo[m] = ingresos_metodo.get(m, 0) + v.total
    for s in servicios:
        m = s.metodo_pago or "Otro"
        ingresos_metodo[m] = ingresos_metodo.get(m, 0) + s.total

    total_ingresos = sum(ingresos_metodo.values())
    total_egresos = sum(e.monto for e in egresos_dia)

    return render_template(
        "caja_diaria.html",
        fecha=fecha, fecha_str=fecha_str,
        checkins=checkins, checkouts=checkouts,
        ventas_bar=ventas_bar, servicios=servicios,
        egresos_dia=egresos_dia,
        ingresos_metodo=ingresos_metodo,
        total_ingresos=total_ingresos,
        total_egresos=total_egresos,
        balance=total_ingresos - total_egresos,
    )


# ==============================================================================
# EGRESOS / GASTOS
# ==============================================================================

CATEGORIAS_EGRESO = ["Sueldos", "Compras / Inventario", "Servicios (luz, agua)", "Mantenimiento", "Limpieza", "Otros"]

@app.route("/egresos")
@login_required
@rol_requerido("Supervisor", "Administrador")
def egresos():
    fecha_inicio = request.args.get("fecha_inicio")
    fecha_fin = request.args.get("fecha_fin")
    q = Egreso.query
    if fecha_inicio:
        q = q.filter(Egreso.fecha >= datetime.strptime(fecha_inicio, "%Y-%m-%d"))
    if fecha_fin:
        q = q.filter(Egreso.fecha <= datetime.strptime(fecha_fin, "%Y-%m-%d").replace(hour=23, minute=59))
    lista = q.order_by(Egreso.fecha.desc()).all()
    total = sum(e.monto for e in lista)
    productos = Producto.query.order_by(Producto.categoria, Producto.nombre).all()
    return render_template("egresos.html", egresos=lista, total=total,
                           categorias=CATEGORIAS_EGRESO,
                           productos=productos,
                           fecha_inicio=fecha_inicio or "", fecha_fin=fecha_fin or "")


@app.route("/egresos/crear", methods=["POST"])
@login_required
@rol_requerido("Supervisor", "Administrador")
def crear_egreso():
    categoria = request.form["categoria"]
    descripcion = request.form["descripcion"]
    monto = safe_float(request.form["monto"])

    # Si es compra de inventario y viene con producto, actualizar stock
    producto_id = request.form.get("producto_id")
    cantidad_comprada = int(request.form.get("cantidad_comprada") or 0)
    if categoria == "Compras / Inventario" and producto_id and cantidad_comprada > 0:
        prod = Producto.query.get(int(producto_id))
        if prod:
            prod.stock += cantidad_comprada
            descripcion = f"{descripcion} [+{cantidad_comprada} u. de '{prod.nombre}' → stock: {prod.stock}]"

    db.session.add(Egreso(
        categoria=categoria,
        descripcion=descripcion,
        monto=monto,
        registrado_por=session.get("usuario_nombre"),
    ))
    db.session.commit()
    flash("✅ Gasto registrado correctamente", "success")
    return redirect(url_for("egresos"))


@app.route("/egresos/eliminar/<int:egreso_id>")
@login_required
@rol_requerido("Supervisor")
def eliminar_egreso(egreso_id):
    db.session.delete(Egreso.query.get_or_404(egreso_id))
    db.session.commit()
    flash("🗑️ Gasto eliminado", "info")
    return redirect(url_for("egresos"))


# ==============================================================================
# CUENTAS POR EMPRESA (CRÉDITO EMPRESARIAL)
# ==============================================================================

@app.route("/cuentas-empresa")
@login_required
@rol_requerido("Supervisor", "Administrador")
def cuentas_empresa():
    reservas_credito = Reserva.query.filter(
        Reserva.metodo_pago.like("%Crédito%"),
        Reserva.estado.in_(["Activa", "Finalizada", "Reservada"]),
    ).order_by(Reserva.fecha_entrada.desc()).all()

    cuentas = {}
    for r in reservas_credito:
        empresa = _empresa_de_credito(r.observaciones) or "Sin nombre"
        if empresa not in cuentas:
            cuentas[empresa] = {"reservas": [], "total": 0, "pagado": 0}
        cuentas[empresa]["reservas"].append(r)
        cuentas[empresa]["total"] += r.precio_total
        cuentas[empresa]["pagado"] += r.precio_pagado

    return render_template("cuentas_empresa.html", cuentas=cuentas)


@app.route("/cuentas-empresa/pagar/<int:reserva_id>", methods=["POST"])
@login_required
@rol_requerido("Supervisor", "Administrador")
def registrar_pago_empresa(reserva_id):
    reserva = Reserva.query.get_or_404(reserva_id)
    monto = safe_float(request.form.get("monto_pago"))
    if monto <= 0:
        flash("⚠️ Ingresa un monto válido", "warning")
        return redirect(url_for("cuentas_empresa"))
    reserva.precio_pagado = min(reserva.precio_total, reserva.precio_pagado + monto)
    nota = (
        f"\n[PAGO EMPRESA {datetime.now().strftime('%d/%m/%Y %H:%M')}] "
        f"S/ {monto:.2f} registrado por {session.get('usuario_nombre')}"
    )
    reserva.observaciones = (reserva.observaciones or "") + nota
    db.session.commit()
    flash(f"✅ Pago de S/ {monto:.2f} registrado", "success")
    return redirect(url_for("cuentas_empresa"))


# ==============================================================================
# HISTORIAL DE LIMPIEZA
# ==============================================================================

@app.route("/limpieza/historial")
@login_required
@rol_requerido("Supervisor", "Administrador")
def historial_limpieza():
    registros = HistorialLimpieza.query.order_by(
        HistorialLimpieza.fecha.desc()
    ).limit(200).all()
    return render_template("historial_limpieza.html", registros=registros)


# ==============================================================================
# NOTAS INTERNAS EN HABITACIONES
# ==============================================================================

@app.route("/habitacion/notas/<int:hab_id>", methods=["POST"])
@login_required
@rol_requerido("Supervisor", "Administrador")
def guardar_notas(hab_id):
    hab = Habitacion.query.get_or_404(hab_id)
    hab.notas_internas = request.form.get("notas_internas", "").strip() or None
    db.session.commit()
    flash(f"✅ Notas de Hab. {hab.numero} guardadas", "success")
    return redirect(url_for("admin"))


# ==============================================================================
# TICKET / COMPROBANTE DE PAGO
# ==============================================================================

@app.route("/ticket/<int:reserva_id>")
@login_required
def ticket(reserva_id):
    reserva = Reserva.query.get_or_404(reserva_id)
    noches = max(1, (reserva.fecha_salida - reserva.fecha_entrada).days) if reserva.fecha_salida else 1
    return render_template("ticket.html", reserva=reserva, noches=noches, now=datetime.now())


# ==============================================================================
# INICIO DE LA APLICACIÓN
# ==============================================================================

if __name__ == "__main__":
    inicializar_database()
    hacer_backup_si_toca()
    app.run(debug=False, host="0.0.0.0", port=8000)
