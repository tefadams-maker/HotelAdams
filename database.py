from flask_sqlalchemy import SQLAlchemy
from datetime import datetime
from werkzeug.security import generate_password_hash, check_password_hash

db = SQLAlchemy()


class Habitacion(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    numero = db.Column(db.String(10), unique=True, nullable=False)
    tipo = db.Column(db.String(50), nullable=False)
    piso = db.Column(db.String(20), nullable=False)
    precio_base = db.Column(db.Float, nullable=False)
    estado_limpieza = db.Column(db.String(20), default="Limpia")
    estado_ocupacion = db.Column(db.String(20), default="Disponible")
    notas_internas = db.Column(db.Text)


class Huesped(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    nombre = db.Column(db.String(100), nullable=False)
    apellido = db.Column(db.String(100))
    dni = db.Column(db.String(20), unique=True, nullable=False)
    celular = db.Column(db.String(20))
    email = db.Column(db.String(100))
    nacionalidad = db.Column(db.String(50), default="Perú")


class Reserva(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    habitacion_id = db.Column(db.Integer, db.ForeignKey("habitacion.id"), nullable=False)
    huesped_id = db.Column(db.Integer, db.ForeignKey("huesped.id"), nullable=False)
    fecha_entrada = db.Column(db.DateTime, default=datetime.now)
    fecha_salida = db.Column(db.DateTime)
    precio_total = db.Column(db.Float, nullable=False)
    precio_pagado = db.Column(db.Float, default=0)
    metodo_pago = db.Column(db.String(50))
    estado = db.Column(db.String(20), default="Activa")
    observaciones = db.Column(db.Text)
    descuento = db.Column(db.Float, default=0.0)
    cargo_ig = db.Column(db.Float, default=0.0)
    registrado_por = db.Column(db.String(100))
    habitacion = db.relationship("Habitacion", backref="reservas")
    huesped = db.relationship("Huesped", backref="reservas")


class Usuario(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    username = db.Column(db.String(80), unique=True, nullable=False)
    email = db.Column(db.String(120), unique=True, nullable=False)
    password = db.Column(db.String(256), nullable=False)
    nombre_completo = db.Column(db.String(100), nullable=False)
    rol = db.Column(db.String(50), default="Recepcion")
    activo = db.Column(db.Boolean, default=True)

    def __init__(self, username, email, password, nombre_completo, rol="Recepcion"):
        self.username = username
        self.email = email
        self.password = generate_password_hash(password)
        self.nombre_completo = nombre_completo
        self.rol = rol

    def check_password(self, password):
        return check_password_hash(self.password, password)


class Producto(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    nombre = db.Column(db.String(100), nullable=False)
    precio = db.Column(db.Float, nullable=False)
    stock = db.Column(db.Integer, default=0)
    categoria = db.Column(db.String(50), default="General")


class CargoExtra(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    reserva_id = db.Column(db.Integer, db.ForeignKey("reserva.id"), nullable=False)
    producto_id = db.Column(db.Integer, db.ForeignKey("producto.id"), nullable=False)
    cantidad = db.Column(db.Integer, nullable=False)
    precio_unitario = db.Column(db.Float, nullable=False)
    fecha = db.Column(db.DateTime, default=datetime.now)
    registrado_por = db.Column(db.String(100))
    reserva = db.relationship("Reserva", backref=db.backref("cargos_extras", lazy=True))
    producto = db.relationship("Producto", backref=db.backref("ventas", lazy=True))


class VentaBar(db.Model):
    __tablename__ = "venta_bar"

    id = db.Column(db.Integer, primary_key=True)
    producto_id = db.Column(db.Integer, db.ForeignKey("producto.id"), nullable=False)
    cantidad = db.Column(db.Integer, nullable=False)
    precio_unitario = db.Column(db.Float, nullable=False)
    total = db.Column(db.Float, nullable=False)
    metodo_pago = db.Column(db.String(50), nullable=False)
    fecha = db.Column(db.DateTime, default=datetime.now)
    observaciones = db.Column(db.Text)
    registrado_por = db.Column(db.String(100))
    producto = db.relationship("Producto", backref="ventas_bar")


class Servicio(db.Model):
    __tablename__ = "servicio"
    id = db.Column(db.Integer, primary_key=True)
    nombre = db.Column(db.String(100), nullable=False, unique=True)
    precio_base = db.Column(db.Float, nullable=False)
    categoria = db.Column(db.String(50), default="Otros")
    activo = db.Column(db.Boolean, default=True)


class OrdenServicio(db.Model):
    __tablename__ = "orden_servicio"
    id = db.Column(db.Integer, primary_key=True)
    fecha_solicitud = db.Column(db.DateTime, default=datetime.now)
    fecha_entrega_real = db.Column(db.DateTime, nullable=True)
    cliente_tipo = db.Column(db.String(20), nullable=False)
    reserva_id = db.Column(db.Integer, db.ForeignKey("reserva.id"), nullable=True)
    nombre_externo = db.Column(db.String(100))
    dni_externo = db.Column(db.String(20))
    estado = db.Column(db.String(20), default="Pendiente")
    total = db.Column(db.Float, default=0)
    metodo_pago = db.Column(db.String(50))
    observaciones = db.Column(db.Text)
    registrado_por = db.Column(db.String(100))
    reserva = db.relationship("Reserva", backref="ordenes_servicio")
    detalles = db.relationship("DetalleOrdenServicio", backref="orden", lazy=True)


class DetalleOrdenServicio(db.Model):
    __tablename__ = "detalle_orden_servicio"
    id = db.Column(db.Integer, primary_key=True)
    orden_id = db.Column(db.Integer, db.ForeignKey("orden_servicio.id"), nullable=False)
    servicio_id = db.Column(db.Integer, db.ForeignKey("servicio.id"), nullable=False)
    cantidad = db.Column(db.Integer, nullable=False)
    precio_unitario = db.Column(db.Float, nullable=False)
    subtotal = db.Column(db.Float, nullable=False)
    servicio = db.relationship("Servicio", backref="detalles")


class HistorialLimpieza(db.Model):
    __tablename__ = "historial_limpieza"
    id = db.Column(db.Integer, primary_key=True)
    habitacion_id = db.Column(db.Integer, db.ForeignKey("habitacion.id"), nullable=False)
    estado_nuevo = db.Column(db.String(30), nullable=False)
    registrado_por = db.Column(db.String(100))
    fecha = db.Column(db.DateTime, default=datetime.now)
    habitacion = db.relationship("Habitacion", backref="historial_limpieza")


class Egreso(db.Model):
    __tablename__ = "egreso"
    id = db.Column(db.Integer, primary_key=True)
    fecha = db.Column(db.DateTime, default=datetime.now)
    categoria = db.Column(db.String(50), nullable=False)
    descripcion = db.Column(db.String(200), nullable=False)
    monto = db.Column(db.Float, nullable=False)
    registrado_por = db.Column(db.String(100))
