# MANUAL DE USO — SISTEMA DE GESTIÓN HOTEL ADAMS
**Desarrollado por tef.adams**

---

## ÍNDICE
1. Cómo arrancar el programa
2. Cuentas de usuario y contraseñas
3. Dashboard (Pantalla principal)
4. Check-in — Registrar entrada de huésped
5. Pre-Reservas — Reservas a futuro
6. Check-out — Registrar salida
7. Historial de Reservas
8. Buscar
9. Calendario
10. Bar — Ventas de bebidas y snacks
11. Servicios (lavandería, room service, etc.)
12. Inventario / Productos
13. Caja Diaria
14. Egresos / Gastos
15. Cuentas por Empresa (Crédito)
16. Panel de Limpieza
17. Historial de Limpieza
18. Notas Internas en Habitaciones
19. Administración (Admin)
20. Reportes y Exportar Excel
21. Ticket / Comprobante de Pago
22. Copias de Seguridad (Backup)
23. Corrección de errores (solo Supervisor)
24. Qué puede hacer cada usuario

---

## 1. CÓMO ARRANCAR EL PROGRAMA

En el ordenador de recepción, abrir la terminal y escribir:

```
python3 app.py
```

Luego abrir el navegador y entrar a:

```
http://localhost:8000
```

Para que el personal de limpieza entre desde su celular, deben conectarse al mismo WiFi y entrar a:

```
http://[IP del ordenador]:8000
```

*(La IP se obtiene ejecutando `ipconfig` en Windows o `ifconfig` en Mac en la terminal)*

---

## 2. CUENTAS DE USUARIO Y CONTRASEÑAS

| Usuario | Contraseña | Rol | Acceso |
|---|---|---|---|
| Jimmy | 3652285 | Supervisor | Total |
| Fioadmin | Bombom | Administrador | Operativo |
| Rusbel | Burbuja | Recepcionista | Recepción |
| Elvia | Bellota | Recepcionista | Recepción |
| limpieza | limpieza1 | Limpieza | Solo limpieza |

> ⚠️ Guardar estas contraseñas en un lugar seguro. Solo el Supervisor puede crear o eliminar usuarios.

---

## 3. DASHBOARD (Pantalla Principal)

Es la primera pantalla al entrar. Muestra:

- **Tarjetas de resumen**: total de habitaciones, disponibles, ocupadas y por limpiar.
- **Cuadrícula de habitaciones**: cada habitación con su número, tipo, precio y estado.
  - 🟢 **Verde** = Disponible y limpia
  - 🔴 **Rojo** = Ocupada
  - 🔵 **Azul** = Sucia (pendiente de limpiar)
  - ⚠️ **Aviso amarillo** = Tiene una nota interna (solo ve Supervisor/Administrador)
- **Alertas de salida**: si hay huéspedes que salen hoy, aparece un aviso en la parte superior.
- **Próximas llegadas**: pre-reservas pendientes de confirmar.
- **Gráficas**: ingresos de los últimos 7 días y distribución por método de pago.
- **Botón "Check-in rápido"**: aparece en habitaciones disponibles para ir directo al formulario.
- **Botón "Check-out"**: aparece en habitaciones ocupadas con nombre del huésped y fecha de entrada.

---

## 4. CHECK-IN — REGISTRAR ENTRADA DE HUÉSPED

**Menú → Check-in**

### Pasos:
1. **Fechas**: seleccionar fecha de entrada y fecha de salida.
   - Al cambiar las fechas, el sistema marca automáticamente en rojo las habitaciones ya ocupadas en ese periodo.
2. **Habitación**: elegir del selector (las ocupadas aparecen deshabilitadas).
3. **Datos del huésped**: DNI o pasaporte, nombre, apellido, nacionalidad, email, celular.
   - Si el huésped ya estuvo antes, sus datos se actualizan automáticamente.
4. **Ajustes de precio**:
   - *Descuento*: si corresponde, se resta del total.
   - *Cargo IG / Adicional*: se suma al total (para facturación).
   - *Total Final*: se calcula solo en tiempo real.
5. **Método de pago**:
   - Pago simple: Efectivo, Yape, Tarjeta, Transferencia o Crédito Empresarial.
   - **Pago Dividido**: activar el toggle "Pago Dividido" para dividir entre dos métodos.
   - Si es Crédito, aparece un campo para ingresar el nombre de la empresa o RUC.
6. **Tipo de registro** (Sección 5):
   - *Check-in Inmediato*: la habitación queda marcada como Ocupada al instante.
   - *Pre-Reserva*: se guarda para el futuro sin ocupar la habitación aún.
7. Pulsar **"Confirmar Check-in"**.

---

## 5. PRE-RESERVAS — RESERVAS A FUTURO

Se crean desde Check-in seleccionando **"Pre-Reserva (futura)"** en la Sección 5.

- La habitación **no se marca como ocupada** hasta que el huésped llegue.
- Aparecen en el Dashboard en la sección "Próximas Llegadas".
- En el Historial aparecen con badge amarillo **"Pre-Reserva"**.
- Cuando el huésped llega, pulsar **"Confirmar"** → la habitación pasa a Ocupada automáticamente.
- Si se cancela, pulsar **"Cancelar"** → la reserva queda marcada como Cancelada.

---

## 6. CHECK-OUT — REGISTRAR SALIDA

Desde el Dashboard, pulsar el botón **"Check-out"** de la habitación ocupada.

O desde **Menú → Historial** → buscar la reserva → pulsar el ícono de salida (⬛).

### En la pantalla de check-out:
- Se muestra el resumen de la estancia: noches, total, lo pagado al entrar y el saldo pendiente.
- Si hay **extras o servicios pendientes**, aparecen en el desglose.
- Registrar el pago del saldo (si lo hay) y confirmar.
- La habitación pasa automáticamente a **Sucia** → el personal de limpieza la verá en su panel.

---

## 7. HISTORIAL DE RESERVAS

**Menú → Historial**

Muestra todas las reservas con filtros por:
- Rango de fechas
- Número de habitación
- Estado: Activas, Pre-Reservas, Finalizadas, Canceladas, A Crédito
- Nombre o DNI del huésped

### Acciones por fila:
- 🍾 **Extra**: añadir productos al cargo de la reserva activa.
- ⬛ **Check-out**: ir a la pantalla de salida.
- 🖨️ **Ticket**: imprimir el comprobante de pago.
- 🪪 **Ficha**: ver la ficha completa del huésped con su historial.
- ✅ **Confirmar** (Pre-Reservas): confirmar llegada.
- ❌ **Cancelar** (Pre-Reservas): cancelar la reserva.
- ✏️ **Corregir pago** (solo Supervisor): cambiar el método de pago de una reserva ya guardada.

---

## 8. BUSCAR

**Menú → Buscar**

Búsqueda rápida de huéspedes por nombre, apellido o DNI. Muestra su historial completo de estancias.

---

## 9. CALENDARIO

**Menú → Calendario**

Vista mensual de ocupación. Muestra qué habitaciones están ocupadas en qué fechas. Útil para planificar disponibilidad.

---

## 10. BAR — VENTAS DE BEBIDAS Y SNACKS

**Menú → Bar**

### Registrar una venta:
1. Seleccionar el producto del catálogo.
2. Indicar la cantidad.
3. Elegir el método de pago (o activar "Pago Dividido").
4. Añadir observaciones si es necesario.
5. Pulsar **"Registrar Venta"**.

El stock del producto baja automáticamente.

La pantalla también muestra el **resumen del día**: total vendido en bar y lista de ventas recientes.

> 🔴 Solo el Supervisor puede eliminar ventas del bar ya registradas.

---

## 11. SERVICIOS

**Menú → Servicios**

Para registrar órdenes de servicio: lavandería, room service, planchado, etc.

### Registrar una orden:
1. Elegir si el cliente es **Huésped** (con reserva activa) o **Externo**.
2. Seleccionar los servicios y cantidades.
3. Elegir si se carga a la habitación o se cobra aparte.
4. Método de pago y observaciones.

Las órdenes tienen estados: **Pendiente → En proceso → Entregado / Cobrado**.

---

## 12. INVENTARIO / PRODUCTOS

**Menú → Inventario** *(solo Supervisor y Administrador)*

Lista todos los productos con nombre, categoría, precio y stock actual.

- **Agregar producto**: nombre, precio unitario, stock inicial y categoría.
- **Editar**: modificar nombre, precio o stock directamente.
- **Eliminar**: solo el Supervisor puede eliminar productos.

> 💡 El stock baja automáticamente con cada venta en Bar o cargo extra a reserva.
> El stock sube automáticamente al registrar una compra en Egresos → "Compras / Inventario".

---

## 13. CAJA DIARIA

**Menú → Caja** *(Supervisor, Administrador y Recepcionista)*

Resumen financiero del día. Se puede navegar por fecha con el selector.

Muestra:
- **Total Ingresos** del día (reservas + bar + servicios cobrados).
- **Total Egresos** del día.
- **Balance** = Ingresos − Egresos.
- **Ingresos por método de pago**: cuánto entró en Efectivo, Yape, Tarjeta, etc.
- **Detalle de check-ins**: quién entró, cuánto pagó y cómo.
- **Ventas del bar** del día.
- **Servicios cobrados** del día.
- **Egresos registrados** del día.

---

## 14. EGRESOS / GASTOS

**Menú → Egresos** *(solo Supervisor y Administrador)*

Registro de todos los gastos del hotel.

### Categorías disponibles:
- Sueldos
- Compras / Inventario
- Servicios (luz, agua)
- Mantenimiento
- Limpieza
- Otros

### Registrar un gasto:
1. Pulsar **"Registrar Gasto"**.
2. Seleccionar categoría.
3. Si es **"Compras / Inventario"**: aparece una sección extra para indicar qué producto se compró y cuántas unidades entran al stock. El sistema muestra una preview del nuevo stock antes de guardar.
4. Descripción y monto.
5. Guardar.

El sistema registra automáticamente quién guardó el gasto y a qué hora.

> 🔴 Solo el Supervisor puede eliminar egresos.

---

## 15. CUENTAS POR EMPRESA (CRÉDITO)

**Menú → Cuentas** *(solo Supervisor y Administrador)*

Muestra todas las reservas pagadas a crédito empresarial, agrupadas por empresa.

Para cada empresa se ve:
- Total facturado.
- Total pagado.
- **Saldo pendiente** (en rojo si hay deuda).
- Detalle de cada reserva.

### Registrar un pago:
1. Pulsar **"Pago"** en la reserva correspondiente.
2. Ingresar el monto (por defecto se muestra el saldo total).
3. Guardar → el pago queda registrado con fecha y quién lo registró.

---

## 16. PANEL DE LIMPIEZA

**Menú → Limpieza**

Accesible para: Supervisor, Administrador, Recepcionista y personal de Limpieza.

El personal de Limpieza **solo ve las habitaciones sucias** con un checklist por habitación:

### Para marcar una habitación como limpia:
1. Marcar los 3 ítems del checklist:
   - ☐ Cambiar Sábanas
   - ☐ Limpieza General (suelos, baño, ducha, espejos, superficies)
   - ☐ Verificar Suministros (papel higiénico, jabón, toallas)
2. La barra de progreso llega al 100%.
3. El botón **"Marcar como LIMPIA"** se activa.
4. Pulsarlo → la habitación desaparece de la lista y queda disponible.

---

## 17. HISTORIAL DE LIMPIEZA

**Panel de Limpieza → "Ver Historial"** *(solo Supervisor y Administrador)*

Registro completo de cada cambio de estado de limpieza:
- Fecha y hora exacta.
- Habitación y piso.
- Estado registrado (Limpia, Sucia, En Mantenimiento).
- Quién lo marcó.

Útil para resolver reclamaciones de huéspedes o verificar el trabajo del personal.

---

## 18. NOTAS INTERNAS EN HABITACIONES

**Admin → Habitaciones → columna "Acción"** *(solo Supervisor y Administrador)*

Cada habitación tiene un campo de texto para anotar problemas o avisos internos:

- *"La ducha gotea, pendiente fontanero"*
- *"Aire acondicionado no enfría bien"*
- *"No vender hasta revisar pintura"*

Si una habitación tiene nota, aparece un **aviso amarillo** en su tarjeta del Dashboard, visible solo para Supervisor y Administrador.

Para borrar la nota: dejar el campo vacío y guardar.

---

## 19. ADMINISTRACIÓN (ADMIN)

**Menú → Admin** *(solo Supervisor y Administrador)*

Tiene tres pestañas:

### Pestaña Usuarios *(gestión solo por Supervisor)*
- Crear nuevos usuarios (nombre, usuario, contraseña, rol).
- Eliminar usuarios existentes.
- El Supervisor no aparece en esta lista por seguridad.

### Pestaña Habitaciones *(Supervisor y Administrador)*
- Cambiar el tipo de cada habitación (S, M, Q, J, C, T, etc.).
- Cambiar el precio base.
- Marcar habitación como Sucia.
- Añadir notas internas.

### Pestaña Configuración
- Ver habitaciones en mantenimiento.
- Recordatorio de permisos por rol.

---

## 20. REPORTES Y EXPORTAR EXCEL

**Menú → (en Admin o Reportes)** *(solo Supervisor y Administrador)*

Disponibles:
- **Exportar Reservas** → Excel con todas las reservas.
- **Exportar Huéspedes** → Excel con todos los huéspedes registrados.
- **Exportar Ingresos** → Excel con resumen financiero filtrable por fecha.
- **Reporte completo** → Excel con múltiples hojas: reservas, ingresos por método, productos vendidos.

---

## 21. TICKET / COMPROBANTE DE PAGO

Desde cualquier reserva en el Historial, pulsar el ícono 🖨️.

Se abre una página de impresión con:
- Logo y datos del hotel.
- Número de boleta (formato B001-XXXXXXXX).
- Datos del huésped y la reserva.
- Desglose del precio con base sin IGV e IGV (18%).
- Método de pago.

Para imprimir: el navegador abre la ventana de impresión automáticamente. Compatible con impresoras térmicas de 80mm.

---

## 22. COPIAS DE SEGURIDAD (BACKUP)

El sistema hace un backup automático **cada 2 días** al arrancar el servidor.

Las copias se guardan en:
```
HotelAdams/backups/
└── 2025-05-06_08-00_hotel_adams.db
└── 2025-05-08_09-15_hotel_adams.db
```

Se conservan las últimas **30 copias** (60 días de historial).

### Para enviar el backup al propietario:
El archivo a enviar es:
```
HotelAdams/instance/hotel_adams.db
```

---

## 23. CORRECCIÓN DE ERRORES (SOLO SUPERVISOR)

### Corregir método de pago incorrecto:
1. Ir a **Historial**.
2. Encontrar la reserva → pulsar el ícono ✏️ (amarillo, solo visible para Jimmy).
3. Seleccionar el método correcto.
4. Escribir el motivo (opcional pero recomendado).
5. Guardar.

El sistema registra automáticamente: quién hizo el cambio, cuándo y por qué. Si la misma reserva se corrige varias veces, el modal muestra el historial completo de correcciones.

---

## 24. QUÉ PUEDE HACER CADA USUARIO

| Función | Supervisor (Jimmy) | Administrador (Fioadmin) | Recepcionista (Rusbel/Elvia) | Limpieza |
|---|:---:|:---:|:---:|:---:|
| Dashboard | ✅ | ✅ | ✅ | ✅ (solo sucias) |
| Check-in / Check-out | ✅ | ✅ | ✅ | ❌ |
| Pre-Reservas | ✅ | ✅ | ✅ | ❌ |
| Historial | ✅ | ✅ | ✅ | ❌ |
| Buscar / Calendario | ✅ | ✅ | ✅ | ❌ |
| Bar | ✅ | ✅ | ✅ | ❌ |
| Servicios | ✅ | ✅ | ✅ | ❌ |
| Caja Diaria | ✅ | ✅ | ✅ | ❌ |
| Panel de Limpieza | ✅ | ✅ | ✅ | ✅ |
| Historial de Limpieza | ✅ | ✅ | ❌ | ❌ |
| Inventario | ✅ | ✅ | ❌ | ❌ |
| Egresos | ✅ | ✅ | ❌ | ❌ |
| Cuentas por Empresa | ✅ | ✅ | ❌ | ❌ |
| Reportes / Excel | ✅ | ✅ | ❌ | ❌ |
| Admin (ver) | ✅ | ✅ | ❌ | ❌ |
| Crear / eliminar usuarios | ✅ | ❌ | ❌ | ❌ |
| Cambiar precios habitaciones | ✅ | ✅ | ❌ | ❌ |
| Notas internas | ✅ | ✅ | ❌ | ❌ |
| Corregir método de pago | ✅ | ❌ | ❌ | ❌ |
| Eliminar registros | ✅ | ❌ | ❌ | ❌ |

---

*Manual generado para Hotel Adams — Sistema versión 1.0*
*Desarrollado por tef.adams*
