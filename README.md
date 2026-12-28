# Control de Horas Extra y Compensaciones (Streamlit)

Aplicación web local en Streamlit con base de datos persistente **SQLite** para registrar tiempo extra laborado y gestionar solicitudes de tiempo en compensación sin choques de horario.

## Características principales

- **3 apartados independientes (sin mezclas):**
  - **Horas extra:** solo compensan horas (por rango horario específico).
  - **Días entre semana (L-V):** solo compensan días de lunes a viernes.
  - **Sábados:** solo compensan días sábado.
- **Bloqueo global de horarios:**
  - Al enviar una solicitud (sin necesidad de contraseña), queda en estado **`Pendiente`** y **bloquea inmediatamente** ese horario/día para todos los demás empleados.
  - Si un usuario autorizado **aprueba**, el horario sigue bloqueado y el saldo queda descontado.
  - Si se **rechaza o cancela**, el horario se libera automáticamente y el saldo vuelve a estar disponible.
- **Control con usuario y contraseña (opcional y focalizado):**
  - **Acceso libre:** consultar saldos, calendario visual, solicitar compensaciones, ver bloqueos y gestionar la lista de empleados (agregar, editar o retirar con doble confirmación).
  - **Requiere usuario y contraseña (`rfuentes`):** únicamente **registrar tiempo extra laborado** (y eliminar registros) y **aprobar / rechazar / cancelar** solicitudes.
- **Persistencia segura:**
  - Base de datos local en `data/control_horas_extra.db` con modo `WAL` y transacciones atómicas `BEGIN IMMEDIATE`.

## Cómo ejecutar

### Opción 1: Doble clic (Windows)
Ejecuta **`iniciar.bat`**. Se abrirá automáticamente en `http://localhost:8502`.

### Opción 2: Terminal
```powershell
cd C:\Users\rfuentes\Documents\control_horas_extra
python -m streamlit run app.py --server.port 8502
```
