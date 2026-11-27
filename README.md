# Acrobaliapp 2026-2027

Turnos de los miércoles (18:30 a 19:30) y los viernes (19:15 a 20:15) entre Daniela, Lourdes, Marta y Cata. Cualquiera con el enlace puede verlos y cambiarlos, y todo cambio queda en el historial.

- `index.html`: la app (GitHub Pages).
- `servidor/Codigo.gs`: copia del servidor de Google Apps Script. El que funciona es el que está pegado en la hoja «Acrobaliapp turnos»; este archivo es solo una copia de seguridad.
- Los datos están en la hoja de Google, en tres pestañas: **Turnos** (una fila por día con cambios), **Personas** (nombre y color) e **Historial**.

## Qué hace

- Asignar a una persona a toda la semana o a cada día por separado, para los cambios.
- Marcar un día «sin actividad» y añadirle una nota («festivo local», «cambio con Marta»…).
- Ver el próximo turno, tu próximo turno, la cobertura y el reparto de cada persona (hechos y pendientes).
- Usar los filtros «Todas», «Pendientes» y «Mías», y buscar por semana, mes, fecha o nombre.
- Repartir automáticamente las semanas pendientes de forma equilibrada, con una vista previa antes de aplicarlo.
- Deshacer el último cambio y consultar el historial de quién cambió qué.
- Llevar los turnos al calendario con una suscripción que se actualiza sola, descargar un archivo .ics o añadir un turno suelto a Google Calendar.
- Compartir una semana por WhatsApp.
- Instalarla en el móvil y consultarla sin conexión con los últimos datos guardados.

## Cambios frecuentes

- **Añadir o quitar personas, o cambiar sus colores**: en la pestaña Personas de la hoja.
- **Cambiar las semanas del curso**: en la lista `SEMANAS` de `index.html` (ahora sigue el calendario escolar de Jaén capital).
- **Cambiar el horario**: en `HORARIO`, tanto en `index.html` como en `servidor/Codigo.gs`.
