# Asistencia · Lita Pack & 3D

App instalable para que el personal marque "Ingresé" y "Me fui" con su PIN. Se abre en `https://nicosn91.github.io/asistencia/`.

- La hora la pone el servidor de Google y las marcas se guardan en una planilla que solo ve el dueño.
- El código de Apps Script está en `apps-script/` (`Code.gs`, `Index.html`, `appsscript.json`). Los nombres y PIN reales se cargan en la función `configurar()` dentro de Apps Script, nunca en este repositorio (es público).
- Si el script no está pegado a la planilla, poné el ID de la planilla en `ID_PLANILLA`.
- Todos los días a las 21 h se cierran las salidas sin marcar y llega un mail con la lista.
- La primera vez, en cada computadora, la app pide la dirección `/exec` de la implementación (botón "Conexión" abajo). Queda guardada solo en esa computadora.
