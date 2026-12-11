# Cablea

App web instalable (PWA) para diseñar instalaciones eléctricas y redes de datos, y sacar la cubicación y el presupuesto.

- **Plano:** empalme, tablero, enchufes, luces e interruptores; rack, acometida de fibra, puntos RJ45, access points WiFi y cámaras IP. Al unir dos puntos, la app elige el cable: eléctrico (fase, neutro y tierra) hacia el tablero, UTP Cat6 hacia el rack y fibra desde la acometida. El largo sale de la escala del plano, más la bajada en cada extremo y la reserva.
- **Tableros:** módulos DIN en rieles de 12, 18 o 24 módulos.
- **Racks de 19":** patch panel, switch con o sin PoE, router, ONT, organizador, PDU, NVR y UPS.
- **Cubicación:** conductores por color y sección, tuberías (datos separados de energía), UTP con cajas de 305 m, conectores, patch cords y equipos.
- **Revisión técnica:** puertos del patch panel y del switch, PoE, router, ONT, NVR, alimentación del rack, tramos UTP de más de 90 m, secciones y diferencial.
- **Presupuesto y documento:** precio unitario, mano de obra, descuento e IVA; PDF para guardar o compartir y Excel.

Los proyectos se guardan en el dispositivo (`localStorage`). Desde el menú se descarga y se carga un respaldo `.json` para pasarlos a otro equipo.

## Archivos

| Archivo | Qué es |
| --- | --- |
| `index.html` | Estructura de la página |
| `app.css` | Estilos |
| `app.js` | Toda la lógica: dibujo, cálculo, presupuesto, PDF y Excel |
| `sw.js` | Service worker: funciona sin conexión |
| `manifest.webmanifest`, `icons/` | Instalación como app |

Las librerías del PDF (html2canvas, jsPDF) y del Excel (SheetJS) se cargan desde cdnjs solo cuando se usan, y el service worker las guarda para usarlas sin conexión.

## Probar en el computador

```
python -m http.server 4191 --bind 127.0.0.1
```

y abrir http://localhost:4191.

## Publicar cambios

Cada vez que cambies archivos, sube el mismo número en tres lugares para que los teléfonos tomen la versión nueva: `CACHE` en `sw.js` (`cablea-v4` → `cablea-v5`), y `?v=` de `app.css` y `app.js` en `index.html` y en la lista `APP` de `sw.js`. La app se recarga sola cuando detecta la versión nueva.
