# Cablea

App web instalable (PWA) para diseñar instalaciones eléctricas y redes de datos, y sacar la cubicación y el presupuesto.

- **Plano:** más de 60 tipos de punto en 10 grupos: empalmes mono y trifásicos, tableros y subtableros, enchufes (10 A, 16 A, exteriores, industriales 32 A y trifásicos), iluminación, interruptores, equipos (termo, cocina, aire acondicionado, bomba, cargador de auto eléctrico, motor), energía renovable (paneles solares, caja de strings, regulador MPPT, baterías, inversor, aerogenerador, medidor bidireccional), rack, switch de piso, fibra, antena, puntos de red, TV, WiFi, cámaras, videoportero y control de acceso.
- **Cables:** cada tramo eléctrico tiene sistema (monofásico 220 V, bifásico y trifásico 380 V con o sin neutro, corriente continua de 12 a 1.500 V), tipo de cable (NYA, THHN, H07V-K, libre de halógenos, NYM, RV-K, XTU, cordón, solar, batería, aluminio) y sección de 0,75 a 240 mm² con su equivalente AWG. Red en Cat5e a Cat8, fibra monomodo y multimodo de 1 a 48 hilos, y coaxial RG6, RG59 y RG11. La app calcula la carga de cada tramo, su corriente, la capacidad del cable y la caída de tensión.
- **Circuitos y cuadro de cargas:** cada cable que sale de un tablero en el plano es un circuito (C1, C2…) con nombre, puntos, potencia, corriente, automático, diferencial, conductor, caída de tensión y fase. La app asigna el automático que calza con el cable y avisa si el automático es mayor que lo que soporta el cable, menor que la corriente, si faltan diferenciales de 30 mA o si las fases quedan desbalanceadas.
- **Diagrama unilineal:** se arma solo desde el frente del tablero y los circuitos, con simbología IEC 60617.
- **Empalme según potencia:** suma la potencia instalada, aplica los factores de demanda de la tabla 3.1 del RIC 03 y elige el empalme normalizado del anexo 1.3 del RIC 01 (monofásico o trifásico), con su automático y la sección del alimentador. Un botón lo aplica al plano y al tablero.
- **Puesta a tierra:** con el tipo de suelo o la resistividad medida calcula la resistencia de barras, malla o conductor enterrado (RIC 06), cuántas barras hacen falta y el máximo permitido (20 u 80 Ω), y lleva los materiales a la cubicación. Es una estimación: se confirma midiendo en terreno.
- **Plano:** simbología eléctrica normalizada, cables en una línea con rayas por conductor y el número de circuito.
- **Tableros:** frente con aspecto real (peines de conexión, cables de salida, canaleta, rótulos de circuito y barras de neutro y tierra) y 19 familias de equipos DIN con sus parámetros (polos, amperes, curva, poder de corte, sensibilidad y clase del diferencial, tensión DC): automáticos, diferenciales, RCBO, supresores, contactores, guardamotores, fusibles gPV, seccionadores DC, medidores y más. Rieles de 4 a 36 módulos.
- **Racks de 19":** de 4 a 47U, con patch panels Cat5e/6/6A, switches de 8 a 48 puertos con PoE, PoE+ o PoE++ y su potencia, routers, firewall, fibra, UPS, grabadores, servidores y accesorios.
- **Cubicación:** conductores por color (IEC 60445) según el sistema, cables multiconductores, tuberías según sección, UTP por categoría, fibra con pigtails y empalmes, coaxial, equipos y renovables.
- **Revisión técnica:** puertos y potencia PoE, router, ONT, grabador, alimentación del rack, largos máximos, sobrecarga, caída de tensión, diferenciales de 30 mA y protecciones de corriente continua.
- **Diagnóstico de instalaciones existentes:** a cada punto, cable o tablero se le anota estado, antigüedad, síntomas (calor, chispas, aislación dañada, fusibles tapón, baterías hinchadas…) y mediciones (aislación, puesta a tierra, disparo del diferencial, tensión, corriente, temperatura). La app ordena las fallas por riesgo, dice qué cambiar y pasa los repuestos al presupuesto. Los límites son referenciales: siempre se verifican con la norma vigente.
- **Presupuesto y documento:** precio unitario, mano de obra, descuento e IVA; PDF para guardar o compartir y Excel.

Los proyectos se guardan en el dispositivo (`localStorage`). Desde el menú se descarga y se carga un respaldo `.json` para pasarlos a otro equipo.

## Archivos

| Archivo | Qué es |
| --- | --- |
| `index.html` | Estructura de la página |
| `app.css` | Estilos |
| `catalog.js` | Catálogos: sistemas, cables, puntos, equipos de tablero y rack, síntomas del diagnóstico |
| `app.js` | Toda la lógica: dibujo, cálculo, diagnóstico, presupuesto, PDF y Excel |
| `sw.js` | Service worker: funciona sin conexión |
| `manifest.webmanifest`, `icons/` | Instalación como app |

Las librerías del PDF (html2canvas, jsPDF) y del Excel (SheetJS) se cargan desde cdnjs solo cuando se usan, y el service worker las guarda para usarlas sin conexión.

## Probar en el computador

```
python -m http.server 4191 --bind 127.0.0.1
```

y abrir http://localhost:4191.

## Publicar cambios

Cada vez que cambies archivos, sube el mismo número en tres lugares para que los teléfonos tomen la versión nueva: `CACHE` en `sw.js` (`cablea-v4` → `cablea-v5`), y `?v=` de `app.css`, `catalog.js` y `app.js` en `index.html` y en la lista `APP` de `sw.js`. La app se recarga sola cuando detecta la versión nueva.
