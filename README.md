# Inscripción Liga El Garito · Temporada de Verano 2027

Página de inscripción para las fechas regulares de la Temporada de Verano 2027 de la Liga El Garito. Funciona igual que la inscripción del Clausura 2026, pero las fechas no vienen de un calendario fijo: **el organizador las agrega desde la página**.

- Los jugadores se anotan solos desde el enlace. El orden lo da la hora del servidor, no la del teléfono.
- Juegan las parejas titulares de cada fecha (12 si no se indica otra cantidad) y el resto queda de reserva.
- La pareja campeona de la fecha anterior aparece primera, con el cupo asegurado, y lo confirma con un clic.
- Si alguien se anota con **Partner**, tiene plazo hasta 4 días antes de la fecha a las 12:00 (el viernes, si la fecha es un martes). Si no completa el nombre, pasa al final de la lista.
- Los jugadores suspendidos no pueden inscribirse en esa fecha con ninguna pareja.
- Hay que pagar la fecha. El organizador marca a cada pareja como **Pago al día** o **Moroso**. Las parejas morosas pasan al final de la lista y quedan como reserva si la lista está llena, incluso los campeones.
- Cada teléfono puede tener una sola inscripción por fecha. Para anotar otra pareja, primero hay que bajarse.
- Cada inscripción recibe un código de 6 números que queda guardado en el teléfono. Con ese código el jugador completa su Partner o se baja de la lista.
- La inscripción de cada fecha abre 6 días antes a las 12:00 y cierra a la hora de juego. El organizador puede cambiar la apertura de cada fecha.

## Archivos

| Archivo | Qué es |
| --- | --- |
| `index.html` | La página que ven los jugadores, publicada con GitHub Pages. |
| `config.js` | La dirección del servidor. Aquí va la URL de Apps Script. |
| `escudo.webp` | El escudo de la liga. |
| `Codigo.gs` | El servidor, que corre en Google Apps Script. Este archivo es solo una copia de referencia: el que funciona es el que está pegado en Apps Script. |

## 1. Instalar el servidor en Google

1. Abre [script.google.com](https://script.google.com) con la cuenta de Google de la liga y toca **Nuevo proyecto**. Ponle de nombre *Inscripción El Garito · Verano 2027*.
2. Borra lo que aparece en `Código.gs` y pega todo el contenido de `Codigo.gs`.
3. Cambia esta línea por un PIN que solo conozcas tú:
   ```js
   const PIN_ORGANIZADOR = 'CAMBIA-ESTE-PIN';
   ```
   Cambia el PIN solo en el editor de Apps Script. No lo subas a GitHub.
4. Guarda el proyecto. En la barra de arriba, elige la función **setup** y toca **Ejecutar**.
   - Google te pedirá permisos. Toca *Revisar permisos*, elige tu cuenta, entra a *Configuración avanzada*, toca *Ir a…* y luego *Permitir*.
   - Esto crea en tu Drive la planilla **Inscripción El Garito · Verano 2027 · Datos**, sin fechas.
5. Toca **Implementar → Nueva implementación** y elige el tipo **Aplicación web**:
   - Ejecutar como: **Yo**
   - Quién tiene acceso: **Cualquier usuario**
6. Toca **Implementar** y copia la URL de la aplicación web. Termina en `/exec`. Pégala en `config.js`.

## 2. Usarla

- **Organizador:** al final de la página toca *Soy el organizador* y escribe tu PIN. Desde ahí puedes:
  - **Agregar una fecha** con el botón **+ Agregar fecha**: nombre y día. La hora, el lugar, el pago y los demás datos se copian de la fecha anterior.
  - Abrir **Datos de la fecha** para cambiar el nombre, el día, la cantidad de parejas, la hora, el lugar, el pago, los campeones de la fecha anterior, los suspendidos y la apertura de la inscripción. Ahí también está **Borrar esta fecha**.
  - Agregar, editar o quitar parejas, marcar **Pago al día** o **Moroso**, y mover parejas con **Subir** y **Bajar un puesto**.
  - Pegar el mensaje de WhatsApp para reemplazar la lista.
- **No puede haber dos fechas el mismo día:** la app de la Temporada de Verano 2027 busca la lista de cada fecha por su día.
- **Mensaje para el grupo:** el botón *Copiar para WhatsApp* arma la lista con el formato de siempre y termina con el enlace para inscribirse: https://nnavarroo-sys.github.io/garito-inscripcion-verano-2027/
- **La planilla:**
  - La hoja **Fechas** tiene los datos de cada fecha. Una fecha borrada queda marcada en la columna *Borrada*.
  - La hoja **Inscripciones** tiene todas las parejas, incluso las que se bajaron.
  - La hoja **Registro** guarda cada cambio con su hora.

## Si cambias el código del servidor

Después de editar `Codigo.gs` en Apps Script, entra a **Implementar → Gestionar implementaciones**, toca el lápiz, elige *Versión: Nueva versión* y toca **Implementar**. La URL no cambia.
