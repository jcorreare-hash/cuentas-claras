# Cuentas Claras

App gratuita (PWA) de finanzas personales por quincenas: gastos del día a día, pagos fijos, el ritual del día de pago, el cuadre de la semana, el ahorro con su colchón para emergencias, las deudas y tarjetas con sus intereses, y gráficos del mes.

- **Sus datos son solo suyos.** La página no guarda nada: cada persona conecta la app con su propia hoja de Google, con un código de conexión que solo ella tiene. Los registros de una persona nunca se mezclan con los de otra.
- **Funciona sin señal:** lo anotado queda en el celular y se envía a la hoja cuando vuelve la conexión.
- **En iPhone:** abra el enlace en Safari → Compartir → Agregar a inicio. **En Android:** Chrome → menú ⋮ → Instalar app.
- **La primera vez:** en la pantalla de inicio de la app está la guía "¿Primera vez? Así crea y conecta su hoja" (unos 10 minutos, mejor desde un computador), con un botón para copiar el código del puente y otro para copiar un mensaje que le pide ayuda a Claude.

Archivos: `index.html` (la app), `sw.js` (copia para usar sin señal), `puente.gs` (el puente que cada persona pega en Apps Script; la clave se crea sola y no va en este código), `manifest.webmanifest` e `icons/`.
