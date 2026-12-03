/**
 * ALERTAS CIERRES OPERACIÓN CAFAM – Google Calendar
 * Crea en tu Google Calendar un evento por cada fecha del cronograma, con 3 avisos:
 *   - El día anterior a las 2:00 PM
 *   - El mismo día a las 8:00 AM
 *   - El mismo día a las 9:00 AM
 * Las alertas llegan al celular por la app de Google Calendar.
 *
 * USO: ejecuta "crearAlertas" una vez. Para que se renueve sola cada mes,
 * ejecuta también "activarRenovacionMensual" una vez.
 */

const CHECKLIST_URL = 'https://claude.ai/artifact/8N1J3yewpE3d6Dvs1vxtpc';
const MESES_ADELANTE = 12;
const MARCA = '#cierres-cafam'; // identifica los eventos creados por este script

// Día de cada actividad (cámbialo aquí si en el checklist cambias una fecha)
const ACTIVIDADES = [
  { nombre: 'Transferencias (16 al fin del mes anterior, hoja del 20)', tipo: 'mes', dia: 4,
    envio: 'alejandra.perez@quick.com.co, giovany.gongora@quick.com.co' },
  { nombre: 'Pagos adicionales (corte 16 al 30/31)', tipo: 'mes', dia: 1,
    envio: 'dayana.medina@quick.com.co, giovany.gongora@quick.com.co, david.bohorquez@quick.com.co' },
  { nombre: 'Horas extras administrativo (GeoVictoria)', tipo: 'mes', dia: 1, envio: 'No se envía archivo' },
  { nombre: 'Transferencias (01 al 15, hoja del 5)', tipo: 'mes', dia: 19,
    envio: 'alejandra.perez@quick.com.co, giovany.gongora@quick.com.co' },
  { nombre: 'Pagos adicionales (corte 01 al 15)', tipo: 'mes', dia: 16,
    envio: 'dayana.medina@quick.com.co, giovany.gongora@quick.com.co, david.bohorquez@quick.com.co' },
  { nombre: 'Horas extras administrativo (GeoVictoria)', tipo: 'mes', dia: 16, envio: 'No se envía archivo' },
  { nombre: 'Novedades (21 al 20)', tipo: 'mes', dia: 20,
    envio: 'Planta fija: alejandra.perez@quick.com.co, giovany.gongora@quick.com.co | Colaborativo: giovany.gongora@quick.com.co' },
  { nombre: 'Malla azul consolidada (21 al 20)', tipo: 'mes', dia: 20,
    envio: 'Planta fija: alejandra.perez@quick.com.co, giovany.gongora@quick.com.co | Colaborativo: giovany.gongora@quick.com.co' },
  { nombre: 'ADICIONALES X DEMANDA 9890 X PEDIDO (para facturación)', tipo: 'mes', dia: 21,
    envio: 'dayana.medina@quick.com.co, giovany.gongora@quick.com.co, david.bohorquez@quick.com.co' },
  { nombre: 'Malla azul semanal', tipo: 'semana', dia: 1, // 1 = lunes
    envio: 'mlorjuela@cafam.com.co, snino@cafam.com.co, dayana.medina@quick.com.co, alejandra.perez@quick.com.co, giovany.gongora@quick.com.co' }
];

// Festivos de Colombia (las tareas que caen en festivo o fin de semana pasan al siguiente día hábil)
const FESTIVOS = ['2026-01-01','2026-01-12','2026-03-23','2026-04-02','2026-04-03','2026-05-01','2026-05-18','2026-06-08','2026-06-15','2026-06-29','2026-07-20','2026-08-07','2026-08-17','2026-10-12','2026-11-02','2026-11-16','2026-12-08','2026-12-25',
  '2027-01-01','2027-01-11','2027-03-22','2027-03-25','2027-03-26','2027-05-01','2027-05-10','2027-05-31','2027-06-07','2027-07-05','2027-07-20','2027-08-07','2027-08-16','2027-10-18','2027-11-01','2027-11-15','2027-12-08','2027-12-25'];

function fmt_(d) { return Utilities.formatDate(d, 'America/Bogota', 'yyyy-MM-dd'); }
function habil_(d) {
  d = new Date(d);
  while (d.getDay() === 0 || d.getDay() === 6 || FESTIVOS.indexOf(fmt_(d)) >= 0) d.setDate(d.getDate() + 1);
  return d;
}

function crearAlertas() {
  const cal = CalendarApp.getDefaultCalendar();
  const hoy = new Date(); hoy.setHours(0, 0, 0, 0);
  const fin = new Date(hoy.getFullYear(), hoy.getMonth() + MESES_ADELANTE + 1, 1);

  // 1) Borrar los eventos que este script creó antes (para no duplicar)
  cal.getEvents(hoy, fin, { search: MARCA }).forEach(function (ev) {
    if (ev.getDescription().indexOf(MARCA) >= 0) ev.deleteEvent();
  });

  // 2) Calcular las fechas y agrupar las tareas por día
  const porFecha = {};
  for (let k = 0; k <= MESES_ADELANTE; k++) {
    const y = hoy.getFullYear(), m = hoy.getMonth() + k;
    const ultimo = new Date(y, m + 1, 0).getDate();
    ACTIVIDADES.forEach(function (a) {
      const dias = [];
      if (a.tipo === 'mes') dias.push(Math.min(a.dia, ultimo));
      else for (let d = 1; d <= ultimo; d++) if (new Date(y, m, d).getDay() === a.dia) dias.push(d);
      dias.forEach(function (d) {
        const f = habil_(new Date(y, m, d));
        if (f < hoy) return;
        const key = fmt_(f);
        (porFecha[key] = porFecha[key] || []).push(a);
      });
    });
  }

  // 3) Crear un evento por día, de 9:00 a 9:30, con los 3 avisos
  let creados = 0;
  Object.keys(porFecha).sort().forEach(function (key) {
    const tareas = porFecha[key];
    const p = key.split('-').map(Number);
    const ini = new Date(p[0], p[1] - 1, p[2], 9, 0);
    const fn = new Date(p[0], p[1] - 1, p[2], 9, 30);
    const titulo = tareas.length === 1 ? 'Cafam: ' + tareas[0].nombre
                                       : 'Cafam: ' + tareas.length + ' tareas de cierre';
    const desc = tareas.map(function (t) { return '☐ ' + t.nombre + '\n   Enviar a: ' + t.envio; }).join('\n\n')
               + '\n\nMarcar en el checklist: ' + CHECKLIST_URL + '\n\n' + MARCA;
    const ev = cal.createEvent(titulo, ini, fn, { description: desc });
    ev.removeAllReminders();
    ev.addPopupReminder(1140); // día anterior 2:00 PM (19 h antes)
    ev.addPopupReminder(60);   // mismo día 8:00 AM
    ev.addPopupReminder(0);    // mismo día 9:00 AM
    ev.setColor(CalendarApp.EventColor.RED);
    creados++;
    Utilities.sleep(250);
  });
  Logger.log('Listo: ' + creados + ' eventos creados en tu calendario.');
}

/** Ejecútala una vez: renueva las alertas el día 2 de cada mes a las 6 AM. */
function activarRenovacionMensual() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'crearAlertas') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('crearAlertas').timeBased().onMonthDay(2).atHour(6).create();
  Logger.log('Renovación mensual activada.');
}
