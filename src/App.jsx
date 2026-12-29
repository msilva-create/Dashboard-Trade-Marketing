import { useState, useRef, useEffect, useMemo, Fragment } from 'react'
import { LayoutDashboard, TrendingUp, DollarSign, ListTodo, PlusCircle, Trash2, Edit2, X, Download, BarChart2, Bell, ShoppingCart, BookOpen, Check, MessageCircle, Bot, Send, Search, Users, CalendarDays, Megaphone, FileText } from 'lucide-react'
import { BarChart, Bar, XAxis, YAxis, Tooltip, ResponsiveContainer, PieChart, Pie, Cell, Legend } from 'recharts'
import * as XLSX from 'xlsx'

const STORAGE_KEY = 'tracker_v3'
let _currentUserKey = STORAGE_KEY

const SHEETS_CONFIG = {
  distribucion: {
    url: 'https://script.google.com/macros/s/AKfycbxpXwPP9P6Ik_WTXvoUKCscTZz2lbAARt_NV-2UUY-4bzajnIpEUcigT0VUrLklbKWI/exec',
    spreadsheetId: '15X2WrJGDw__xFvPpe3Gcm5iR9KSKgJP20Q_kyJ0Zn0U',
    enabled: true,
  },
  industria: {
    url: 'https://script.google.com/macros/s/AKfycbxpXwPP9P6Ik_WTXvoUKCscTZz2lbAARt_NV-2UUY-4bzajnIpEUcigT0VUrLklbKWI/exec',
    spreadsheetId: '1YOqpzgEyLWdqAvXLIQBW9YrQ1KpnvUnEjZvHkY5Ce4A',
    enabled: true,
  },
  zonas: {
    url: 'https://script.google.com/macros/s/AKfycbxpXwPP9P6Ik_WTXvoUKCscTZz2lbAARt_NV-2UUY-4bzajnIpEUcigT0VUrLklbKWI/exec',
    spreadsheetId: '1OHpuBQ5Aj-NV9n-wQBlkUoT8mgC3DgZhWyAVSAfFL7Y',
    enabled: true,
  },
  juan: {
    url: 'https://script.google.com/macros/s/AKfycbxpXwPP9P6Ik_WTXvoUKCscTZz2lbAARt_NV-2UUY-4bzajnIpEUcigT0VUrLklbKWI/exec',
    spreadsheetId: '1s6fkyyCihzOki9Fan9EKIIvxwlra-QizwI7fy210GUI',
    enabled: true,
  },
  camilo: {
    url: 'https://script.google.com/macros/s/AKfycbxpXwPP9P6Ik_WTXvoUKCscTZz2lbAARt_NV-2UUY-4bzajnIpEUcigT0VUrLklbKWI/exec',
    spreadsheetId: '1jVKNc8krqeClgfzaXr-i7YIHwuYRmjkoU35NEjz4oDk',
    enabled: true,
  },
  // El perfil "Presupuesto (Juan)" inicia sesión con id 'presupuesto':
  // debe leer el mismo archivo de Juan.
  presupuesto: {
    url: 'https://script.google.com/macros/s/AKfycbxpXwPP9P6Ik_WTXvoUKCscTZz2lbAARt_NV-2UUY-4bzajnIpEUcigT0VUrLklbKWI/exec',
    spreadsheetId: '1s6fkyyCihzOki9Fan9EKIIvxwlra-QizwI7fy210GUI',
    enabled: true,
  },
  // El perfil "Diseño · Camilo" inicia sesión con id 'diseno':
  // debe leer el mismo archivo de Camilo.
  diseno: {
    url: 'https://script.google.com/macros/s/AKfycbxpXwPP9P6Ik_WTXvoUKCscTZz2lbAARt_NV-2UUY-4bzajnIpEUcigT0VUrLklbKWI/exec',
    spreadsheetId: '1jVKNc8krqeClgfzaXr-i7YIHwuYRmjkoU35NEjz4oDk',
    enabled: true,
  },
  julian: {
    url: 'https://script.google.com/macros/s/AKfycbxpXwPP9P6Ik_WTXvoUKCscTZz2lbAARt_NV-2UUY-4bzajnIpEUcigT0VUrLklbKWI/exec',
    spreadsheetId: '1nEdGAcy45hMckYxOC_SRfrYEqW6ifgRv9fFoJA75YlY',
    enabled: true,
  },
  mercadeoGeneral: {
    url: 'https://script.google.com/macros/s/AKfycbxpXwPP9P6Ik_WTXvoUKCscTZz2lbAARt_NV-2UUY-4bzajnIpEUcigT0VUrLklbKWI/exec',
    spreadsheetId: '1jerDKOKNIpI27A7tDVfylxk2PjQaaegV81L0VdqQcKc',
    enabled: true,
  },
}

const EMAILS_POR_CANAL = {
  distribucion: {
    'Cristian': 'cblanco@prolub.com.co',
    'Mauricio': 'oramirez@prolub.com.co',
    'Gonzalo':  'grodriguez@prolub.com.co',
  },
  industria: {
    'Angela Pastor':        'apastor@prolub.com.co',
    'Maria Fernanda':       'mquiroga@prolub.com.co',
    'Aylin Cepeda':         'acepeda@prolub.com.co',
    'Juan Pablo Rodriguez': 'jrodriguez@prolub.com.co',
  },
  zonas: {
    'Andres Hernandez': 'ahernandez@prolub.com.co',
    'Maria Fajardo':    'mfajardo@prolub.com.co',
    'Luis Ferro':       'lferro@prolub.com.co',
    'Ruben Escarraga':  'rescarraga@prolub.com.co',
    'Juan Cubillos':    'jcubillos@prolub.com.co',
    'Johan Santibanez': 'jsantibanez@prolub.com.co',
    'Jhonn Florez':     'jflorez@prolub.com.co',
    'Sandra Ceron':     'sceron@gulfcolombia.com',
    'Hans Munoz':       'hdmunoz@prolub.com.co',
    'Victor Molina':    'vmolina@prolub.com.co',
  },
}

const JEFES_POR_CANAL = {
  distribucion: { 'Maria Fernanda': 'mquiroga@prolub.com.co' },
  industria:    { 'Maria Fernanda': 'mquiroga@prolub.com.co' },
  zonas:        { 'Victor': 'vmolina@prolub.com.co', 'Carlos': 'cmercado@prolub.com.co' },
}

const HOJA_MAP = {
  inversiones:       'INVERSIONES',
  ventas:            'VENTAS',
  presupuestos:      'PRESUPUESTO',
  gastosPresupuesto: 'GASTOS_PRESUPUESTO',
  planes:            'PLANES',
  apoyoCierre:       'APOYO_CIERRE',
  redenciones:       'REDENCIONES_APOYO',
  pendientes:        'PENDIENTES',
  tareasAsignadas:   'TAREAS_ASIGNADAS',
  misTareas:          'MIS_TAREAS',
  proyectos:          'PROYECTOS',
  subtareasProyectos: 'SUBTAREAS_PROYECTOS',
}

const CAMPOS_MAP = {
  inversiones:  { id:'id', fecha:'Fecha', anio:'Año', mes:'Mes', distribuidor:'Distribuidor', tipoPlan:'Tipo Plan', concepto:'Concepto', inversion:'Inversión', galonesPlan:'Gal. Plan', notas:'Notas' },
  ventas:       { id:'id', anio:'Año', mes:'Mes', distribuidor:'Distribuidor', galones:'Galones', ventaNeta:'Venta Neta', notas:'Notas' },
  presupuestos: { id:'id', anio:'Año', mes:'Mes', monto:'Monto' },
  gastosPresupuesto: { id:'id', anio:'año', mes:'Mes', gasto:'Gasto (Nom. Producto, Cliente)', valorFactura:'Valor Factura', canal:'Canal', observacion:'Observación (ATJ)', estado:'Estado', centroCostos:'Centro de Costos', ordenCompra:'Orden de Compra', nitProveedor:'NIT Proveedor', nomProveedor:'Nom. Proveedor', docCargado:'Doc. Cargado', obsKatherine:'Obs. Katherine', notas:'notas' },
  planes:       { id:'id', distribuidor:'distribuidor', anio:'año', quarter:'quarter', estado:'estado', tiposPlan:'tipoPlan', metaGalones:'metaGalones', metaVenta:'metaVenta', condiciones:'condiciones', acuerdos:'acuerdos', notas:'notas', metaMes1:'metaMes1', metaMes2:'metaMes2', metaMes3:'metaMes3', metaGalonesMes1:'metaGalonesMes1', metaGalonesMes2:'metaGalonesMes2', metaGalonesMes3:'metaGalonesMes3', tieneCVC:'tieneCVC', montoCVC:'montoCVC', detalleCVC:'detalleCVC', tienePromotora:'tienePromotora', nombrePromotora:'nombrePromotora', montoPromotora:'montoPromotora', condicionesGenerales:'condicionesGenerales' },
  apoyoCierre:  { id:'ID', anio:'AÑO', mes:'MES', comercial:'COMERCIAL', monto:'MONTO_ASIGNADO', distribuidor:'CLIENTE' },
  redenciones:  { id:'ID', fecha:'FECHA', anio:'AÑO', mes:'MES', comercial:'COMERCIAL', cliente:'CLIENTE', producto:'PRODUCTO', valor:'VALOR_REDIMIDO', notas:'OBSERVACION' },
  pendientes:   { id:'id', distribuidor:'distribuidor', tarea:'tarea', categoria:'categoria', fechaLimite:'fechaLimite', prioridad:'prioridad', estado:'estado', responsable:'responsable', notas:'notas', asignadoPor:'asignadoPor', fechaCreacion:'fechaCreacion' },
  tareasAsignadas: {
    id:'id',
    nombre:'nombre',
    descripcion:'descripcion',
    responsable:'responsable',
    areas:'areas',
    fechaLimite:'fechaLimite',
    estado:'estado',
    asignadoPor:'asignadoPor',
    fechaCreacion:'fechaCreacion',
    fechaFinalizacion:'fechaFinalizacion',
    tiempoValor:'tiempoValor',
    tiempoUnidad:'tiempoUnidad',
    tiempoMinutos:'tiempoMinutos',
    comentarios:'comentarios'
  },
  misTareas: {
    id:'id',
    nombre:'nombre',
    descripcion:'descripcion',
    responsable:'responsable',
    areas:'areas',
    fechaLimite:'fechaLimite',
    estado:'estado',
    asignadoPor:'asignadoPor',
    fechaCreacion:'fechaCreacion',
    fechaFinalizacion:'fechaFinalizacion',
    tiempoValor:'tiempoValor',
    tiempoUnidad:'tiempoUnidad',
    tiempoMinutos:'tiempoMinutos',
    comentarios:'comentarios'
  },
  proyectos:    { id:'id', nombre:'nombre', descripcion:'descripcion', responsable:'responsable', areas:'areas', fechaEntrega:'fechaEntrega', fechaInicio:'fechaInicio', estado:'estado', prioridad:'prioridad', creadoPor:'creadoPor', subtareas:'subtareas', fechaCreacion:'fechaCreacion', fechaFinalizacion:'fechaFinalizacion', tiempoTotalMinutos:'tiempoTotalMinutos', totalSubtareas:'totalSubtareas', correoFinalEnviado:'correoFinalEnviado' },
  subtareasProyectos: { id:'id', proyecto:'proyecto', nombre:'nombre', descripcion:'descripcion', responsable:'responsable', fechaEntrega:'fechaEntrega', fechaInicio:'fechaInicio', estado:'estado', prioridad:'prioridad', areas:'areas', creadoPor:'creadoPor', fechaCreacion:'fechaCreacion', fechaFinalizacion:'fechaFinalizacion', tiempoValor:'tiempoValor', tiempoUnidad:'tiempoUnidad', tiempoMinutos:'tiempoMinutos', comentarios:'comentarios' },
}

// ── FECHAS ── "2026-11-18T05:00:00.000Z" → "2026-11-18" (hora de Colombia)
function limpiarFechaISO(val) {
  if(typeof val !== 'string' || !/^\d{4}-\d{2}-\d{2}T/.test(val)) return val
  const d = new Date(val)
  if(isNaN(d)) return val
  return `${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}-${String(d.getDate()).padStart(2,'0')}`
}
// Google Sheets convirtió nombres como "7 de agosto" en fecha. Se recupera el texto.
const MESES_NOMBRE = ['enero','febrero','marzo','abril','mayo','junio','julio','agosto','septiembre','octubre','noviembre','diciembre']
function recuperarNombre(val) {
  if(typeof val !== 'string' || !/^\d{4}-\d{2}-\d{2}(T|$)/.test(val)) return val
  const d = val.length > 10 ? new Date(val) : new Date(val+'T12:00:00')
  if(isNaN(d)) return val
  return `${d.getDate()} de ${MESES_NOMBRE[d.getMonth()]}`
}
function limpiarFechasObj(o) {
  if(!o || typeof o !== 'object') return o
  const r = {...o}
  Object.keys(r).forEach(k=>{ if(k.startsWith('fecha')) r[k]=limpiarFechaISO(r[k]) })
  return r
}

// ── NORMALIZAR MES ── "MAYO" / "mayo" → "Mayo"
const normMes = m => {
  const s = String(m||'').trim()
  if(!s) return s
  return s.charAt(0).toUpperCase() + s.slice(1).toLowerCase()
}

function toSheetRow(tipo, obj) {
  const map = CAMPOS_MAP[tipo] || {}
  const row = {}
  Object.entries(map).forEach(([appKey, sheetKey]) => {
    let val = obj[appKey]
    if(val === undefined) val = ''
    if(Array.isArray(val)) {
      // Arrays de strings → "a, b, c"
      // Arrays de objetos → JSON string
      if(val.length > 0 && typeof val[0] === 'object') {
        val = JSON.stringify(val)
      } else {
        val = val.join(', ')
      }
    }
    row[sheetKey] = val
  })
  // Para planes: serializar planesItems como texto legible en columna existente
  if(tipo === 'planes' && obj.planesItems && obj.planesItems.length > 0) {
    const resumen = obj.planesItems
      .filter(p=>p.nombre)
      .map(p=>{
        let s = p.nombre
        if(p.tienePago==='Sí' && p.descripcionPago) s += ': '+p.descripcionPago
        if(p.condiciones) s += ' ['+p.condiciones+']'
        return s
      }).join(' | ')
    row['condiciones'] = resumen || row['condiciones']
  }
  return row
}

// ── FIX: fromSheetRow normaliza el mes al leer de Sheets ──
function fromSheetRow(tipo, row) {
  const map = CAMPOS_MAP[tipo] || {}
  const obj = {}
  // Índice case-insensitive para encontrar columnas sin importar capitalización
  const rowCI = {}
  Object.keys(row).forEach(k => { rowCI[k.toLowerCase()] = row[k] })

  Object.entries(map).forEach(([appKey, sheetKey]) => {
    let val = row[sheetKey]
    if(val === undefined) val = rowCI[sheetKey.toLowerCase()]
    // Manejo especial para 'año' / 'ano' / 'Año' / 'year'
    if(val === undefined && appKey === 'anio') {
      val = row['año'] ?? row['Año'] ?? row['ANO'] ?? row['ano'] ?? row['year'] ?? rowCI['año'] ?? rowCI['ano']
    }
    if(val === undefined || val === '') val = appKey === 'anio' ? Number(ANIO_ACTUAL) : ''
    // Normalizar mes: "MAYO" / "mayo" → "Mayo"
    if(appKey === 'mes' && typeof val === 'string' && val.trim()) {
      val = normMes(val)
    }
    if(['anio','inversion','galonesPlan','galones','ventaNeta','monto','metaGalones','metaVenta','valor','tiempoValor','tiempoMinutos','tiempoTotalMinutos','totalSubtareas'].includes(appKey)) {
      val = Number(val) || 0
    }
    // Fechas límite/entrega: Google Sheets las devuelve como "2026-11-18T05:00:00.000Z".
    // Se muestran como fecha simple "2026-11-18" (hora de Colombia).
    if(appKey.startsWith('fecha')) val = limpiarFechaISO(val)
    if((appKey === 'nombre' || appKey === 'proyecto') && ['proyectos','subtareasProyectos','tareasAsignadas','misTareas'].includes(tipo)) val = recuperarNombre(val)
    if(appKey === 'tiposPlan' && typeof val === 'string') {
      val = val.split(',').map(s=>s.trim()).filter(Boolean)
    }
    obj[appKey] = val
  })
  // Para planes: restaurar planesItems desde JSON si existe en la fila
  if(tipo === 'planes') {
    try {
      const pi = row['planesItems'] || rowCI['planesitems']
      if(pi && typeof pi === 'string' && pi.startsWith('[')) {
        obj.planesItems = JSON.parse(pi)
      }
    } catch(e) {}
    // Asegurar valores numéricos en metas
    ;['metaMes1','metaMes2','metaMes3','metaGalonesMes1','metaGalonesMes2','metaGalonesMes3','montoCVC','montoPromotora'].forEach(k=>{
      if(obj[k]!==undefined) obj[k] = obj[k]===''?'':Number(obj[k])||0
    })
  }
  if(tipo === 'proyectos') {
    if(typeof obj.areas === 'string') {
      obj.areas = obj.areas.split(',').map(a=>a.trim()).filter(Boolean)
    }
    try {
      if(typeof obj.subtareas === 'string' && obj.subtareas.trim()) {
        obj.subtareas = JSON.parse(obj.subtareas)
      }
    } catch(e) {
      obj.subtareas = []
    }
    if(!Array.isArray(obj.subtareas)) obj.subtareas = []
  }
  if(!obj.id) obj.id = Date.now() + Math.random()
  return obj
}

// Cuando el Apps Script reinicia los datos (año nuevo), cambia la "época".
// Cada navegador borra su copia local vieja para que no reaparezcan datos borrados.
function revisarEpocaDatos(epoca) {
  if(!epoca) return false
  try {
    if(localStorage.getItem('proli_epoca') === String(epoca)) return false
    const borrar = []
    for(let i=0;i<localStorage.length;i++){
      const k = localStorage.key(i)
      if(k && (k.startsWith('tracker_v3_') || k.startsWith('proli_notif_leidas_'))) borrar.push(k)
    }
    borrar.forEach(k=>localStorage.removeItem(k))
    const habiaEpoca = localStorage.getItem('proli_epoca') !== null || borrar.length>0
    localStorage.setItem('proli_epoca', String(epoca))
    if(habiaEpoca) { window.__proliReiniciando = true; setTimeout(()=>window.location.reload(), 50); return true }
    return false
  } catch { return false }
}

async function cargarDesdeSheets(uid) {
  const cfg = SHEETS_CONFIG[uid]
  if(!cfg?.enabled) return null
  try {
    const readUrl = cfg.spreadsheetId
      ? `${cfg.url}?spreadsheetId=${encodeURIComponent(cfg.spreadsheetId)}`
      : cfg.url
    const res = await fetch(readUrl)
    const json = await res.json()
    if(!json.ok) return null
    if(revisarEpocaDatos(json.epoca)) return null
    const d = json.data
    return {
      inversiones:      (d.inversiones      ||[]).map(r=>fromSheetRow('inversiones',r)),
      ventas:           (d.ventas           ||[]).map(r=>fromSheetRow('ventas',r)),
      presupuestos:     (d.presupuestos || d.presupuesto || d.PRESUPUESTO || []).map(r=>fromSheetRow('presupuestos',r)),
      planes:           (d.planes           ||[]).map(r=>fromSheetRow('planes',r)),
      apoyoCierre:      (d.apoyo_cierre     ||[]).map(r=>fromSheetRow('apoyoCierre',r)),
      redenciones:      (d.redenciones_apoyo||[]).map(r=>fromSheetRow('redenciones',r)),
      gastosPresupuesto:(d.gastos_presupuesto||[]).map(r=>fromSheetRow('gastosPresupuesto',r)),
      pendientes:       (d.pendientes       ||[]).map(r=>fromSheetRow('pendientes',r)),
      tareasAsignadas:  (d.tareas_asignadas || d.TAREAS_ASIGNADAS || d.tareasAsignadas || []).map(r=>fromSheetRow('tareasAsignadas',r)),
      misTareas:         (d.mis_tareas || d.MIS_TAREAS || d.misTareas || []).map(r=>fromSheetRow('misTareas',r)),
      proyectos:         (d.proyectos || d.PROYECTOS || []).map(r=>fromSheetRow('proyectos',r)),
      subtareasProyectos:(d.subtareas_proyectos || d.SUBTAREAS_PROYECTOS || d.subtareasProyectos || []).map(r=>fromSheetRow('subtareasProyectos',r)),
    }
  } catch(e) {
    console.error('Error cargando Sheets:', e)
    return null
  }
}

async function insertarFilaSheets(uid, tipo, item) {
  // Tareas y proyectos: se guardan en el central y sin duplicar.
  if(TIPOS_TAREAS.includes(tipo)) return actualizarFilaSheets('distribucion', tipo, item)
  const cfg = SHEETS_CONFIG[uid]
  if(!cfg?.enabled) return
  const hoja = HOJA_MAP[tipo]
  if(!hoja) return
  const fila = toSheetRow(tipo, item)
  const cb = 'gs_cb_' + Date.now() + '_' + Math.random().toString(36).slice(2)
  return new Promise(resolve => {
    window[cb] = () => { resolve(); delete window[cb] }
    const s = document.createElement('script')
    s.src = cfg.url + '?callback=' + cb + '&data=' + encodeURIComponent(JSON.stringify({
      accion:'agregar_lote',
      hoja,
      filas:[fila],
      spreadsheetId: cfg.spreadsheetId || ''
    }))
    s.onerror = () => resolve()
    s.onload = () => { setTimeout(resolve, 200); s.remove() }
    document.head.appendChild(s)
    setTimeout(resolve, 4000)
  })
}

// Tareas y proyectos viven en UN solo archivo: el central (Distribución).
const TIPOS_TAREAS = ['tareasAsignadas','misTareas','proyectos','subtareasProyectos']

// Actualiza la misma fila por id (o la crea si no existe). Nunca duplica.
async function actualizarFilaSheets(uid, tipo, item) {
  const destino = TIPOS_TAREAS.includes(tipo) ? 'distribucion' : uid
  const cfg = SHEETS_CONFIG[destino]
  if(!cfg?.enabled) return
  const hoja = HOJA_MAP[tipo]
  if(!hoja) return
  const fila = toSheetRow(tipo, item)
  const cb = 'gs_cb_' + Date.now() + '_' + Math.random().toString(36).slice(2)
  return new Promise(resolve => {
    window[cb] = () => { resolve(); delete window[cb] }
    const s = document.createElement('script')
    s.src = cfg.url + '?callback=' + cb + '&data=' + encodeURIComponent(JSON.stringify({
      accion:'actualizar',
      hoja,
      fila,
      spreadsheetId: cfg.spreadsheetId || ''
    }))
    s.onerror = () => resolve()
    s.onload = () => { setTimeout(resolve, 200); s.remove() }
    document.head.appendChild(s)
    setTimeout(resolve, 4000)
  })
}

async function eliminarFilaSheets(uid, tipo, id) {
  // Las copias en archivos personales ya no se usan: solo se borra en el central.
  if(TIPOS_TAREAS.includes(tipo) && uid !== 'distribucion') return
  const cfg = SHEETS_CONFIG[uid]
  if(!cfg?.enabled) return
  const hoja = HOJA_MAP[tipo]
  if(!hoja) return
  const cb = 'gs_cb_' + Date.now() + '_' + Math.random().toString(36).slice(2)
  return new Promise(resolve => {
    window[cb] = () => { resolve(); delete window[cb] }
    const s = document.createElement('script')
    s.src = cfg.url + '?callback=' + cb + '&data=' + encodeURIComponent(JSON.stringify({
      accion:'eliminar',
      hoja,
      id,
      spreadsheetId: cfg.spreadsheetId || ''
    }))
    s.onerror = () => resolve()
    s.onload = () => { setTimeout(resolve, 200); s.remove() }
    document.head.appendChild(s)
    setTimeout(resolve, 4000)
  })
}

async function guardarEnSheets(uid, tipo, items) {
  const cfg = SHEETS_CONFIG[uid]
  if(!cfg?.enabled) return
  const hoja = HOJA_MAP[tipo]
  if(!hoja) return
  const filas = items.map(i=>toSheetRow(tipo, i))
  const enviarScript = (payload) => new Promise(resolve => {
    const cb = 'gs_cb_' + Date.now() + '_' + Math.random().toString(36).slice(2)
    window[cb] = () => { resolve(); delete window[cb] }
    const s = document.createElement('script')
    s.src = cfg.url + '?callback=' + cb + '&data=' + encodeURIComponent(JSON.stringify(payload))
    s.onerror = () => { resolve() }
    s.onload = () => { setTimeout(resolve, 200); s.remove() }
    document.head.appendChild(s)
    setTimeout(resolve, 3000)
  })
  try {
    await enviarScript({ accion:'limpiar', hoja })
    await new Promise(r=>setTimeout(r,800))
    for(let i=0; i<filas.length; i++) {
      await enviarScript({ accion:'agregar_lote', hoja, filas:[filas[i]] })
      await new Promise(r=>setTimeout(r,300))
    }
  } catch(e) {
    console.error('Error guardando en Sheets:', e)
  }
}

const ANIO_ACTUAL = String(new Date().getFullYear())
const MESES = ['Enero','Febrero','Marzo','Abril','Mayo','Junio','Julio','Agosto','Septiembre','Octubre','Noviembre','Diciembre']
const TIPOS_PLAN = ['Prolub respalda','Sell out Prolub respalda','Apoyo directo','Activación','Otro']
const CONCEPTOS = ['Apoyo a la nomina','CVC','Producto/promocion','Evento','Material POP','Digital','Transporte','Otro']
const ESTADOS_PEND = ['Pendiente','En curso','Listo','Cancelado']
const PRIORIDADES = ['Alta','Media','Baja']
const QUARTERS = ['Q1','Q2','Q3','Q4']
const ESTADOS_PLAN = ['Activo','En negociación','Cerrado','Cancelado']
const COLORES = ['#6c63ff','#3dd68c','#ff9f43','#ff5f5f','#06b6d4','#a78bfa','#f59e0b','#10b981','#ec4899','#14b8a6']

function load() {
  try { const d = localStorage.getItem(_currentUserKey); if (d) return JSON.parse(d) } catch {}
  // Arranca vacío (sin datos de ejemplo)
  return {
    inversiones: [], presupuestos: [], ventas: [], planes: [], gastosPresupuesto: [],
    tareasAsignadas: [], misTareas: [], proyectos: [], subtareasProyectos: [], pendientes: [],
    apoyoCierre: [], redenciones: [],
  }
}
function save(d, opts={}) { 
  if(window.__proliReiniciando) return
  try { localStorage.setItem(_currentUserKey, JSON.stringify(d)) } catch {} 
  if(window._sheetsSyncFn) try { window._sheetsSyncFn(d, opts) } catch {}
}

const parseN = v => { if(typeof v==='number') return Math.abs(v); const c=String(v).replace(/[$\s ]/g,'').replace(/\./g,'').replace(',','.'); return parseFloat(c)||0 }
const cop = n => new Intl.NumberFormat('es-CO',{style:'currency',currency:'COP',minimumFractionDigits:0}).format(n||0)
const num = n => new Intl.NumberFormat('es-CO').format(n||0)

const S = {
  card: { background:'var(--bg2)', border:'1px solid var(--border)', borderRadius:'var(--radius)', overflow:'hidden', boxShadow:'0 2px 12px rgba(30,16,64,0.06)' },
  th: { padding:'10px 14px', textAlign:'left', fontSize:11, fontWeight:600, color:'var(--text3)', textTransform:'uppercase', letterSpacing:'0.05em', background:'var(--bg3)', whiteSpace:'nowrap' },
  td: { padding:'10px 14px', fontSize:13, borderTop:'1px solid var(--border)' },
  btn: (bg,color) => ({ background:bg, color, padding:'7px 14px', borderRadius:8, fontWeight:500, fontSize:13, display:'flex', alignItems:'center', gap:6, cursor:'pointer', border:'none', fontFamily:'var(--font)' }),
}

function Badge({ label }) {
  const map = {
    Alta:{bg:'var(--red-soft)',c:'var(--red)'}, Media:{bg:'var(--yellow-soft)',c:'var(--yellow)'}, Baja:{bg:'var(--green-soft)',c:'var(--green)'},
    Activo:{bg:'var(--green-soft)',c:'var(--green)'}, 'En negociación':{bg:'var(--yellow-soft)',c:'var(--yellow)'},
    Cerrado:{bg:'rgba(90,90,114,0.2)',c:'var(--text3)'}, Cancelado:{bg:'var(--red-soft)',c:'var(--red)'},
    'En curso':{bg:'var(--accent-soft)',c:'var(--accent2)'}, Pendiente:{bg:'var(--yellow-soft)',c:'var(--yellow)'},
    Listo:{bg:'var(--green-soft)',c:'var(--green)'},
    Aprobado:{bg:'var(--green-soft)',c:'var(--green)'},
    Pagado:{bg:'var(--accent-soft)',c:'var(--accent2)'},
    Rechazado:{bg:'var(--red-soft)',c:'var(--red)'},
  }
  const s = map[label]||{bg:'var(--bg4)',c:'var(--text2)'}
  return <span style={{background:s.bg,color:s.c,fontSize:11,fontWeight:500,padding:'3px 8px',borderRadius:6,whiteSpace:'nowrap'}}>{label}</span>
}

const KPI_GRADIENTS = [
  'linear-gradient(135deg,#6c3fc4,#a855f7)',
  'linear-gradient(135deg,#0891b2,#22d3ee)',
  'linear-gradient(135deg,#16a25a,#4ade80)',
  'linear-gradient(135deg,#d97706,#fbbf24)',
  'linear-gradient(135deg,#db2777,#f472b6)',
  'linear-gradient(135deg,#e03c3c,#f87171)',
]
let _kpiIdx = 0

function KpiCard({ icon:Icon, label, value, sub, accent, gradient }) {
  const bg = gradient || (accent ? null : KPI_GRADIENTS[0])
  const useGrad = !accent
  return (
    <div style={{
      background: useGrad ? bg : 'var(--bg2)',
      border: useGrad ? 'none' : '1px solid var(--border)',
      borderRadius:'var(--radius)',
      padding:'20px 22px',
      display:'flex',flexDirection:'column',gap:8,
      boxShadow: useGrad ? '0 4px 20px rgba(0,0,0,0.12)' : 'none',
      position:'relative', overflow:'visible', minWidth:0
    }}>
      {useGrad && <div style={{position:'absolute',top:-20,right:-20,width:80,height:80,borderRadius:'50%',background:'rgba(255,255,255,0.08)'}}/>}
      <div style={{display:'flex',alignItems:'center',justifyContent:'space-between'}}>
        <div style={{fontSize:11,fontWeight:600,color:useGrad?'rgba(255,255,255,0.75)':'var(--text2)',textTransform:'uppercase',letterSpacing:'0.06em'}}>{label}</div>
        <div style={{width:32,height:32,borderRadius:8,background:useGrad?'rgba(255,255,255,0.15)':'var(--accent-soft)',display:'flex',alignItems:'center',justifyContent:'center'}}>
          <Icon size={15} color={useGrad?'#fff':accent||'var(--accent)'}/>
        </div>
      </div>
      <div style={{fontSize:22,fontWeight:700,color:useGrad?'#fff':(accent||'var(--text)'),fontFamily:'var(--mono)',letterSpacing:'-0.02em',lineHeight:1.1,wordBreak:'break-all',overflow:'hidden',textOverflow:'ellipsis',whiteSpace:'nowrap'}}>{value}</div>
      {sub&&<div style={{fontSize:11,color:useGrad?'rgba(255,255,255,0.65)':'var(--text3)'}}>{sub}</div>}
    </div>
  )
}

function Modal({ title, onClose, children, wide }) {
  return (
    <div style={{position:'fixed',inset:0,background:'rgba(0,0,0,0.75)',backdropFilter:'blur(4px)',zIndex:100,display:'flex',alignItems:'center',justifyContent:'center',padding:20}}
      onClick={e=>e.target===e.currentTarget&&onClose()}>
      <div style={{background:'var(--bg2)',border:'1px solid var(--border2)',borderRadius:16,width:'100%',maxWidth:wide?780:540,maxHeight:'92vh',overflowY:'auto'}}>
        <div style={{display:'flex',alignItems:'center',justifyContent:'space-between',padding:'18px 24px',borderBottom:'1px solid var(--border)',position:'sticky',top:0,background:'var(--bg2)',zIndex:1}}>
          <h3 style={{fontWeight:600,fontSize:15}}>{title}</h3>
          <button onClick={onClose} style={{background:'var(--bg3)',color:'var(--text2)',border:'none',borderRadius:8,padding:'5px 7px',cursor:'pointer',display:'flex'}}><X size={15}/></button>
        </div>
        <div style={{padding:24}}>{children}</div>
      </div>
    </div>
  )
}

function Field({ label, children, span }) {
  return (
    <div style={{display:'flex',flexDirection:'column',gap:5,gridColumn:span?'1/-1':''}}>
      <label style={{fontSize:11,color:'var(--text2)',fontWeight:500,textTransform:'uppercase',letterSpacing:'0.04em'}}>{label}</label>
      {children}
    </div>
  )
}

function CT({ active, payload, label }) {
  if(!active||!payload?.length) return null
  return <div style={{background:'var(--bg3)',border:'1px solid var(--border2)',borderRadius:10,padding:'10px 14px',fontSize:12}}>
    <p style={{fontWeight:600,marginBottom:4}}>{label}</p>
    {payload.map((p,i)=><p key={i} style={{color:p.color}}>{p.name}: {cop(p.value)}</p>)}
  </div>
}

// ═══════════════════════════════════════════════════════
// DASHBOARD
// ═══════════════════════════════════════════════════════

function Dashboard({ data }) {
  const [filtroMes, setFiltroMes] = useState('')
  const [filtroAnio, setFiltroAnio] = useState(ANIO_ACTUAL)
  const [filtroDist, setFiltroDist] = useState('')
  const [verTodosDist, setVerTodosDist] = useState(false)
  const [tipoActivo, setTipoActivo] = useState('')

  const anios = [...new Set([...data.inversiones.map(i=>i.anio),...data.ventas.map(v=>v.anio)])].sort()
  const todosDistribuidores = [...new Set([...data.inversiones.map(i=>i.distribuidor),...data.ventas.map(v=>v.distribuidor)])].filter(Boolean).sort()

  const invF = data.inversiones.filter(i=>
    (!filtroMes||normMes(i.mes)===normMes(filtroMes))&&
    (!filtroAnio||i.anio===Number(filtroAnio))&&
    (!filtroDist||i.distribuidor===filtroDist)
  )

  const ventF = data.ventas.filter(v=>
    (!filtroMes||normMes(v.mes)===normMes(filtroMes))&&
    (!filtroAnio||v.anio===Number(filtroAnio))&&
    (!filtroDist||v.distribuidor===filtroDist)
  )

  const presF = data.presupuestos.filter(p=>
    (!filtroMes||normMes(p.mes)===normMes(filtroMes))&&
    (!filtroAnio||p.anio===Number(filtroAnio))
  )

  const totalInv = invF.reduce((s,i)=>s+(i.inversion||0),0)
  const totalVenta = ventF.reduce((s,v)=>s+(v.ventaNeta||0),0)
  const totalGalones = ventF.reduce((s,v)=>s+(v.galones||0),0)
  const totalPres = presF.reduce((s,p)=>s+(p.monto||0),0)
  const roiPct = totalVenta>0 ? (totalInv/totalVenta)*100 : 0

  const porMes = MESES.map(m=>({
    name:m.slice(0,3),
    invertido:data.inversiones.filter(i=>normMes(i.mes)===m&&(!filtroAnio||i.anio===Number(filtroAnio))&&(!filtroDist||i.distribuidor===filtroDist)).reduce((s,i)=>s+(i.inversion||0),0),
    venta:data.ventas.filter(v=>normMes(v.mes)===m&&(!filtroAnio||v.anio===Number(filtroAnio))&&(!filtroDist||v.distribuidor===filtroDist)).reduce((s,v)=>s+(v.ventaNeta||0),0),
    presupuesto:data.presupuestos.filter(p=>normMes(p.mes)===m&&(!filtroAnio||p.anio===Number(filtroAnio))).reduce((s,p)=>s+(p.monto||0),0),
  })).filter(m=>m.invertido>0||m.venta>0||m.presupuesto>0)

  const porTipoCompleto = [...new Set(invF.map(i=>i.tipoPlan).filter(Boolean))]
    .map(t=>({
      name:t,
      value:invF.filter(i=>i.tipoPlan===t).reduce((s,i)=>s+(i.inversion||0),0)
    }))
    .filter(x=>x.value>0)
    .sort((a,b)=>b.value-a.value)

  const top6 = porTipoCompleto.slice(0,6)
  const otros = porTipoCompleto.slice(6).reduce((s,x)=>s+x.value,0)
  const donutData = [
    ...top6,
    ...(otros>0?[{name:'Otros',value:otros}]:[])
  ].map((x,i)=>({...x,color:COLORES[i%COLORES.length]}))

  const distLista = [...new Set([...invF.map(i=>i.distribuidor),...ventF.map(v=>v.distribuidor)])].filter(Boolean)
  const porDist = distLista.map(d=>{
    const inv = invF.filter(i=>i.distribuidor===d).reduce((s,i)=>s+(i.inversion||0),0)
    const venta = ventF.filter(v=>v.distribuidor===d).reduce((s,v)=>s+(v.ventaNeta||0),0)
    const galones = ventF.filter(v=>v.distribuidor===d).reduce((s,v)=>s+(v.galones||0),0)
    return {
      name:d,
      inv,
      venta,
      galones,
      peso:venta>0?(inv/venta)*100:0,
      participacion:totalInv>0?(inv/totalInv)*100:0
    }
  }).sort((a,b)=>b.inv-a.inv)

  const topDist = verTodosDist ? porDist : porDist.slice(0,10)

  const topTipos = porTipoCompleto.slice(0,8).map(x=>({
    ...x,
    pct:totalInv>0?(x.value/totalInv)*100:0
  }))

  const topDistribuidoresTipo = tipoActivo
    ? [...new Set(invF.filter(i=>i.tipoPlan===tipoActivo).map(i=>i.distribuidor).filter(Boolean))]
        .map(d=>({
          name:d,
          value:invF.filter(i=>i.tipoPlan===tipoActivo&&i.distribuidor===d).reduce((s,i)=>s+(i.inversion||0),0)
        }))
        .sort((a,b)=>b.value-a.value)
        .slice(0,5)
    : []

  const top1 = porDist[0]
  const top3Pct = totalInv>0 ? porDist.slice(0,3).reduce((s,d)=>s+d.inv,0)/totalInv*100 : 0
  const principalTipo = porTipoCompleto[0]

  const alerta = porDist
    .filter(d=>d.inv>0)
    .sort((a,b)=>{
      const scoreA = a.venta===0 ? 9999 : a.peso
      const scoreB = b.venta===0 ? 9999 : b.peso
      return scoreB-scoreA
    })[0]

  const insightAlerta = !alerta
    ? 'No hay suficientes datos para generar una alerta.'
    : alerta.venta===0
      ? `${alerta.name} registra ${cop(alerta.inv)} de inversión y actualmente no tiene venta neta asociada en el filtro seleccionado.`
      : `${alerta.name} presenta la relación inversión/venta más alta del período: ${alerta.peso.toFixed(1)}%.`

  return (
    <div style={{display:'flex',flexDirection:'column',gap:20}}>
      <div style={{display:'flex',gap:10,alignItems:'center',flexWrap:'wrap'}}>
        <select value={filtroAnio} onChange={e=>setFiltroAnio(e.target.value)} style={{width:110}}>
          <option value="">Todos los años</option>
          {anios.map(a=><option key={a}>{a}</option>)}
        </select>

        <select value={filtroMes} onChange={e=>setFiltroMes(e.target.value)} style={{width:150}}>
          <option value="">Todos los meses</option>
          {MESES.map(m=><option key={m}>{m}</option>)}
        </select>

        <select value={filtroDist} onChange={e=>setFiltroDist(e.target.value)} style={{width:240}}>
          <option value="">Todos los distribuidores</option>
          {todosDistribuidores.map(d=><option key={d}>{d}</option>)}
        </select>

        {(filtroMes||filtroAnio!==ANIO_ACTUAL||filtroDist)&&(
          <button onClick={()=>{setFiltroMes('');setFiltroAnio(ANIO_ACTUAL);setFiltroDist('')}} style={{...S.btn('var(--bg3)','var(--text2)'),fontSize:12,padding:'5px 12px'}}>
            Limpiar filtros
          </button>
        )}

        {filtroDist&&(
          <span style={{fontSize:12,background:'var(--accent-soft)',color:'var(--accent2)',padding:'4px 12px',borderRadius:20,border:'1px solid rgba(108,99,255,0.2)'}}>
            📍 {filtroDist}
          </span>
        )}
      </div>

      <div style={{display:'grid',gridTemplateColumns:'repeat(auto-fit,minmax(175px,1fr))',gap:13}}>
        <KpiCard icon={TrendingUp} label="Total invertido" value={cop(totalInv)} sub={`${invF.length} registros`} accent="var(--accent2)"/>
        <KpiCard icon={DollarSign} label="Presupuesto" value={cop(totalPres)} sub={totalPres>0?`${((totalInv/totalPres)*100).toFixed(1)}% ejecutado`:'Sin presupuesto'}/>
        <KpiCard icon={ShoppingCart} label="Venta neta" value={cop(totalVenta)} sub={`${num(totalGalones)} galones`} accent="var(--green)"/>
        <KpiCard icon={BarChart2} label="Inversión / Venta" value={`${roiPct.toFixed(1)}%`} sub="Peso inversión sobre venta" accent={roiPct>15?'var(--red)':roiPct>10?'var(--yellow)':'var(--green)'}/>
        {filtroDist&&totalGalones>0&&<KpiCard icon={DollarSign} label="Precio prom/galón" value={cop(totalVenta/totalGalones)} accent="var(--orange)"/>}
      </div>

      <div style={{display:'grid',gridTemplateColumns:'1.35fr 1fr',gap:16}}>
        <div style={{...S.card,padding:20}}>
          <h4 style={{fontSize:11,fontWeight:600,color:'var(--text2)',textTransform:'uppercase',letterSpacing:'0.05em',marginBottom:14}}>
            {filtroDist ? `Inversión por mes — ${filtroDist.split(' ')[0]}` : 'Inversión vs Venta Neta por mes'}
          </h4>
          <ResponsiveContainer width="100%" height={220}>
            <BarChart data={porMes} barGap={3}>
              <XAxis dataKey="name" tick={{fill:'var(--text3)',fontSize:11}} axisLine={false} tickLine={false}/>
              <YAxis tickFormatter={v=>`${(v/1000000).toFixed(0)}M`} tick={{fill:'var(--text3)',fontSize:10}} axisLine={false} tickLine={false}/>
              <Tooltip content={<CT/>}/>
              <Bar dataKey="venta" name="Venta neta" fill="var(--green)" radius={[4,4,0,0]} opacity={0.75}/>
              <Bar dataKey="invertido" name="Inversión" fill="var(--accent)" radius={[4,4,0,0]}/>
              <Bar dataKey="presupuesto" name="Presupuesto" fill="var(--bg4)" radius={[4,4,0,0]}/>
            </BarChart>
          </ResponsiveContainer>
        </div>

        <div style={{...S.card,padding:20}}>
          <div style={{display:'flex',justifyContent:'space-between',alignItems:'center',marginBottom:12}}>
            <div>
              <h4 style={{fontSize:11,fontWeight:600,color:'var(--text2)',textTransform:'uppercase',letterSpacing:'0.05em',margin:0}}>
                Inversión por tipo de plan
              </h4>
              <div style={{fontSize:10,color:'var(--text3)',marginTop:3}}>Top 6 + Otros</div>
            </div>
          </div>

          <div style={{display:'grid',gridTemplateColumns:'1fr 1.15fr',gap:10,alignItems:'center'}}>
            <div style={{position:'relative'}}>
              {donutData.length===0 ? (
                <div style={{height:220,display:'flex',alignItems:'center',justifyContent:'center',color:'var(--text3)',fontSize:13}}>
                  Sin inversiones en el período
                </div>
              ) : (
                <>
                  <ResponsiveContainer width="100%" height={220}>
                    <PieChart>
                      <Pie data={donutData} cx="50%" cy="50%" innerRadius={62} outerRadius={92} dataKey="value" nameKey="name" paddingAngle={2}>
                        {donutData.map((t,i)=><Cell key={i} fill={t.color}/>)}
                      </Pie>
                      <Tooltip formatter={(v,n)=>[cop(v),n]} contentStyle={{background:'var(--bg3)',border:'1px solid var(--border2)',borderRadius:10,fontSize:11}}/>
                    </PieChart>
                  </ResponsiveContainer>
                  <div style={{position:'absolute',inset:0,display:'flex',alignItems:'center',justifyContent:'center',pointerEvents:'none'}}>
                    <div style={{textAlign:'center'}}>
                      <div style={{fontSize:9,color:'var(--text3)',textTransform:'uppercase',letterSpacing:'.05em'}}>Total invertido</div>
                      <div style={{fontSize:15,fontWeight:800,color:'var(--text)'}}>{cop(totalInv)}</div>
                    </div>
                  </div>
                </>
              )}
            </div>

            <div style={{display:'flex',flexDirection:'column',gap:8}}>
              {donutData.map((t,i)=>(
                <div key={t.name} style={{display:'grid',gridTemplateColumns:'22px 1fr auto',gap:8,alignItems:'center'}}>
                  <div style={{width:18,height:18,borderRadius:6,background:t.color,color:'#fff',display:'flex',alignItems:'center',justifyContent:'center',fontSize:10,fontWeight:800}}>
                    {i+1}
                  </div>
                  <div style={{minWidth:0}}>
                    <div style={{fontSize:11,fontWeight:700,color:'var(--text)',whiteSpace:'nowrap',overflow:'hidden',textOverflow:'ellipsis'}}>{t.name}</div>
                    <div style={{fontSize:10,color:'var(--text3)'}}>{totalInv>0?((t.value/totalInv)*100).toFixed(1):0}%</div>
                  </div>
                  <div style={{fontSize:11,fontFamily:'var(--mono)',fontWeight:700,color:'var(--accent2)'}}>{cop(t.value)}</div>
                </div>
              ))}
            </div>
          </div>
        </div>
      </div>

      <div style={S.card}>
        <div style={{padding:'14px 18px',borderBottom:'1px solid var(--border)',display:'flex',justifyContent:'space-between',alignItems:'center',gap:10,flexWrap:'wrap'}}>
          <div>
            <h4 style={{fontSize:11,fontWeight:600,color:'var(--text2)',textTransform:'uppercase',letterSpacing:'0.05em',margin:0}}>
              ¿Con quién estamos invirtiendo?
            </h4>
            <div style={{fontSize:10,color:'var(--text3)',marginTop:3}}>Ranking ordenado de mayor a menor inversión</div>
          </div>
          {porDist.length>10&&(
            <button onClick={()=>setVerTodosDist(v=>!v)} style={{...S.btn('var(--accent-soft)','var(--accent2)'),fontSize:11,padding:'5px 10px'}}>
              {verTodosDist?'Ver Top 10':'Ver todos'}
            </button>
          )}
        </div>

        <div style={{padding:'8px 18px 14px',display:'flex',flexDirection:'column',gap:8}}>
          {topDist.map((d,i)=>(
            <div key={d.name}
              onClick={()=>setFiltroDist(d.name)}
              style={{display:'grid',gridTemplateColumns:'38px minmax(180px,1.4fr) 120px 120px 90px 1fr',gap:12,alignItems:'center',padding:'10px 12px',border:'1px solid var(--border)',borderRadius:12,cursor:'pointer',background:filtroDist===d.name?'rgba(108,99,255,.07)':'var(--bg2)',transition:'all .15s ease'}}
            >
              <div style={{fontWeight:800,fontSize:14,color:i<3?'var(--accent2)':'var(--text3)'}}>
                {i===0?'🥇':i===1?'🥈':i===2?'🥉':'#'+(i+1)}
              </div>
              <div style={{fontSize:12,fontWeight:700,color:'var(--text)',whiteSpace:'nowrap',overflow:'hidden',textOverflow:'ellipsis'}}>{d.name}</div>
              <div style={{fontSize:11,fontFamily:'var(--mono)',fontWeight:700,color:'var(--accent2)'}}>{cop(d.inv)}</div>
              <div style={{fontSize:11,fontFamily:'var(--mono)',color:'var(--green)'}}>{cop(d.venta)}</div>
              <div style={{fontSize:11,fontWeight:700,color:d.peso>15?'var(--red)':d.peso>10?'var(--yellow)':'var(--green)'}}>{d.peso.toFixed(1)}%</div>
              <div style={{display:'flex',alignItems:'center',gap:8}}>
                <div style={{flex:1,height:7,background:'var(--bg4)',borderRadius:6,overflow:'hidden'}}>
                  <div style={{height:'100%',width:Math.min(d.participacion,100)+'%',background:'var(--accent)',borderRadius:6,transition:'width .35s ease'}}/>
                </div>
                <span style={{fontSize:10,color:'var(--text3)',minWidth:42,textAlign:'right'}}>{d.participacion.toFixed(1)}%</span>
              </div>
            </div>
          ))}
        </div>
      </div>

      <div style={{...S.card,padding:20}}>
        <div style={{display:'flex',justifyContent:'space-between',alignItems:'center',gap:10,marginBottom:14,flexWrap:'wrap'}}>
          <div>
            <h4 style={{fontSize:11,fontWeight:600,color:'var(--text2)',textTransform:'uppercase',letterSpacing:'0.05em',margin:0}}>
              ¿Dónde estamos invirtiendo?
            </h4>
            <div style={{fontSize:10,color:'var(--text3)',marginTop:3}}>Top 8 tipos de inversión · clic para ver principales distribuidores</div>
          </div>
        </div>

        <div style={{display:'flex',flexDirection:'column',gap:12}}>
          {topTipos.map((t,i)=>(
            <div key={t.name}>
              <button
                onClick={()=>setTipoActivo(tipoActivo===t.name?'':t.name)}
                style={{width:'100%',background:'transparent',border:'none',padding:0,cursor:'pointer',textAlign:'left',fontFamily:'var(--font)'}}
              >
                <div style={{display:'grid',gridTemplateColumns:'220px 1fr 120px 65px',gap:12,alignItems:'center'}}>
                  <div style={{fontSize:12,fontWeight:700,color:tipoActivo===t.name?'var(--accent2)':'var(--text)'}}>{i+1}. {t.name}</div>
                  <div style={{height:11,background:'var(--bg4)',borderRadius:8,overflow:'hidden'}}>
                    <div style={{height:'100%',width:Math.min(t.pct,100)+'%',background:'linear-gradient(90deg,var(--accent),#a855f7)',borderRadius:8,transition:'width .4s ease'}}/>
                  </div>
                  <div style={{fontSize:11,fontFamily:'var(--mono)',fontWeight:700,color:'var(--accent2)',textAlign:'right'}}>{cop(t.value)}</div>
                  <div style={{fontSize:11,fontWeight:700,color:'var(--text2)',textAlign:'right'}}>{t.pct.toFixed(1)}%</div>
                </div>
              </button>

              {tipoActivo===t.name&&(
                <div style={{marginTop:10,marginLeft:232,padding:'12px 14px',border:'1px solid var(--border)',borderRadius:12,background:'var(--bg3)'}}>
                  <div style={{fontSize:11,fontWeight:800,color:'var(--text)',marginBottom:8}}>Principales distribuidores en {t.name}</div>
                  <div style={{display:'flex',flexDirection:'column',gap:6}}>
                    {topDistribuidoresTipo.map((d,idx)=>(
                      <div key={d.name} style={{display:'flex',justifyContent:'space-between',gap:12,fontSize:11}}>
                        <span style={{color:'var(--text2)'}}>{idx+1}. {d.name}</span>
                        <strong style={{color:'var(--accent2)',fontFamily:'var(--mono)'}}>{cop(d.value)}</strong>
                      </div>
                    ))}
                  </div>
                </div>
              )}
            </div>
          ))}
        </div>
      </div>

      <div style={{...S.card,padding:20}}>
        <div style={{display:'flex',alignItems:'center',gap:12,marginBottom:16}}>
          <div style={{width:44,height:44,borderRadius:12,overflow:'hidden',background:'#fff',boxShadow:'0 4px 14px rgba(108,63,196,.18)'}}>
            <img src="/proli-mascota.png" onError={e=>{e.currentTarget.onerror=null;e.currentTarget.src="/pwa-512x512.png"}} alt="Proli" style={{width:'100%',height:'100%',objectFit:'cover'}}/>
          </div>
          <div>
            <h4 style={{fontSize:14,fontWeight:800,color:'var(--text)',margin:0}}>✨ Proli analizó tus datos</h4>
            <div style={{fontSize:11,color:'var(--text3)',marginTop:3}}>Estos son los principales hallazgos del período seleccionado.</div>
          </div>
        </div>

        <div style={{display:'grid',gridTemplateColumns:'repeat(4,minmax(0,1fr))',gap:12}}>
          <div style={{padding:14,border:'1px solid var(--border)',borderRadius:14,background:'rgba(168,85,247,.05)'}}>
            <div style={{fontSize:11,fontWeight:800,color:'var(--accent2)',marginBottom:6}}>🏆 Mayor inversión</div>
            <div style={{fontSize:12,fontWeight:700,color:'var(--text)'}}>{top1?`${top1.name} lidera la inversión`:'Sin datos suficientes'}</div>
            {top1&&<div style={{fontSize:11,color:'var(--text3)',marginTop:5}}>{cop(top1.inv)} · {top1.participacion.toFixed(1)}% del total</div>}
          </div>

          <div style={{padding:14,border:'1px solid var(--border)',borderRadius:14,background:'rgba(6,182,212,.05)'}}>
            <div style={{fontSize:11,fontWeight:800,color:'#0891b2',marginBottom:6}}>🎯 Principal destino</div>
            <div style={{fontSize:12,fontWeight:700,color:'var(--text)'}}>{principalTipo?`${principalTipo.name} es el principal destino`:'Sin datos suficientes'}</div>
            {principalTipo&&<div style={{fontSize:11,color:'var(--text3)',marginTop:5}}>Representa {totalInv>0?((principalTipo.value/totalInv)*100).toFixed(1):0}% de la inversión</div>}
          </div>

          <div style={{padding:14,border:'1px solid var(--border)',borderRadius:14,background:'rgba(16,185,129,.05)'}}>
            <div style={{fontSize:11,fontWeight:800,color:'var(--green)',marginBottom:6}}>📊 Concentración</div>
            <div style={{fontSize:12,fontWeight:700,color:'var(--text)'}}>Top 3 distribuidores</div>
            <div style={{fontSize:11,color:'var(--text3)',marginTop:5}}>Concentran {top3Pct.toFixed(1)}% de la inversión total.</div>
          </div>

          <div style={{padding:14,border:'1px solid var(--border)',borderRadius:14,background:'rgba(245,158,11,.06)'}}>
            <div style={{fontSize:11,fontWeight:800,color:'var(--orange)',marginBottom:6}}>⚠️ Para revisar</div>
            <div style={{fontSize:11,color:'var(--text2)',lineHeight:1.45}}>{insightAlerta}</div>
          </div>
        </div>
      </div>
    </div>
  )
}

function Inversiones({ data, setData }) {
  const [filtroMes, setFiltroMes] = useState('')
  const [filtroAnio, setFiltroAnio] = useState('')
  const [filtroDist, setFiltroDist] = useState('')
  const [busqueda, setBusqueda] = useState('')
  const [seleccionados, setSeleccionados] = useState(new Set())
  const [editCell, setEditCell] = useState(null)
  const [editVal, setEditVal] = useState('')
  const inputRef = useRef(null)

  const COLS = [
    {key:'fecha',        label:'Fecha',        w:100},
    {key:'anio',         label:'Año',          w:55},
    {key:'mes',          label:'Mes',          w:90},
    {key:'distribuidor', label:'Distribuidor', w:200},
    {key:'tipoPlan',     label:'Tipo Plan',    w:150},
    {key:'concepto',     label:'Concepto',     w:130},
    {key:'inversion',    label:'Inversión',    w:130},
    {key:'galonesPlan',  label:'Gal. Plan',    w:75},
    {key:'notas',        label:'Notas',        w:150},
  ]

  const anios = [...new Set(data.inversiones.map(i=>i.anio))].sort()
  const distribuidores = [...new Set(data.inversiones.map(i=>i.distribuidor))].sort()

  // FIX: usa normMes para comparar meses independiente de capitalización
  const lista = data.inversiones.filter(i=>
    (!filtroMes||normMes(i.mes)===normMes(filtroMes)) &&
    (!filtroAnio||i.anio===Number(filtroAnio)) &&
    (!filtroDist||i.distribuidor===filtroDist) &&
    (!busqueda||Object.values(i).some(v=>String(v||'').toLowerCase().includes(busqueda.toLowerCase())))
  ).sort((a,b)=>{
    const mi=MESES.indexOf(normMes(a.mes)), mj=MESES.indexOf(normMes(b.mes))
    return mi!==mj ? mi-mj : String(a.distribuidor||'').localeCompare(String(b.distribuidor||''))
  })

  const totalFiltrado = lista.reduce((s,i)=>s+(Number(i.inversion)||0),0)

  // FIX: presMes usa normMes para encontrar el presupuesto aunque venga en mayúsculas de Sheets
  const presMes = filtroMes
    ? data.presupuestos.filter(p=>normMes(p.mes)===normMes(filtroMes)&&(!filtroAnio||p.anio===Number(filtroAnio))).reduce((s,p)=>s+(Number(p.monto)||0),0)
    : 0

  const toggleTodos = () => setSeleccionados(prev=>prev.size===lista.length&&lista.length>0?new Set():new Set(lista.map(i=>i.id)))
  const eliminarSel = () => {
    if(!seleccionados.size||!confirm('¿Eliminar '+seleccionados.size+' registros?')) return
    const nd={...data,inversiones:data.inversiones.filter(i=>!seleccionados.has(i.id))}
    setData(nd);save(nd);setSeleccionados(new Set())
  }

  const startEdit = (id,field,val) => {
    setEditCell({id,field});setEditVal(String(val||''))
    setTimeout(()=>inputRef.current?.focus(),20)
  }

  // FIX: commitEdit ahora sincroniza la fila editada a Sheets
  const commitEdit = () => {
    if(!editCell) return
    const {id,field}=editCell
    const inversiones=data.inversiones.map(i=>{
      if(i.id!==id) return i
      const val=(field==='inversion'||field==='galonesPlan'||field==='anio')?(Number(editVal)||0):editVal
      return {...i,[field]:val}
    })
    const nd={...data,inversiones}
    setData(nd)
    save(nd)
    // Sincronizar fila editada a Sheets: eliminar la vieja e insertar la actualizada
    const filaActualizada = inversiones.find(i=>i.id===id)
    if(filaActualizada && window._sheetsSyncFn) {
      window._sheetsSyncFn(nd, {eliminar:id, tipo:'inversiones'})
      setTimeout(()=>{
        window._sheetsSyncFn(nd, {insertar:filaActualizada, tipo:'inversiones'})
      }, 600)
    }
    setEditCell(null)
  }

  const onKD = e => {
    if(e.key==='Enter'){commitEdit();e.preventDefault()}
    if(e.key==='Escape') setEditCell(null)
    if(e.key==='Tab'){commitEdit();e.preventDefault()}
  }

  const addFila = () => {
    const n={id:Date.now(),fecha:'',anio:Number(ANIO_ACTUAL),mes:'',distribuidor:'',tipoPlan:'',concepto:'',inversion:0,galonesPlan:'',notas:''}
    const nd={...data,inversiones:[...data.inversiones,n]};setData(nd);save(nd)
    setTimeout(()=>startEdit(n.id,'distribuidor',''),60)
  }

  const handlePaste = e => {
    const text=e.clipboardData.getData('text')
    if(!text.includes('\t')&&!text.includes('\n')) return
    e.preventDefault()
    const rows=text.trim().split('\n').map(r=>r.split('\t'))
    const nuevas=rows.filter(r=>r.length>=2&&(r[0]||r[3])).map((r,i)=>({
      id:Date.now()+i, fecha:r[0]||'', anio:Number(r[1])||Number(ANIO_ACTUAL), mes:normMes(r[2]||''),
      distribuidor:r[3]||'', tipoPlan:r[4]||'', concepto:r[5]||'',
      inversion:parseN(r[6]||0), galonesPlan:r[7]?parseN(r[7]):'', notas:r[8]||''
    })).filter(r=>r.distribuidor||r.mes)
    if(nuevas.length){
      const nd={...data,inversiones:[...data.inversiones,...nuevas]};setData(nd);save(nd)
      alert('✅ '+nuevas.length+' filas pegadas')
    }
  }

  const celda = (id,field) => ({
    padding:'6px 10px', fontSize:12,
    borderTop:'1px solid var(--border)', borderRight:'1px solid var(--border)',
    cursor:'cell', whiteSpace:'nowrap', overflow:'hidden', maxWidth:220,
    background: editCell?.id===id&&editCell?.field===field ? 'rgba(108,99,255,0.18)' : seleccionados.has(id) ? 'rgba(108,99,255,0.07)' : 'transparent',
    outline: editCell?.id===id&&editCell?.field===field ? '2px solid var(--accent)' : 'none',
    outlineOffset:'-1px',
  })

  return (
    <div style={{display:'flex',flexDirection:'column',gap:14}}>
      <div style={{display:'flex',gap:8,flexWrap:'wrap',alignItems:'center'}}>
        <div style={{position:'relative',display:'flex',alignItems:'center'}}>
          <Search size={14} style={{position:'absolute',left:10,color:'var(--text3)',pointerEvents:'none'}}/>
          <input value={busqueda} onChange={e=>setBusqueda(e.target.value)} placeholder="Buscar..." style={{paddingLeft:32,width:190,fontSize:13}}/>
        </div>
        <select value={filtroAnio} onChange={e=>setFiltroAnio(e.target.value)} style={{width:95}}>
          <option value="">Año</option>{anios.map(a=><option key={a}>{a}</option>)}
        </select>
        <select value={filtroMes} onChange={e=>setFiltroMes(e.target.value)} style={{width:130}}>
          <option value="">Todos los meses</option>{MESES.map(m=><option key={m}>{m}</option>)}
        </select>
        <select value={filtroDist} onChange={e=>setFiltroDist(e.target.value)} style={{width:200}}>
          <option value="">Todos los distribuidores</option>{distribuidores.map(d=><option key={d}>{d}</option>)}
        </select>
        {(filtroMes||filtroAnio||filtroDist||busqueda)&&
          <button onClick={()=>{setFiltroMes('');setFiltroAnio('');setFiltroDist('');setBusqueda('')}} style={{...S.btn('var(--bg3)','var(--text2)'),padding:'5px 10px',fontSize:12}}>✕ Limpiar</button>}
        <div style={{marginLeft:'auto',display:'flex',gap:8}}>
          {seleccionados.size>0&&(
            <button onClick={eliminarSel} style={{...S.btn('var(--red-soft)','var(--red)'),fontSize:12}}>
              <Trash2 size={13}/> Eliminar {seleccionados.size}
            </button>
          )}
          <button onClick={addFila} style={{...S.btn('var(--green-soft)','var(--green)'),fontSize:12,border:'1px solid rgba(61,214,140,0.2)'}}>
            <PlusCircle size={14}/> Añadir fila
          </button>
        </div>
      </div>

      {filtroMes&&(
        <div style={{display:'grid',gridTemplateColumns:'repeat(4,1fr)',gap:10}}>
          <KpiCard icon={TrendingUp} label={'Invertido — '+filtroMes} value={cop(totalFiltrado)} sub={lista.length+' registros'} accent="var(--accent2)"/>
          <KpiCard icon={DollarSign} label="Presupuesto del mes" value={cop(presMes)}/>
          <KpiCard icon={BarChart2} label="% Ejecutado" value={presMes>0?((totalFiltrado/presMes)*100).toFixed(1)+'%':'—'} accent={presMes>0&&totalFiltrado/presMes>=1?'var(--red)':'var(--green)'}/>
          <KpiCard icon={DollarSign} label={presMes-totalFiltrado>=0?'Disponible':'Excedido'} value={cop(Math.abs(presMes-totalFiltrado))} accent={presMes-totalFiltrado>=0?'var(--green)':'var(--red)'}/>
        </div>
      )}

      <div style={{fontSize:11,color:'var(--text3)',display:'flex',gap:20,flexWrap:'wrap'}}>
        <span>💡 Clic en celda para editar · Enter confirma · Tab siguiente</span>
        <span>📋 Ctrl+V para pegar desde Excel (mismo orden de columnas)</span>
        <span>☑️ Checkbox para seleccionar y eliminar en bloque</span>
      </div>

      <div style={{...S.card,overflowX:'auto'}} onPaste={handlePaste}>
        <table style={{borderCollapse:'collapse',tableLayout:'fixed',minWidth:'100%'}}>
          <thead>
            <tr style={{background:'var(--bg3)'}}>
              <th style={{...S.th,width:36,textAlign:'center',padding:'8px 6px'}}>
                <input type="checkbox" checked={seleccionados.size===lista.length&&lista.length>0} onChange={toggleTodos} style={{cursor:'pointer',width:14,height:14,accentColor:'var(--accent)'}}/>
              </th>
              <th style={{...S.th,width:36,padding:'8px 4px',textAlign:'center',fontSize:10}}>#</th>
              {COLS.map(c=><th key={c.key} style={{...S.th,width:c.w}}>{c.label}</th>)}
            </tr>
          </thead>
          <tbody>
            {lista.length===0&&(
              <tr><td colSpan={COLS.length+2} style={{padding:48,textAlign:'center',color:'var(--text3)',fontSize:13}}>
                No hay inversiones. Usa <strong>Añadir fila</strong>, importa tu Excel, o pega con <strong>Ctrl+V</strong>.
              </td></tr>
            )}
            {lista.map((inv,idx)=>(
              <tr key={inv.id} style={{background:seleccionados.has(inv.id)?'rgba(108,99,255,0.06)':'transparent'}}>
                <td style={{padding:'6px',textAlign:'center',borderTop:'1px solid var(--border)',borderRight:'1px solid var(--border)'}} onClick={e=>e.stopPropagation()}>
                  <input type="checkbox" checked={seleccionados.has(inv.id)} onChange={()=>{setSeleccionados(prev=>{const n=new Set(prev);n.has(inv.id)?n.delete(inv.id):n.add(inv.id);return n})}} style={{cursor:'pointer',width:14,height:14,accentColor:'var(--accent)'}}/>
                </td>
                <td style={{padding:'6px 4px',textAlign:'center',fontSize:10,color:'var(--text3)',borderTop:'1px solid var(--border)',borderRight:'1px solid var(--border)'}}>{idx+1}</td>
                {COLS.map(col=>(
                  <td key={col.key} style={celda(inv.id,col.key)} onClick={()=>startEdit(inv.id,col.key,inv[col.key])}>
                    {editCell?.id===inv.id&&editCell?.field===col.key ? (
                      col.key==='mes'?(
                        <select value={editVal} onChange={e=>setEditVal(e.target.value)} onBlur={()=>commitEdit()} ref={inputRef} autoFocus
                          style={{background:'var(--bg2)',color:'var(--text)',border:'1px solid var(--accent)',borderRadius:4,fontSize:12,width:'100%',fontFamily:'var(--font)',padding:'2px'}}>
                          <option value="">— Selecciona mes —</option>{MESES.map(m=><option key={m} value={m}>{m}</option>)}
                        </select>
                      ):col.key==='concepto'?(
                        <select value={editVal} onChange={e=>setEditVal(e.target.value)} onBlur={commitEdit} onKeyDown={onKD} ref={inputRef}
                          style={{background:'transparent',color:'var(--text)',border:'none',outline:'none',fontSize:12,width:'100%',fontFamily:'var(--font)'}}>
                          {CONCEPTOS.map(c=><option key={c}>{c}</option>)}
                        </select>
                      ):(
                        <input ref={inputRef} value={editVal} onChange={e=>setEditVal(e.target.value)} onBlur={commitEdit} onKeyDown={onKD}
                          type={col.key==='inversion'||col.key==='galonesPlan'||col.key==='anio'?'number':'text'}
                          style={{background:'transparent',color:'var(--text)',border:'none',outline:'none',fontSize:12,width:'100%',fontFamily:col.key==='inversion'?'var(--mono)':'var(--font)'}}/>
                      )
                    ):(
                      <span style={{color:col.key==='distribuidor'?'var(--text)':'var(--text2)',fontFamily:col.key==='inversion'?'var(--mono)':'inherit'}}>
                        {col.key==='inversion'?cop(Number(inv[col.key])||0):(inv[col.key]||'')}
                      </span>
                    )}
                  </td>
                ))}
              </tr>
            ))}
            {lista.length>0&&(
              <tr style={{background:'var(--bg3)',borderTop:'2px solid var(--border2)'}}>
                <td colSpan={2} style={{padding:'8px 10px'}}/>
                <td colSpan={5} style={{padding:'8px 12px',fontWeight:700,fontSize:12,color:'var(--text2)'}}>
                  TOTAL {filtroMes&&'— '+filtroMes} · {lista.length} registros {seleccionados.size>0&&'· '+seleccionados.size+' seleccionados'}
                </td>
                <td style={{padding:'8px 12px',fontFamily:'var(--mono)',fontWeight:700,fontSize:13,color:'var(--accent2)'}}>{cop(totalFiltrado)}</td>
                <td colSpan={2} style={{padding:'8px 10px'}}/>
              </tr>
            )}
          </tbody>
        </table>
      </div>
    </div>
  )
}


// ═══════════════════════════════════════════════════════
// PRESUPUESTO — con filtro de mes corregido (normMes)
// ═══════════════════════════════════════════════════════

function Presupuesto({ data, setData, onIrDetalle }) {
  const [filtroMes, setFiltroMes] = useState('')
  const [filtroAnio, setFiltroAnio] = useState(ANIO_ACTUAL)
  const [modalPres, setModalPres] = useState(false)
  const [formP, setFormP] = useState({ mes:'', anio:Number(ANIO_ACTUAL), monto:'' })

  const anios = [...new Set([
    ...(data.gastosPresupuesto||[]).map(g=>g.anio),
    ...(data.presupuestos||[]).map(p=>p.anio)
  ])].filter(Boolean).sort()

  const totalGastado = (data.gastosPresupuesto||[])
    .filter(g=>
      (!filtroMes||normMes(g.mes)===normMes(filtroMes)) &&
      (!filtroAnio||g.anio===Number(filtroAnio))
    )
    .reduce((s,g)=>s+(Number(g.valorFactura)||0),0)

  const presAsignado = (data.presupuestos||[])
    .filter(p=>
      (!filtroMes||normMes(p.mes)===normMes(filtroMes)) &&
      (!filtroAnio||p.anio===Number(filtroAnio))
    )
    .reduce((s,p)=>s+(Number(p.monto)||0),0)

  const ejec = presAsignado>0 ? (totalGastado/presAsignado)*100 : 0
  const disponible = presAsignado-totalGastado

  const resumenMeses = MESES.map(m=>{
    const gastado=(data.gastosPresupuesto||[])
      .filter(g=>normMes(g.mes)===m&&(!filtroAnio||g.anio===Number(filtroAnio)))
      .reduce((s,g)=>s+(Number(g.valorFactura)||0),0)

    const asignado=(data.presupuestos||[])
      .filter(p=>normMes(p.mes)===m&&(!filtroAnio||p.anio===Number(filtroAnio)))
      .reduce((s,p)=>s+(Number(p.monto)||0),0)

    return {
      mes:m,
      gastado,
      asignado,
      ejec:asignado>0?(gastado/asignado)*100:0,
      disponible:asignado-gastado
    }
  }).filter(r=>r.gastado>0||r.asignado>0)

  const submitPres = () => {
    if(!formP.mes||!formP.monto) return
    const entry={
      id:Date.now(),
      mes:formP.mes,
      anio:Number(formP.anio),
      monto:Number(formP.monto)
    }
    const nd={...data,presupuestos:[...(data.presupuestos||[]),entry]}
    setData(nd)
    save(nd,{insertar:entry,tipo:'presupuestos'})
    setModalPres(false)
    setFormP({mes:'',anio:Number(ANIO_ACTUAL),monto:''})
  }

  const delPres = id => {
    const nd={...data,presupuestos:(data.presupuestos||[]).filter(p=>p.id!==id)}
    setData(nd)
    save(nd,{eliminar:id,tipo:'presupuestos'})
  }

  return (
    <div style={{display:'flex',flexDirection:'column',gap:18}}>
      <div style={{display:'flex',gap:8,flexWrap:'wrap',alignItems:'center'}}>
        <select value={filtroAnio} onChange={e=>setFiltroAnio(e.target.value)} style={{width:110}}>
          <option value="">Año</option>
          {anios.map(a=><option key={a}>{a}</option>)}
        </select>

        <select value={filtroMes} onChange={e=>setFiltroMes(e.target.value)} style={{width:150}}>
          <option value="">Todos los meses</option>
          {MESES.map(m=><option key={m}>{m}</option>)}
        </select>

        {filtroMes&&(
          <button onClick={()=>setFiltroMes('')} style={{...S.btn('var(--bg3)','var(--text2)'),padding:'5px 10px',fontSize:12}}>
            ✕
          </button>
        )}

        <div style={{marginLeft:'auto',display:'flex',gap:8,flexWrap:'wrap'}}>
          <button onClick={()=>setModalPres(true)} style={{...S.btn('var(--bg3)','var(--text2)'),border:'1px solid var(--border2)',fontSize:12}}>
            <DollarSign size={13}/> Asignar presupuesto
          </button>

          <button onClick={()=>onIrDetalle?.(filtroMes||'')} style={{...S.btn('var(--accent)','#fff'),fontSize:12}}>
            <ListTodo size={14}/> Ver detalle de gastos
          </button>
        </div>
      </div>

      <div style={{display:'grid',gridTemplateColumns:'repeat(4,1fr)',gap:12}}>
        <KpiCard icon={DollarSign} label="Presupuesto asignado" value={cop(presAsignado)} sub={filtroMes||(filtroAnio||'')+' Total período'}/>
        <KpiCard icon={TrendingUp} label="Total ejecutado" value={cop(totalGastado)} accent="var(--accent2)"/>
        <KpiCard icon={BarChart2} label="% Ejecutado" value={ejec.toFixed(1)+'%'} sub={ejec>100?'Excedido':ejec>80?'Casi al límite':'Dentro del presupuesto'} accent={ejec>100?'var(--red)':ejec>80?'var(--yellow)':'var(--green)'}/>
        <KpiCard icon={DollarSign} label={disponible>=0?'Disponible':'Excedido'} value={cop(Math.abs(disponible))} accent={disponible>=0?'var(--green)':'var(--red)'}/>
      </div>

      {resumenMeses.length>0&&(
        <div style={S.card}>
          <div style={{padding:'12px 18px',borderBottom:'1px solid var(--border)',display:'flex',alignItems:'center',justifyContent:'space-between'}}>
            <h4 style={{fontSize:11,fontWeight:600,color:'var(--text2)',textTransform:'uppercase',letterSpacing:'0.05em'}}>
              Ejecutado vs Presupuesto por mes
            </h4>
            <span style={{fontSize:11,color:'var(--text3)'}}>Clic en un mes para abrir sus registros</span>
          </div>

          <table style={{width:'100%',borderCollapse:'collapse'}}>
            <thead>
              <tr>
                {['Mes','Presupuesto asignado','Ejecutado','Disponible','% Ejec.','Barra',''].map(h=><th key={h} style={S.th}>{h}</th>)}
              </tr>
            </thead>
            <tbody>
              {resumenMeses.map((r,i)=>(
                <tr key={i} onClick={()=>onIrDetalle?.(r.mes)} style={{cursor:'pointer'}}>
                  <td style={{...S.td,fontWeight:600}}>{r.mes}</td>
                  <td style={{...S.td,fontFamily:'var(--mono)',color:'var(--text2)'}}>{cop(r.asignado)}</td>
                  <td style={{...S.td,fontFamily:'var(--mono)',fontWeight:600}}>{cop(r.gastado)}</td>
                  <td style={{...S.td,fontFamily:'var(--mono)',color:r.disponible>=0?'var(--green)':'var(--red)'}}>{cop(r.disponible)}</td>
                  <td style={{...S.td,fontFamily:'var(--mono)',fontWeight:700,color:r.ejec>100?'var(--red)':r.ejec>80?'var(--yellow)':'var(--green)'}}>{r.ejec.toFixed(1)}%</td>
                  <td style={{...S.td,minWidth:150}}>
                    <div style={{height:6,background:'var(--bg4)',borderRadius:4,overflow:'hidden'}}>
                      <div style={{height:'100%',width:Math.min(r.ejec,100)+'%',background:r.ejec>100?'var(--red)':r.ejec>80?'var(--yellow)':'var(--green)',borderRadius:4}}/>
                    </div>
                  </td>
                  <td style={{...S.td,fontSize:11,color:'var(--accent2)',fontWeight:600}}>Ver detalle →</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}

      <div style={S.card}>
        <div style={{padding:'12px 18px',borderBottom:'1px solid var(--border)'}}>
          <h4 style={{fontSize:11,fontWeight:600,color:'var(--text2)',textTransform:'uppercase',letterSpacing:'0.05em'}}>
            Presupuestos asignados por mes
          </h4>
        </div>

        <table style={{width:'100%',borderCollapse:'collapse'}}>
          <thead>
            <tr>{['Año','Mes','Monto asignado','Ejecutado','Disponible',''].map(h=><th key={h} style={S.th}>{h}</th>)}</tr>
          </thead>
          <tbody>
            {(data.presupuestos||[]).length===0&&(
              <tr><td colSpan={6} style={{...S.td,textAlign:'center',color:'var(--text3)',padding:28}}>No hay presupuestos. Usa "Asignar presupuesto".</td></tr>
            )}

            {[...(data.presupuestos||[])]
              .sort((a,b)=>a.anio!==b.anio?b.anio-a.anio:MESES.indexOf(normMes(a.mes))-MESES.indexOf(normMes(b.mes)))
              .map(p=>{
                const ejec2=(data.gastosPresupuesto||[])
                  .filter(g=>normMes(g.mes)===normMes(p.mes)&&g.anio===p.anio)
                  .reduce((s,g)=>s+(Number(g.valorFactura)||0),0)

                return (
                  <tr key={p.id}>
                    <td style={{...S.td,color:'var(--text2)'}}>{p.anio}</td>
                    <td style={{...S.td,fontWeight:500}}>{p.mes}</td>
                    <td style={{...S.td,fontFamily:'var(--mono)',color:'var(--text2)'}}>{cop(p.monto)}</td>
                    <td style={{...S.td,fontFamily:'var(--mono)',color:'var(--accent2)'}}>{cop(ejec2)}</td>
                    <td style={{...S.td,fontFamily:'var(--mono)',color:p.monto-ejec2>=0?'var(--green)':'var(--red)'}}>{cop(p.monto-ejec2)}</td>
                    <td style={S.td}>
                      <button onClick={()=>delPres(p.id)} style={{...S.btn('var(--red-soft)','var(--red)'),padding:'4px 8px'}}>
                        <Trash2 size={13}/>
                      </button>
                    </td>
                  </tr>
                )
              })}
          </tbody>
        </table>
      </div>

      {modalPres&&(
        <Modal title="Asignar presupuesto mensual" onClose={()=>setModalPres(false)}>
          <div style={{display:'flex',flexDirection:'column',gap:14}}>
            <Field label="Año">
              <input type="number" value={formP.anio} onChange={e=>setFormP({...formP,anio:e.target.value})} placeholder={ANIO_ACTUAL}/>
            </Field>
            <Field label="Mes *">
              <select value={formP.mes} onChange={e=>setFormP({...formP,mes:e.target.value})}>
                <option value="">Selecciona...</option>
                {MESES.map(m=><option key={m}>{m}</option>)}
              </select>
            </Field>
            <Field label="Monto (COP) *">
              <input type="number" value={formP.monto} onChange={e=>setFormP({...formP,monto:e.target.value})} placeholder="0"/>
            </Field>
          </div>

          <div style={{display:'flex',gap:10,justifyContent:'flex-end',marginTop:20}}>
            <button onClick={()=>setModalPres(false)} style={S.btn('var(--bg3)','var(--text2)')}>Cancelar</button>
            <button onClick={submitPres} style={S.btn('var(--accent)','#fff')}><Check size={15}/> Guardar</button>
          </div>
        </Modal>
      )}
    </div>
  )
}

function DetalleGastos({ data, setData, mesInicial='', onVolver }) {
  const [filtroMes, setFiltroMes] = useState(mesInicial||'')
  const [filtroAnio, setFiltroAnio] = useState(ANIO_ACTUAL)
  const [busqueda, setBusqueda] = useState('')
  const [seleccionados, setSeleccionados] = useState(new Set())
  const [editCell, setEditCell] = useState(null)
  const [editVal, setEditVal] = useState('')
  const inputRef = useRef(null)

  useEffect(()=>{
    if(mesInicial) setFiltroMes(mesInicial)
  },[mesInicial])

  const COLS_G = [
    {key:'mes',label:'Mes',w:85},
    {key:'gasto',label:'Gasto (Nom. Producto, Cliente)',w:260},
    {key:'valorFactura',label:'Valor Factura',w:125},
    {key:'canal',label:'Canal',w:80},
    {key:'observacion',label:'Observación (ATJ)',w:180},
    {key:'estado',label:'Estado',w:100},
    {key:'centroCostos',label:'Centro de Costos',w:120},
    {key:'ordenCompra',label:'Orden de Compra',w:110},
    {key:'nitProveedor',label:'NIT Proveedor',w:110},
    {key:'nomProveedor',label:'Nom. Proveedor',w:140},
    {key:'docCargado',label:'Doc. Cargado',w:90},
    {key:'obsKatherine',label:'Obs. Katherine',w:160},
  ]

  const ESTADOS_G = ['Pendiente','Ingresado','Aprobado','Pagado','Rechazado']

  const anios=[...new Set([
    ...(data.gastosPresupuesto||[]).map(g=>g.anio),
    ...(data.presupuestos||[]).map(p=>p.anio)
  ])].filter(Boolean).sort()

  const gastos=(data.gastosPresupuesto||[]).filter(g=>
    (!filtroMes||normMes(g.mes)===normMes(filtroMes)) &&
    (!filtroAnio||g.anio===Number(filtroAnio)) &&
    (!busqueda||[g.gasto,g.observacion,g.estado,g.centroCostos,g.canal,g.nomProveedor,g.ordenCompra]
      .some(v=>String(v||'').toLowerCase().includes(busqueda.toLowerCase())))
  )

  const totalGastado=gastos.reduce((s,g)=>s+(Number(g.valorFactura)||0),0)

  const startEdit=(id,field,val)=>{
    setEditCell({id,field})
    setEditVal(String(val||''))
    setTimeout(()=>inputRef.current?.focus(),20)
  }

  const guardarCampo=(id,field,val)=>{
    const gastosPresupuesto=(data.gastosPresupuesto||[]).map(g=>
      g.id===id?{...g,[field]:field==='valorFactura'?(Number(val)||0):val}:g
    )
    const nd={...data,gastosPresupuesto}
    setData(nd)
    save(nd)
  }

  const commitEdit=()=>{
    if(!editCell) return
    guardarCampo(editCell.id,editCell.field,editVal)
    setEditCell(null)
  }

  const addFila=()=>{
    const n={
      id:Date.now(),
      anio:Number(filtroAnio)||Number(ANIO_ACTUAL),
      mes:filtroMes||'',
      gasto:'',
      valorFactura:0,
      canal:'',
      observacion:'',
      estado:'Pendiente',
      centroCostos:'',
      ordenCompra:'',
      nitProveedor:'',
      nomProveedor:'',
      docCargado:'',
      obsKatherine:'',
      notas:''
    }
    const nd={...data,gastosPresupuesto:[...(data.gastosPresupuesto||[]),n]}
    setData(nd)
    save(nd,{insertar:n,tipo:'gastosPresupuesto'})
    setTimeout(()=>startEdit(n.id,'gasto',''),60)
  }

  const eliminarUno=id=>{
    if(!window.confirm('¿Eliminar este gasto?')) return
    const nd={...data,gastosPresupuesto:(data.gastosPresupuesto||[]).filter(g=>g.id!==id)}
    setData(nd)
    save(nd,{eliminar:id,tipo:'gastosPresupuesto'})
  }

  const toggleTodos=()=>{
    setSeleccionados(prev=>
      prev.size===gastos.length&&gastos.length>0
        ?new Set()
        :new Set(gastos.map(g=>g.id))
    )
  }

  const eliminarSel=()=>{
    if(!seleccionados.size||!window.confirm('¿Eliminar '+seleccionados.size+' gastos?')) return
    const nd={...data,gastosPresupuesto:(data.gastosPresupuesto||[]).filter(g=>!seleccionados.has(g.id))}
    setData(nd)
    save(nd)
    setSeleccionados(new Set())
  }

  const handlePaste=e=>{
    const txt=e.clipboardData.getData('text')
    if(!txt.includes('\t')&&!txt.includes('\n')) return
    e.preventDefault()

    const rows=txt.trim().split('\n').map(r=>r.split('\t'))
    const nuevas=rows.filter(r=>r[0]||r[1]).map((r,i)=>({
      id:Date.now()+i,
      anio:Number(filtroAnio)||Number(ANIO_ACTUAL),
      mes:normMes(r[0]||filtroMes||''),
      gasto:r[1]||'',
      valorFactura:parseN(r[2]||0),
      canal:r[3]||'',
      observacion:r[4]||'',
      estado:r[5]||'Pendiente',
      centroCostos:r[6]||'',
      ordenCompra:r[7]||'',
      nitProveedor:r[8]||'',
      nomProveedor:r[9]||'',
      docCargado:r[10]||'',
      obsKatherine:r[11]||'',
      notas:''
    }))

    if(nuevas.length){
      const nd={...data,gastosPresupuesto:[...(data.gastosPresupuesto||[]),...nuevas]}
      setData(nd)
      save(nd)
      alert('✅ '+nuevas.length+' filas pegadas')
    }
  }

  const celda=(id,field)=>({
    padding:'6px 10px',
    fontSize:12,
    borderTop:'1px solid var(--border)',
    borderRight:'1px solid var(--border)',
    cursor:'cell',
    whiteSpace:'nowrap',
    overflow:'hidden',
    maxWidth:300,
    background:editCell?.id===id&&editCell?.field===field
      ?'rgba(108,99,255,0.18)'
      :seleccionados.has(id)?'rgba(108,99,255,0.07)':'transparent',
    outline:editCell?.id===id&&editCell?.field===field?'2px solid var(--accent)':'none',
    outlineOffset:'-1px',
  })

  return (
    <div style={{display:'flex',flexDirection:'column',gap:16}}>
      <div style={{display:'flex',justifyContent:'space-between',alignItems:'flex-start',gap:12,flexWrap:'wrap'}}>
        <div>
          <div style={{display:'flex',alignItems:'center',gap:8,flexWrap:'wrap'}}>
            <button onClick={onVolver} style={{...S.btn('var(--bg3)','var(--text2)'),padding:'5px 10px',fontSize:11}}>
              ← Presupuesto
            </button>
            <h2 style={{fontSize:18,margin:0}}>Detalle de gastos</h2>
          </div>
          <p style={{fontSize:11,color:'var(--text3)',margin:'5px 0 0'}}>
            Consulta y registra todos los movimientos que componen la ejecución del presupuesto.
          </p>
        </div>

        <button onClick={addFila} style={{...S.btn('var(--green-soft)','var(--green)'),fontSize:12,border:'1px solid rgba(61,214,140,0.2)'}}>
          <PlusCircle size={14}/> Añadir gasto
        </button>
      </div>

      <div style={{display:'flex',gap:8,flexWrap:'wrap',alignItems:'center'}}>
        <div style={{position:'relative',display:'flex',alignItems:'center'}}>
          <Search size={13} style={{position:'absolute',left:9,color:'var(--text3)',pointerEvents:'none'}}/>
          <input value={busqueda} onChange={e=>setBusqueda(e.target.value)} placeholder="Buscar gasto, proveedor, OC..." style={{paddingLeft:30,width:230,fontSize:13}}/>
        </div>

        <select value={filtroAnio} onChange={e=>setFiltroAnio(e.target.value)} style={{width:100}}>
          <option value="">Año</option>
          {anios.map(a=><option key={a}>{a}</option>)}
        </select>

        <select value={filtroMes} onChange={e=>setFiltroMes(e.target.value)} style={{width:145}}>
          <option value="">Todos los meses</option>
          {MESES.map(m=><option key={m}>{m}</option>)}
        </select>

        {(filtroMes||busqueda)&&(
          <button onClick={()=>{setFiltroMes('');setBusqueda('')}} style={{...S.btn('var(--bg3)','var(--text2)'),padding:'5px 10px',fontSize:12}}>
            ✕ Limpiar
          </button>
        )}

        <div style={{marginLeft:'auto',display:'flex',gap:8,alignItems:'center',flexWrap:'wrap'}}>
          <span style={{fontSize:11,color:'var(--text3)'}}>
            {gastos.length} registros · <strong style={{color:'var(--accent2)'}}>{cop(totalGastado)}</strong>
          </span>
          {seleccionados.size>0&&(
            <button onClick={eliminarSel} style={{...S.btn('var(--red-soft)','var(--red)'),fontSize:12}}>
              <Trash2 size={13}/> Eliminar {seleccionados.size}
            </button>
          )}
        </div>
      </div>

      <div style={{fontSize:11,color:'var(--text3)',display:'flex',gap:20,flexWrap:'wrap'}}>
        <span>💡 Clic en una celda para editar</span>
        <span>📋 Ctrl+V para pegar desde Excel</span>
      </div>

      <div style={S.card}>
        <div style={{overflowX:'auto'}} onPaste={handlePaste}>
          <table style={{borderCollapse:'collapse',tableLayout:'fixed',minWidth:'100%'}}>
            <thead>
              <tr style={{background:'var(--bg3)'}}>
                <th style={{...S.th,width:36,textAlign:'center',padding:'8px 6px'}}>
                  <input type="checkbox" checked={seleccionados.size===gastos.length&&gastos.length>0} onChange={toggleTodos}/>
                </th>
                <th style={{...S.th,width:36,padding:'8px 4px',textAlign:'center',fontSize:10}}>#</th>
                <th style={{...S.th,width:36}}></th>
                {COLS_G.map(c=><th key={c.key} style={{...S.th,width:c.w}}>{c.label}</th>)}
              </tr>
            </thead>

            <tbody>
              {gastos.length===0&&(
                <tr>
                  <td colSpan={COLS_G.length+3} style={{padding:48,textAlign:'center',color:'var(--text3)',fontSize:13}}>
                    No hay gastos para este filtro.
                  </td>
                </tr>
              )}

              {gastos.map((g,idx)=>(
                <tr key={g.id}>
                  <td style={{padding:'6px',textAlign:'center',borderTop:'1px solid var(--border)',borderRight:'1px solid var(--border)'}}>
                    <input
                      type="checkbox"
                      checked={seleccionados.has(g.id)}
                      onChange={()=>{
                        setSeleccionados(prev=>{
                          const n=new Set(prev)
                          n.has(g.id)?n.delete(g.id):n.add(g.id)
                          return n
                        })
                      }}
                    />
                  </td>

                  <td style={{padding:'6px 4px',textAlign:'center',fontSize:10,color:'var(--text3)',borderTop:'1px solid var(--border)',borderRight:'1px solid var(--border)'}}>
                    {idx+1}
                  </td>

                  <td style={{padding:'4px',borderTop:'1px solid var(--border)',textAlign:'center',width:36}}>
                    <button onClick={()=>eliminarUno(g.id)} style={{background:'var(--red-soft)',color:'var(--red)',border:'none',borderRadius:6,padding:'2px 8px',cursor:'pointer',fontSize:13,fontWeight:700,lineHeight:1}}>
                      ✕
                    </button>
                  </td>

                  {COLS_G.map(col=>(
                    <td key={col.key} style={celda(g.id,col.key)} onClick={()=>startEdit(g.id,col.key,g[col.key])}>
                      {editCell?.id===g.id&&editCell?.field===col.key ? (
                        col.key==='mes'?(
                          <select
                            defaultValue={editVal}
                            onChange={e=>{guardarCampo(g.id,col.key,e.target.value);setEditCell(null)}}
                            ref={inputRef}
                            autoFocus
                            style={{background:'var(--bg2)',color:'var(--text)',border:'1px solid var(--accent)',borderRadius:4,fontSize:12,width:'100%',fontFamily:'var(--font)',padding:'2px'}}
                          >
                            <option value="">— Mes —</option>
                            {MESES.map(m=><option key={m} value={m}>{m}</option>)}
                          </select>
                        ):col.key==='estado'?(
                          <select
                            defaultValue={editVal}
                            onChange={e=>{guardarCampo(g.id,col.key,e.target.value);setEditCell(null)}}
                            ref={inputRef}
                            autoFocus
                            style={{background:'var(--bg2)',color:'var(--text)',border:'1px solid var(--accent)',borderRadius:4,fontSize:12,width:'100%',fontFamily:'var(--font)',padding:'2px'}}
                          >
                            {ESTADOS_G.map(s=><option key={s} value={s}>{s}</option>)}
                          </select>
                        ):(
                          <input
                            ref={inputRef}
                            value={editVal}
                            onChange={e=>setEditVal(e.target.value)}
                            onBlur={commitEdit}
                            onKeyDown={e=>{
                              if(e.key==='Enter'){commitEdit();e.preventDefault()}
                              if(e.key==='Escape') setEditCell(null)
                            }}
                            type={col.key==='valorFactura'?'number':'text'}
                            style={{background:'transparent',color:'var(--text)',border:'none',outline:'none',fontSize:12,width:'100%',fontFamily:col.key==='valorFactura'?'var(--mono)':'var(--font)'}}
                          />
                        )
                      ):(
                        <span style={{fontFamily:col.key==='valorFactura'?'var(--mono)':'inherit',color:col.key==='valorFactura'?'var(--accent2)':col.key==='gasto'?'var(--text)':'var(--text2)',fontWeight:col.key==='valorFactura'?500:400}}>
                          {col.key==='valorFactura'
                            ?cop(Number(g[col.key])||0)
                            :col.key==='estado'
                              ?<Badge label={g[col.key]}/>
                              :(g[col.key]||'')}
                        </span>
                      )}
                    </td>
                  ))}
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  )
}

function Ventas({ data, setData }) {
  const [modal, setModal] = useState(false)
  const [filtroMes, setFiltroMes] = useState('')
  const [filtroAnio, setFiltroAnio] = useState('')
  const [filtroDist, setFiltroDist] = useState('')
  const [busqueda, setBusqueda] = useState('')
  const [editId, setEditId] = useState(null)
  const blank = { anio:Number(ANIO_ACTUAL), mes:'', distribuidor:'', galones:'', ventaNeta:'', notas:'' }
  const [form, setForm] = useState(blank)

  const anios = [...new Set([...data.ventas.map(v=>v.anio),...data.inversiones.map(i=>i.anio)])].sort()
  const distribuidores = [...new Set([...data.ventas.map(v=>v.distribuidor),...data.inversiones.map(i=>i.distribuidor)])].sort()

  const lista = data.ventas.filter(v=>
    (!filtroMes||normMes(v.mes)===normMes(filtroMes)) &&
    (!filtroAnio||v.anio===Number(filtroAnio)) &&
    (!filtroDist||v.distribuidor===filtroDist) &&
    (!busqueda||String(v.distribuidor||'').toLowerCase().includes(busqueda.toLowerCase()))
  ).sort((a,b)=>{
    const mi=MESES.indexOf(normMes(a.mes)), mj=MESES.indexOf(normMes(b.mes))
    return mi!==mj ? mi-mj : String(a.distribuidor||'').localeCompare(String(b.distribuidor||''))
  })

  const norm = s => String(s||'').toLowerCase().replace(/[.\s-]/g,'').replace(/sas$|sa$/,'').trim()
  const getInv = (dist,mes,anio) =>
    data.inversiones.filter(i=>(i.distribuidor===dist||norm(i.distribuidor)===norm(dist))&&normMes(i.mes)===normMes(mes)&&i.anio===anio)
      .reduce((s,i)=>s+(Number(i.inversion)||0),0)

  const promAcum = (dist) => {
    const rows = data.ventas.filter(v=>(v.distribuidor===dist||norm(v.distribuidor)===norm(dist))&&(!filtroAnio||v.anio===Number(filtroAnio)))
    const totalGal = rows.reduce((s,v)=>s+(Number(v.galones)||0),0)
    const totalVta = rows.reduce((s,v)=>s+(Number(v.ventaNeta)||0),0)
    return totalGal>0 ? totalVta/totalGal : 0
  }

  const totalGalones = lista.reduce((s,v)=>s+(Number(v.galones)||0),0)
  const totalVenta   = lista.reduce((s,v)=>s+(Number(v.ventaNeta)||0),0)
  const totalInv     = lista.reduce((s,v)=>s+getInv(v.distribuidor,v.mes,v.anio),0)
  const precioPromedio = totalGalones>0 ? totalVenta/totalGalones : 0

  const submit = () => {
    if(!form.distribuidor||!form.mes) return
    const entry={...form, id:editId||Date.now(), galones:Number(form.galones)||0, ventaNeta:Number(form.ventaNeta)||0, anio:Number(form.anio)}
    const ventas=editId?data.ventas.map(v=>v.id===editId?entry:v):[...data.ventas,entry]
    const nd={...data,ventas};setData(nd);save(nd,editId?{}:{insertar:entry,tipo:'ventas'});setModal(false);setEditId(null);setForm(blank)
  }
  const del = id => { const nd={...data,ventas:data.ventas.filter(v=>v.id!==id)};setData(nd);save(nd,{eliminar:id,tipo:'ventas'}) }
  const edit = v => { setForm({...v,galones:String(v.galones),ventaNeta:String(v.ventaNeta)});setEditId(v.id);setModal(true) }

  const resumenDist = [...new Set(lista.map(v=>v.distribuidor))].map(d=>{
    const rows = lista.filter(v=>v.distribuidor===d)
    const gal = rows.reduce((s,v)=>s+(Number(v.galones)||0),0)
    const vta = rows.reduce((s,v)=>s+(Number(v.ventaNeta)||0),0)
    const inv = rows.reduce((s,v)=>s+getInv(v.distribuidor,v.mes,v.anio),0)
    return { dist:d, gal, vta, inv, precioMes: gal>0?vta/gal:0, precioAcum: promAcum(d), pctInv: vta>0?(inv/vta)*100:0 }
  }).sort((a,b)=>b.vta-a.vta)

  return (
    <div style={{display:'flex',flexDirection:'column',gap:18}}>
      <div style={{display:'flex',gap:8,flexWrap:'wrap',alignItems:'center'}}>
        <div style={{position:'relative',display:'flex',alignItems:'center'}}>
          <Search size={13} style={{position:'absolute',left:9,color:'var(--text3)',pointerEvents:'none'}}/>
          <input value={busqueda} onChange={e=>setBusqueda(e.target.value)} placeholder="Buscar distribuidor..." style={{paddingLeft:30,width:200,fontSize:13}}/>
        </div>
        <select value={filtroAnio} onChange={e=>setFiltroAnio(e.target.value)} style={{width:100}}>
          <option value="">Año</option>{anios.map(a=><option key={a}>{a}</option>)}
        </select>
        <select value={filtroMes} onChange={e=>setFiltroMes(e.target.value)} style={{width:140}}>
          <option value="">Todos los meses</option>{MESES.map(m=><option key={m}>{m}</option>)}
        </select>
        <select value={filtroDist} onChange={e=>setFiltroDist(e.target.value)} style={{width:220}}>
          <option value="">Todos los distribuidores</option>{distribuidores.map(d=><option key={d}>{d}</option>)}
        </select>
        {(filtroMes||filtroAnio||filtroDist||busqueda)&&
          <button onClick={()=>{setFiltroMes('');setFiltroAnio('');setFiltroDist('');setBusqueda('')}} style={{...S.btn('var(--bg3)','var(--text2)'),padding:'5px 10px',fontSize:12}}>✕</button>}
        <button onClick={()=>{setEditId(null);setForm(blank);setModal(true)}} style={{...S.btn('var(--accent)','#fff'),marginLeft:'auto'}}>
          <PlusCircle size={15}/> Registrar venta
        </button>
      </div>

      <div style={{display:'grid',gridTemplateColumns:'repeat(5,1fr)',gap:12}}>
        <KpiCard icon={ShoppingCart} label="Venta neta total" value={cop(totalVenta)} sub={lista.length+' registros'} accent="var(--green)"/>
        <KpiCard icon={BarChart2} label="Total galones" value={num(Math.round(totalGalones))} accent="var(--accent2)"/>
        <KpiCard icon={DollarSign} label="Precio prom. período" value={cop(Math.round(precioPromedio))} sub="Venta Neta ÷ Galones" accent="var(--orange)"/>
        <KpiCard icon={TrendingUp} label="Inversión total" value={cop(totalInv)} sub="Desde pestaña Inversiones"/>
        <KpiCard icon={BarChart2} label="% Inv / Venta" value={totalVenta>0?((totalInv/totalVenta)*100).toFixed(1)+'%':'—'} accent={totalVenta>0&&totalInv/totalVenta>0.15?'var(--red)':'var(--green)'}/>
      </div>

      <div style={S.card}>
        <div style={{padding:'12px 18px',borderBottom:'1px solid var(--border)'}}>
          <h4 style={{fontSize:11,fontWeight:600,color:'var(--text2)',textTransform:'uppercase',letterSpacing:'0.05em'}}>Detalle por registro</h4>
        </div>
        <div style={{overflowX:'auto'}}>
          <table style={{width:'100%',borderCollapse:'collapse',minWidth:900}}>
            <thead>
              <tr style={{background:'var(--bg3)'}}>
                {['Año','Mes','Distribuidor','Galones','Venta Neta','Precio/Galón','Precio Acum./Galón','Inversión','% Inv/Venta',''].map(h=><th key={h} style={S.th}>{h}</th>)}
              </tr>
            </thead>
            <tbody>
              {lista.length===0&&<tr><td colSpan={10} style={{...S.td,textAlign:'center',color:'var(--text3)',padding:40}}>No hay ventas registradas.</td></tr>}
              {lista.map(v=>{
                const inv = getInv(v.distribuidor,v.mes,v.anio)
                const gal = Number(v.galones)||0
                const vta = Number(v.ventaNeta)||0
                const precio = gal>0 ? vta/gal : 0
                const acum  = promAcum(v.distribuidor)
                const pct   = vta>0 ? (inv/vta)*100 : 0
                return (
                  <tr key={v.id}>
                    <td style={{...S.td,color:'var(--text2)'}}>{v.anio||'—'}</td>
                    <td style={{...S.td,color:'var(--text2)'}}>{v.mes}</td>
                    <td style={{...S.td,fontWeight:500}}>{v.distribuidor}</td>
                    <td style={{...S.td,fontFamily:'var(--mono)'}}>{num(Math.round(gal))}</td>
                    <td style={{...S.td,fontFamily:'var(--mono)',color:'var(--green)',fontWeight:500}}>{cop(vta)}</td>
                    <td style={{...S.td,fontFamily:'var(--mono)',color:'var(--orange)'}}>{cop(Math.round(precio))}</td>
                    <td style={{...S.td,fontFamily:'var(--mono)',color:'var(--yellow)',fontWeight:500}}>{acum>0?cop(Math.round(acum)):'—'}</td>
                    <td style={{...S.td,fontFamily:'var(--mono)'}}>{inv>0?cop(inv):<span style={{color:'var(--text3)'}}>—</span>}</td>
                    <td style={{...S.td}}>
                      {inv>0?<span style={{fontFamily:'var(--mono)',fontWeight:600,color:pct>15?'var(--red)':pct>10?'var(--yellow)':'var(--green)'}}>{pct.toFixed(1)}%</span>:<span style={{color:'var(--text3)'}}>—</span>}
                    </td>
                    <td style={S.td}>
                      <div style={{display:'flex',gap:5}}>
                        <button onClick={()=>edit(v)} style={{...S.btn('var(--bg3)','var(--text2)'),padding:'4px 7px'}}><Edit2 size={13}/></button>
                        <button onClick={()=>del(v.id)} style={{...S.btn('var(--red-soft)','var(--red)'),padding:'4px 7px'}}><Trash2 size={13}/></button>
                      </div>
                    </td>
                  </tr>
                )
              })}
              {lista.length>0&&(
                <tr style={{background:'var(--bg3)',borderTop:'2px solid var(--border2)'}}>
                  <td colSpan={3} style={{...S.td,fontWeight:700,color:'var(--text2)'}}>TOTAL {filtroMes&&'— '+filtroMes}</td>
                  <td style={{...S.td,fontFamily:'var(--mono)',fontWeight:700}}>{num(Math.round(totalGalones))}</td>
                  <td style={{...S.td,fontFamily:'var(--mono)',fontWeight:700,color:'var(--green)'}}>{cop(totalVenta)}</td>
                  <td style={{...S.td,fontFamily:'var(--mono)',fontWeight:600,color:'var(--orange)'}}>{cop(Math.round(precioPromedio))}</td>
                  <td style={S.td}/>
                  <td style={{...S.td,fontFamily:'var(--mono)',fontWeight:700}}>{cop(totalInv)}</td>
                  <td style={{...S.td,fontFamily:'var(--mono)',fontWeight:700,color:totalVenta>0&&totalInv/totalVenta>0.15?'var(--red)':'var(--green)'}}>{totalVenta>0?((totalInv/totalVenta)*100).toFixed(1)+'%':'—'}</td>
                  <td style={S.td}/>
                </tr>
              )}
            </tbody>
          </table>
        </div>
      </div>

      {resumenDist.length>0&&(
        <div style={S.card}>
          <div style={{padding:'12px 18px',borderBottom:'1px solid var(--border)',display:'flex',alignItems:'center',justifyContent:'space-between'}}>
            <h4 style={{fontSize:11,fontWeight:600,color:'var(--text2)',textTransform:'uppercase',letterSpacing:'0.05em'}}>Resumen acumulado por distribuidor</h4>
            <span style={{fontSize:11,color:'var(--text3)'}}>Precio Acum. = Total Venta Neta ÷ Total Galones</span>
          </div>
          <div style={{overflowX:'auto'}}>
            <table style={{width:'100%',borderCollapse:'collapse'}}>
              <thead>
                <tr style={{background:'var(--bg3)'}}>
                  {['Distribuidor','Galones','Venta Neta','Precio/Galón período','Precio Acum./Galón','Inversión','% Inv/Venta'].map(h=><th key={h} style={S.th}>{h}</th>)}
                </tr>
              </thead>
              <tbody>
                {resumenDist.map((d,i)=>(
                  <tr key={i} onClick={()=>setFiltroDist(filtroDist===d.dist?'':d.dist)} style={{cursor:'pointer',background:filtroDist===d.dist?'rgba(108,99,255,0.06)':'transparent'}}>
                    <td style={{...S.td,fontWeight:600,color:filtroDist===d.dist?'var(--accent2)':'var(--text)'}}>{d.dist}</td>
                    <td style={{...S.td,fontFamily:'var(--mono)'}}>{num(Math.round(d.gal))}</td>
                    <td style={{...S.td,fontFamily:'var(--mono)',color:'var(--green)',fontWeight:500}}>{cop(d.vta)}</td>
                    <td style={{...S.td,fontFamily:'var(--mono)',color:'var(--orange)'}}>{cop(Math.round(d.precioMes))}</td>
                    <td style={{...S.td,fontFamily:'var(--mono)',color:'var(--yellow)',fontWeight:600}}>{cop(Math.round(d.precioAcum))}</td>
                    <td style={{...S.td,fontFamily:'var(--mono)'}}>{d.inv>0?cop(d.inv):<span style={{color:'var(--text3)'}}>—</span>}</td>
                    <td style={{...S.td}}>
                      {d.inv>0?<span style={{fontFamily:'var(--mono)',fontWeight:600,color:d.pctInv>15?'var(--red)':d.pctInv>10?'var(--yellow)':'var(--green)'}}>{d.pctInv.toFixed(1)}%</span>:<span style={{color:'var(--text3)'}}>—</span>}
                    </td>
                  </tr>
                ))}
                <tr style={{borderTop:'2px solid var(--border2)',background:'var(--bg3)'}}>
                  <td style={{...S.td,fontWeight:700}}>TOTAL</td>
                  <td style={{...S.td,fontFamily:'var(--mono)',fontWeight:700}}>{num(Math.round(totalGalones))}</td>
                  <td style={{...S.td,fontFamily:'var(--mono)',fontWeight:700,color:'var(--green)'}}>{cop(totalVenta)}</td>
                  <td style={{...S.td,fontFamily:'var(--mono)',fontWeight:600,color:'var(--orange)'}}>{cop(Math.round(precioPromedio))}</td>
                  <td style={S.td}/>
                  <td style={{...S.td,fontFamily:'var(--mono)',fontWeight:700}}>{cop(totalInv)}</td>
                  <td style={{...S.td,fontFamily:'var(--mono)',fontWeight:700}}>{totalVenta>0?((totalInv/totalVenta)*100).toFixed(1)+'%':'—'}</td>
                </tr>
              </tbody>
            </table>
          </div>
          <div style={{padding:'8px 18px',fontSize:11,color:'var(--text3)',borderTop:'1px solid var(--border)'}}>
            💡 Clic en una fila para filtrar el detalle
          </div>
        </div>
      )}

      {modal&&(
        <Modal title={editId?'Editar venta':'Registrar venta'} onClose={()=>{setModal(false);setEditId(null)}}>
          <div style={{display:'grid',gridTemplateColumns:'1fr 1fr',gap:14}}>
            <Field label="Año"><input type="number" value={form.anio} onChange={e=>setForm({...form,anio:e.target.value})} placeholder={ANIO_ACTUAL}/></Field>
            <Field label="Mes *"><select value={form.mes} onChange={e=>setForm({...form,mes:e.target.value})}><option value="">Selecciona...</option>{MESES.map(m=><option key={m}>{m}</option>)}</select></Field>
            <Field label="Distribuidor *" span>
              <input list="dist-venta" value={form.distribuidor} onChange={e=>setForm({...form,distribuidor:e.target.value})} placeholder="Nombre del distribuidor"/>
              <datalist id="dist-venta">{distribuidores.map(d=><option key={d} value={d}/>)}</datalist>
            </Field>
            <Field label="Galones vendidos"><input type="number" value={form.galones} onChange={e=>setForm({...form,galones:e.target.value})} placeholder="0"/></Field>
            <Field label="Venta Neta (COP)"><input type="number" value={form.ventaNeta} onChange={e=>setForm({...form,ventaNeta:e.target.value})} placeholder="0"/></Field>
            <Field label="Notas" span><textarea value={form.notas||''} onChange={e=>setForm({...form,notas:e.target.value})} rows={2} style={{resize:'vertical'}} placeholder="Observaciones..."/></Field>
          </div>
          <div style={{display:'flex',gap:10,justifyContent:'flex-end',marginTop:20}}>
            <button onClick={()=>{setModal(false);setEditId(null)}} style={S.btn('var(--bg3)','var(--text2)')}>Cancelar</button>
            <button onClick={submit} style={S.btn('var(--accent)','#fff')}><Check size={15}/> Guardar</button>
          </div>
        </Modal>
      )}
    </div>
  )
}

// ═══════════════════════════════════════════════════════
// NOTA: Las siguientes funciones son IDÉNTICAS al original:
// Planes, Pendientes, ApoyoCierre, exportarExcel, parsearExcel,
// Asistente, LoginScreen, hexToRgb, DashboardLider, 
// PresupuestoConsolidado, App (función principal)
//
// Cópialas exactamente desde tu archivo App.jsx original
// desde la línea que empieza con:
//   function Planes({ data, setData }) {
// hasta el final del archivo (export default function App())
// ═══════════════════════════════════════════════════════


// ═══════════════════════════════════════════════════════
// PLANES
// ═══════════════════════════════════════════════════════
function Planes({ data, setData }) {
  const [modal, setModal] = useState(false)
  const [modalHoja, setModalHoja] = useState(null)
  const [filtroQ, setFiltroQ] = useState('')
  const [filtroAnio, setFiltroAnio] = useState(ANIO_ACTUAL)
  const [editId, setEditId] = useState(null)
  const [nuevaNota, setNuevaNota] = useState('')

  const MESES_Q = {
    Q1:['Enero','Febrero','Marzo'],
    Q2:['Abril','Mayo','Junio'],
    Q3:['Julio','Agosto','Septiembre'],
    Q4:['Octubre','Noviembre','Diciembre'],
  }

  const blankPlanItem = () => ({ id: Date.now()+Math.random(), nombre:'', tienePago:'No', descripcionPago:'', condiciones:'' })

  const blank = {
    distribuidor:'', anio:Number(ANIO_ACTUAL), quarter:'Q1', estado:'Activo',
    planesItems: [blankPlanItem()],
    metaMes1:'', metaMes2:'', metaMes3:'',
    metaGalonesMes1:'', metaGalonesMes2:'', metaGalonesMes3:'',
    tieneCVC:'No', montoCVC:'', detalleCVC:'',
    tienePromotora:'No', nombrePromotora:'', montoPromotora:'',
    condicionesGenerales:'', acuerdos:'', notas:'', historial:[],
  }
  const [form, setForm] = useState(blank)

  const anios = [...new Set([...data.planes.map(p=>p.anio),...data.inversiones.map(i=>i.anio)])].sort()
  const distribuidores = [...new Set([...data.planes.map(p=>p.distribuidor),...data.inversiones.map(i=>i.distribuidor)])].sort()
  const lista = data.planes.filter(p=>(!filtroQ||p.quarter===filtroQ)&&(!filtroAnio||p.anio===Number(filtroAnio)))

  const totalMetaVenta = f => (Number(f.metaMes1)||0)+(Number(f.metaMes2)||0)+(Number(f.metaMes3)||0)
  const totalMetaGalones = f => (Number(f.metaGalonesMes1)||0)+(Number(f.metaGalonesMes2)||0)+(Number(f.metaGalonesMes3)||0)
  const mesesQ = q => MESES_Q[q]||['Mes 1','Mes 2','Mes 3']

  const updatePlanItem = (idx, field, val) => {
    const items = form.planesItems.map((p,i)=>i===idx?{...p,[field]:val}:p)
    setForm({...form, planesItems:items})
  }
  const addPlanItem = () => setForm({...form, planesItems:[...form.planesItems, blankPlanItem()]})
  const removePlanItem = idx => {
    if(form.planesItems.length===1) return
    setForm({...form, planesItems:form.planesItems.filter((_,i)=>i!==idx)})
  }

  const submit = () => {
    if(!form.distribuidor||!form.quarter) return
    const entry = {
      ...form,
      id: editId||Date.now(),
      anio: Number(form.anio),
      metaVenta: totalMetaVenta(form),
      metaGalones: totalMetaGalones(form),
      tiposPlan: form.planesItems.filter(p=>p.nombre).map(p=>p.nombre),
      historial: form.historial||[],
    }
    const planes = editId ? data.planes.map(p=>p.id===editId?entry:p) : [...data.planes,entry]
    const nd={...data,planes}
    setData(nd)
    if(editId) {
      save(nd, {eliminar:editId, tipo:'planes'})
      setTimeout(()=>save(nd, {insertar:entry, tipo:'planes'}), 500)
    } else {
      save(nd, {insertar:entry, tipo:'planes'})
    }
    setModal(false);setEditId(null);setForm(blank)
  }

  const del = id => {
    const nd={...data,planes:data.planes.filter(p=>p.id!==id)}
    setData(nd)
    save(nd, {eliminar:id, tipo:'planes'})
  }

  const edit = p => {
    const items = p.planesItems?.length>0 ? p.planesItems :
      (p.tiposPlan||[]).map(n=>({id:Date.now()+Math.random(),nombre:n,tienePago:'No',descripcionPago:'',condiciones:''}))
    if(items.length===0) items.push(blankPlanItem())
    setForm({...blank,...p, planesItems:items,
      metaMes1:p.metaMes1||'', metaMes2:p.metaMes2||'', metaMes3:p.metaMes3||'',
      metaGalonesMes1:p.metaGalonesMes1||'', metaGalonesMes2:p.metaGalonesMes2||'', metaGalonesMes3:p.metaGalonesMes3||'',
      tieneCVC:p.tieneCVC||'No', montoCVC:p.montoCVC||'', detalleCVC:p.detalleCVC||'',
      tienePromotora:p.tienePromotora||'No', nombrePromotora:p.nombrePromotora||'', montoPromotora:p.montoPromotora||'',
      historial:p.historial||[],
    })
    setEditId(p.id);setModal(true)
  }

  const agregarNota = planId => {
    if(!nuevaNota.trim()) return
    const nota={texto:nuevaNota,fecha:new Date().toLocaleDateString('es-CO')}
    const planes=data.planes.map(p=>p.id===planId?{...p,historial:[...(p.historial||[]),nota]}:p)
    const nd={...data,planes};setData(nd);save(nd)
    setModalHoja(prev=>({...prev,historial:[...(prev.historial||[]),nota]}))
    setNuevaNota('')
  }

  const qResumen = QUARTERS.map(q=>({
    q, total:data.planes.filter(p=>p.quarter===q&&(!filtroAnio||p.anio===Number(filtroAnio))).length,
    activos:data.planes.filter(p=>p.quarter===q&&p.estado==='Activo'&&(!filtroAnio||p.anio===Number(filtroAnio))).length,
  })).filter(q=>q.total>0)

  return (
    <div style={{display:'flex',flexDirection:'column',gap:18}}>
      <div style={{display:'flex',gap:10,flexWrap:'wrap',alignItems:'center'}}>
        <select value={filtroAnio} onChange={e=>setFiltroAnio(e.target.value)} style={{width:110}}>
          <option value="">Año</option>{anios.map(a=><option key={a}>{a}</option>)}
        </select>
        <select value={filtroQ} onChange={e=>setFiltroQ(e.target.value)} style={{width:120}}>
          <option value="">Todos los Q</option>{QUARTERS.map(q=><option key={q}>{q}</option>)}
        </select>
        <button onClick={()=>{setEditId(null);setForm(blank);setModal(true)}} style={{...S.btn('var(--accent)','#fff'),marginLeft:'auto'}}>
          <PlusCircle size={15}/> Nuevo plan
        </button>
      </div>

      {qResumen.length>0&&(
        <div style={{display:'flex',gap:12,flexWrap:'wrap'}}>
          {qResumen.map(q=>(
            <div key={q.q} onClick={()=>setFiltroQ(filtroQ===q.q?'':q.q)}
              style={{background:filtroQ===q.q?'var(--accent-soft)':'var(--bg2)',border:'1px solid '+(filtroQ===q.q?'var(--accent)':'var(--border)'),borderRadius:10,padding:'12px 20px',cursor:'pointer',display:'flex',flexDirection:'column',gap:4,minWidth:110}}>
              <span style={{fontSize:18,fontWeight:700,color:filtroQ===q.q?'var(--accent2)':'var(--text)'}}>{q.q}</span>
              <span style={{fontSize:11,color:'var(--text3)'}}>{q.activos} activo{q.activos!==1?'s':''} / {q.total} total</span>
            </div>
          ))}
        </div>
      )}

      <div style={{display:'grid',gridTemplateColumns:'repeat(auto-fill,minmax(360px,1fr))',gap:14}}>
        {lista.length===0&&<div style={{...S.card,padding:40,textAlign:'center',color:'var(--text3)',gridColumn:'1/-1'}}>No hay planes. Crea el primero.</div>}
        {lista.map(p=>{
          const galonesReal=data.ventas.filter(v=>v.distribuidor===p.distribuidor&&(!filtroAnio||v.anio===Number(filtroAnio))).reduce((s,v)=>s+(Number(v.galones)||0),0)
          const ventaReal=data.ventas.filter(v=>v.distribuidor===p.distribuidor&&(!filtroAnio||v.anio===Number(filtroAnio))).reduce((s,v)=>s+(Number(v.ventaNeta)||0),0)
          const invTotal=data.inversiones.filter(i=>i.distribuidor===p.distribuidor&&(!filtroAnio||i.anio===Number(filtroAnio))).reduce((s,i)=>s+(Number(i.inversion)||0),0)
          const metaVta = p.metaVenta||totalMetaVenta(p)
          const metaGal = p.metaGalones||totalMetaGalones(p)
          const cumplVta = metaVta>0?(ventaReal/metaVta)*100:0
          const cumplGal = metaGal>0?(galonesReal/metaGal)*100:0
          const items = p.planesItems||[]
          return (
            <div key={p.id} style={{...S.card,display:'flex',flexDirection:'column'}}>
              <div style={{padding:'14px 18px',borderBottom:'1px solid var(--border)',display:'flex',alignItems:'flex-start',justifyContent:'space-between',gap:8}}>
                <div>
                  <div style={{fontWeight:600,fontSize:14,marginBottom:5}}>{p.distribuidor}</div>
                  <div style={{display:'flex',gap:6,flexWrap:'wrap'}}>
                    <span style={{background:'var(--bg4)',color:'var(--accent2)',fontSize:11,fontWeight:600,padding:'2px 8px',borderRadius:5}}>{p.quarter} · {p.anio}</span>
                    <Badge label={p.estado}/>
                    {p.tieneCVC==='Sí'&&<span style={{background:'rgba(6,182,212,0.15)',color:'#06b6d4',fontSize:10,fontWeight:600,padding:'2px 7px',borderRadius:5}}>CVC</span>}
                    {p.tienePromotora==='Sí'&&<span style={{background:'rgba(168,139,250,0.15)',color:'#a78bfa',fontSize:10,fontWeight:600,padding:'2px 7px',borderRadius:5}}>Promotora</span>}
                  </div>
                </div>
                <div style={{display:'flex',gap:5}}>
                  <button onClick={()=>setModalHoja(p)} style={{...S.btn('var(--bg3)','var(--text2)'),padding:'4px 8px',fontSize:11}}><BookOpen size={12}/> Ver</button>
                  <button onClick={()=>edit(p)} style={{...S.btn('var(--bg3)','var(--text2)'),padding:'4px 8px'}}><Edit2 size={12}/></button>
                  <button onClick={()=>del(p.id)} style={{...S.btn('var(--red-soft)','var(--red)'),padding:'4px 8px'}}><Trash2 size={12}/></button>
                </div>
              </div>
              <div style={{padding:'14px 18px',display:'flex',flexDirection:'column',gap:10,flex:1}}>
                {items.filter(i=>i.nombre).length>0&&(
                  <div style={{display:'flex',flexDirection:'column',gap:6}}>
                    {items.filter(i=>i.nombre).map((item,i)=>(
                      <div key={i} style={{background:'var(--bg3)',borderRadius:8,padding:'8px 12px'}}>
                        <div style={{display:'flex',alignItems:'center',gap:8,marginBottom:item.descripcionPago||item.condiciones?4:0}}>
                          <span style={{fontSize:12,fontWeight:600,color:'var(--accent2)'}}>{item.nombre}</span>
                          {item.tienePago==='Sí'&&<span style={{fontSize:10,background:'var(--green-soft)',color:'var(--green)',padding:'1px 6px',borderRadius:4,fontWeight:600}}>Con pago</span>}
                        </div>
                        {item.descripcionPago&&<div style={{fontSize:11,color:'var(--text2)'}}>{item.descripcionPago}</div>}
                        {item.condiciones&&<div style={{fontSize:11,color:'var(--text3)',marginTop:2,borderLeft:'2px solid var(--border2)',paddingLeft:6}}>{item.condiciones.slice(0,60)}{item.condiciones.length>60?'…':''}</div>}
                      </div>
                    ))}
                  </div>
                )}
                <div style={{display:'grid',gridTemplateColumns:'1fr 1fr',gap:8}}>
                  <div style={{background:'var(--bg3)',borderRadius:8,padding:'8px 12px'}}>
                    <div style={{fontSize:10,color:'var(--text3)',marginBottom:2}}>META VENTA Q</div>
                    <div style={{fontFamily:'var(--mono)',fontWeight:600,fontSize:13}}>{cop(metaVta)}</div>
                    {metaVta>0&&<div style={{fontSize:10,color:'var(--text2)',marginTop:2}}>Real: {cop(ventaReal)} ({cumplVta.toFixed(0)}%)</div>}
                  </div>
                  <div style={{background:'var(--bg3)',borderRadius:8,padding:'8px 12px'}}>
                    <div style={{fontSize:10,color:'var(--text3)',marginBottom:2}}>META GALONES Q</div>
                    <div style={{fontFamily:'var(--mono)',fontWeight:600,fontSize:13}}>{num(metaGal)}</div>
                    {metaGal>0&&<div style={{fontSize:10,color:'var(--text2)',marginTop:2}}>Real: {num(galonesReal)} ({cumplGal.toFixed(0)}%)</div>}
                  </div>
                </div>
                {metaVta>0&&(
                  <div>
                    <div style={{display:'flex',justifyContent:'space-between',fontSize:10,color:'var(--text3)',marginBottom:3}}>
                      <span>Cumplimiento venta Q</span>
                      <span style={{color:cumplVta>=100?'var(--green)':cumplVta>=70?'var(--yellow)':'var(--red)'}}>{cumplVta.toFixed(1)}%</span>
                    </div>
                    <div style={{height:5,background:'var(--bg4)',borderRadius:3}}>
                      <div style={{width:Math.min(cumplVta,100)+'%',height:'100%',background:cumplVta>=100?'var(--green)':cumplVta>=70?'var(--yellow)':'var(--red)',borderRadius:3}}/>
                    </div>
                  </div>
                )}
                {(p.tieneCVC==='Sí'||p.tienePromotora==='Sí')&&(
                  <div style={{display:'flex',gap:7,flexWrap:'wrap'}}>
                    {p.tieneCVC==='Sí'&&<div style={{background:'rgba(6,182,212,0.08)',border:'1px solid rgba(6,182,212,0.2)',borderRadius:6,padding:'5px 10px',fontSize:11}}>
                      <span style={{color:'#06b6d4',fontWeight:600}}>CVC </span>
                      <span style={{color:'var(--text2)'}}>{p.montoCVC?cop(Number(p.montoCVC)):''} {p.detalleCVC}</span>
                    </div>}
                    {p.tienePromotora==='Sí'&&<div style={{background:'rgba(168,139,250,0.08)',border:'1px solid rgba(168,139,250,0.2)',borderRadius:6,padding:'5px 10px',fontSize:11}}>
                      <span style={{color:'#a78bfa',fontWeight:600}}>Promotora: </span>
                      <span style={{color:'var(--text2)'}}>{p.nombrePromotora}{p.montoPromotora?' — '+cop(Number(p.montoPromotora)):''}</span>
                    </div>}
                  </div>
                )}
                <div style={{display:'flex',justifyContent:'space-between',fontSize:12,color:'var(--text2)'}}>
                  <span>Inversión acumulada:</span>
                  <span style={{fontFamily:'var(--mono)',color:'var(--accent2)',fontWeight:600}}>{cop(invTotal)}</span>
                </div>
                {(p.historial?.length||0)>0&&<div style={{fontSize:11,color:'var(--text3)'}}>📝 {p.historial.length} nota{p.historial.length!==1?'s':''}</div>}
              </div>
            </div>
          )
        })}
      </div>

      {modal&&(
        <Modal title={editId?'Editar plan':'Nuevo plan'} onClose={()=>{setModal(false);setEditId(null)}} wide>
          <div style={{display:'flex',flexDirection:'column',gap:18}}>
            <div style={{display:'grid',gridTemplateColumns:'1fr 1fr',gap:14}}>
              <Field label="Distribuidor *" span>
                <input list="dist-plan" value={form.distribuidor} onChange={e=>setForm({...form,distribuidor:e.target.value})} placeholder="Nombre del distribuidor"/>
                <datalist id="dist-plan">{distribuidores.map(d=><option key={d} value={d}/>)}</datalist>
              </Field>
              <Field label="Año"><input type="number" value={form.anio} onChange={e=>setForm({...form,anio:e.target.value})}/></Field>
              <Field label="Quarter *"><select value={form.quarter} onChange={e=>setForm({...form,quarter:e.target.value})}>{QUARTERS.map(q=><option key={q}>{q}</option>)}</select></Field>
              <Field label="Estado"><select value={form.estado} onChange={e=>setForm({...form,estado:e.target.value})}>{ESTADOS_PLAN.map(s=><option key={s}>{s}</option>)}</select></Field>
            </div>
            <div>
              <div style={{display:'flex',alignItems:'center',justifyContent:'space-between',marginBottom:10}}>
                <span style={{fontSize:12,fontWeight:600,color:'var(--text2)',textTransform:'uppercase',letterSpacing:'0.05em'}}>Planes del {form.quarter}</span>
                <button onClick={addPlanItem} style={{...S.btn('var(--accent-soft)','var(--accent2)'),fontSize:12,padding:'4px 12px',border:'1px solid rgba(108,99,255,0.25)'}}><PlusCircle size={13}/> Agregar plan</button>
              </div>
              <div style={{display:'flex',flexDirection:'column',gap:10}}>
                {form.planesItems.map((item,idx)=>(
                  <div key={item.id||idx} style={{background:'var(--bg3)',borderRadius:12,padding:'14px 16px',border:'1px solid var(--border2)',position:'relative'}}>
                    {form.planesItems.length>1&&(
                      <button onClick={()=>removePlanItem(idx)} style={{position:'absolute',top:10,right:10,...S.btn('var(--red-soft)','var(--red)'),padding:'3px 7px',fontSize:11}}><X size={12}/></button>
                    )}
                    <div style={{display:'flex',flexDirection:'column',gap:10}}>
                      <Field label={'Plan '+(idx+1)+' — Nombre *'}>
                        <input value={item.nombre} onChange={e=>updatePlanItem(idx,'nombre',e.target.value)} placeholder="Ej: Prolub acelera tu crecimiento..."/>
                      </Field>
                      <div style={{display:'flex',alignItems:'center',gap:12}}>
                        <span style={{fontSize:12,color:'var(--text2)',fontWeight:500}}>¿Tiene pago?</span>
                        <div style={{display:'flex',gap:7}}>
                          {['Sí','No'].map(v=>(
                            <button key={v} onClick={()=>updatePlanItem(idx,'tienePago',v)}
                              style={{...S.btn(item.tienePago===v?'var(--green-soft)':'var(--bg4)',item.tienePago===v?'var(--green)':'var(--text2)'),padding:'4px 14px',fontSize:12,border:item.tienePago===v?'1px solid rgba(61,214,140,0.3)':'1px solid var(--border2)'}}>{v}</button>
                          ))}
                        </div>
                      </div>
                      {item.tienePago==='Sí'&&(
                        <Field label="¿Qué incluye el pago?">
                          <textarea value={item.descripcionPago} onChange={e=>updatePlanItem(idx,'descripcionPago',e.target.value)} rows={2} style={{resize:'vertical'}} placeholder="Ej: Promotora $1.5M/mes..."/>
                        </Field>
                      )}
                      <Field label="Condiciones del plan">
                        <textarea value={item.condiciones} onChange={e=>updatePlanItem(idx,'condiciones',e.target.value)} rows={2} style={{resize:'vertical'}} placeholder="Condicionado a compra mínima..."/>
                      </Field>
                    </div>
                  </div>
                ))}
              </div>
            </div>
            <div>
              <div style={{fontSize:12,fontWeight:600,color:'var(--text2)',marginBottom:10,textTransform:'uppercase',letterSpacing:'0.05em'}}>Metas por mes — {form.quarter} ({mesesQ(form.quarter).join(' · ')})</div>
              <div style={{display:'grid',gridTemplateColumns:'repeat(3,1fr)',gap:12}}>
                {mesesQ(form.quarter).map((mes,i)=>(
                  <div key={mes} style={{background:'var(--bg3)',borderRadius:10,padding:'12px 14px',display:'flex',flexDirection:'column',gap:8}}>
                    <div style={{fontSize:12,fontWeight:600,color:'var(--accent2)'}}>{mes}</div>
                    <Field label="Meta Venta (COP)"><input type="number" value={form['metaMes'+(i+1)]} onChange={e=>setForm({...form,['metaMes'+(i+1)]:e.target.value})} placeholder="0"/></Field>
                    <Field label="Meta Galones"><input type="number" value={form['metaGalonesMes'+(i+1)]} onChange={e=>setForm({...form,['metaGalonesMes'+(i+1)]:e.target.value})} placeholder="0"/></Field>
                  </div>
                ))}
              </div>
              <div style={{display:'flex',gap:20,marginTop:10,padding:'10px 14px',background:'var(--accent-soft)',borderRadius:8,border:'1px solid rgba(108,99,255,0.2)'}}>
                <span style={{fontSize:13,color:'var(--text2)'}}>Total Q — Venta: <strong style={{color:'var(--accent2)',fontFamily:'var(--mono)'}}>{cop(totalMetaVenta(form))}</strong></span>
                <span style={{fontSize:13,color:'var(--text2)'}}>Galones: <strong style={{color:'var(--accent2)',fontFamily:'var(--mono)'}}>{num(totalMetaGalones(form))}</strong></span>
              </div>
            </div>
            <div style={{background:'var(--bg3)',borderRadius:10,padding:'14px 16px',display:'flex',flexDirection:'column',gap:10}}>
              <div style={{display:'flex',alignItems:'center',gap:12}}>
                <span style={{fontSize:13,fontWeight:600,color:'#06b6d4'}}>¿Tiene CVC?</span>
                <div style={{display:'flex',gap:8}}>
                  {['Sí','No'].map(v=>(
                    <button key={v} onClick={()=>setForm({...form,tieneCVC:v})}
                      style={{...S.btn(form.tieneCVC===v?'rgba(6,182,212,0.2)':'var(--bg4)',form.tieneCVC===v?'#06b6d4':'var(--text2)'),padding:'5px 16px',fontSize:13,border:form.tieneCVC===v?'1px solid rgba(6,182,212,0.4)':'1px solid var(--border2)'}}>{v}</button>
                  ))}
                </div>
              </div>
              {form.tieneCVC==='Sí'&&(
                <div style={{display:'grid',gridTemplateColumns:'1fr 1fr',gap:10}}>
                  <Field label="Monto CVC (COP)"><input type="number" value={form.montoCVC} onChange={e=>setForm({...form,montoCVC:e.target.value})} placeholder="0"/></Field>
                  <Field label="Detalle"><input value={form.detalleCVC} onChange={e=>setForm({...form,detalleCVC:e.target.value})} placeholder="Descripción del CVC..."/></Field>
                </div>
              )}
            </div>
            <div style={{background:'var(--bg3)',borderRadius:10,padding:'14px 16px',display:'flex',flexDirection:'column',gap:10}}>
              <div style={{display:'flex',alignItems:'center',gap:12}}>
                <span style={{fontSize:13,fontWeight:600,color:'#a78bfa'}}>¿Tiene Promotora?</span>
                <div style={{display:'flex',gap:8}}>
                  {['Sí','No'].map(v=>(
                    <button key={v} onClick={()=>setForm({...form,tienePromotora:v})}
                      style={{...S.btn(form.tienePromotora===v?'rgba(168,139,250,0.2)':'var(--bg4)',form.tienePromotora===v?'#a78bfa':'var(--text2)'),padding:'5px 16px',fontSize:13,border:form.tienePromotora===v?'1px solid rgba(168,139,250,0.4)':'1px solid var(--border2)'}}>{v}</button>
                  ))}
                </div>
              </div>
              {form.tienePromotora==='Sí'&&(
                <div style={{display:'grid',gridTemplateColumns:'1fr 1fr',gap:10}}>
                  <Field label="Nombre de la promotora"><input value={form.nombrePromotora} onChange={e=>setForm({...form,nombrePromotora:e.target.value})} placeholder="Nombre completo..."/></Field>
                  <Field label="Monto mensual (COP)"><input type="number" value={form.montoPromotora} onChange={e=>setForm({...form,montoPromotora:e.target.value})} placeholder="0"/></Field>
                </div>
              )}
            </div>
            <Field label="Condiciones generales del acuerdo">
              <textarea value={form.condicionesGenerales||form.condiciones||''} onChange={e=>setForm({...form,condicionesGenerales:e.target.value})} rows={2} style={{resize:'vertical'}} placeholder="Condiciones generales..."/>
            </Field>
            <Field label="Acuerdos especiales">
              <textarea value={form.acuerdos} onChange={e=>setForm({...form,acuerdos:e.target.value})} rows={2} style={{resize:'vertical'}} placeholder="Bonificaciones, descuentos adicionales..."/>
            </Field>
            <Field label="Notas internas">
              <textarea value={form.notas} onChange={e=>setForm({...form,notas:e.target.value})} rows={2} style={{resize:'vertical'}} placeholder="Alertas, oportunidades..."/>
            </Field>
          </div>
          <div style={{display:'flex',gap:10,justifyContent:'flex-end',marginTop:20}}>
            <button onClick={()=>{setModal(false);setEditId(null)}} style={S.btn('var(--bg3)','var(--text2)')}>Cancelar</button>
            <button onClick={submit} style={S.btn('var(--accent)','#fff')}><Check size={15}/> Guardar plan</button>
          </div>
        </Modal>
      )}

      {modalHoja&&(
        <Modal title={'Hoja de vida — '+modalHoja.distribuidor} onClose={()=>{setModalHoja(null);setNuevaNota('')}} wide>
          <div style={{display:'flex',flexDirection:'column',gap:16}}>
            <div style={{display:'flex',gap:8,flexWrap:'wrap'}}>
              <span style={{background:'var(--bg4)',color:'var(--accent2)',fontSize:12,fontWeight:600,padding:'3px 10px',borderRadius:6}}>{modalHoja.quarter} · {modalHoja.anio}</span>
              <Badge label={modalHoja.estado}/>
              {modalHoja.tieneCVC==='Sí'&&<span style={{background:'rgba(6,182,212,0.15)',color:'#06b6d4',fontSize:11,fontWeight:600,padding:'3px 10px',borderRadius:6}}>CVC</span>}
              {modalHoja.tienePromotora==='Sí'&&<span style={{background:'rgba(168,139,250,0.15)',color:'#a78bfa',fontSize:11,fontWeight:600,padding:'3px 10px',borderRadius:6}}>Promotora</span>}
            </div>
            {(modalHoja.planesItems||[]).filter(i=>i.nombre).length>0&&(
              <div>
                <div style={{fontSize:11,color:'var(--text3)',marginBottom:8,textTransform:'uppercase',letterSpacing:'0.05em'}}>Planes del {modalHoja.quarter}</div>
                <div style={{display:'flex',flexDirection:'column',gap:8}}>
                  {(modalHoja.planesItems||[]).filter(i=>i.nombre).map((item,i)=>(
                    <div key={i} style={{background:'var(--bg3)',borderRadius:10,padding:'12px 16px',border:'1px solid var(--border2)'}}>
                      <div style={{display:'flex',alignItems:'center',gap:8,marginBottom:6}}>
                        <span style={{fontWeight:600,fontSize:13,color:'var(--accent2)'}}>{item.nombre}</span>
                        {item.tienePago==='Sí'&&<span style={{fontSize:11,background:'var(--green-soft)',color:'var(--green)',padding:'2px 8px',borderRadius:5,fontWeight:600}}>✓ Con pago</span>}
                      </div>
                      {item.descripcionPago&&<div style={{marginBottom:item.condiciones?8:0}}><span style={{fontSize:11,color:'var(--text3)',textTransform:'uppercase',letterSpacing:'0.04em'}}>Pago incluye: </span><span style={{fontSize:12,color:'var(--text)'}}>{item.descripcionPago}</span></div>}
                      {item.condiciones&&<div><span style={{fontSize:11,color:'var(--text3)',textTransform:'uppercase',letterSpacing:'0.04em'}}>Condiciones: </span><span style={{fontSize:12,color:'var(--text2)'}}>{item.condiciones}</span></div>}
                    </div>
                  ))}
                </div>
              </div>
            )}
            <div>
              <div style={{fontSize:11,color:'var(--text3)',marginBottom:8,textTransform:'uppercase',letterSpacing:'0.05em'}}>Metas por mes</div>
              <div style={{display:'grid',gridTemplateColumns:'repeat(3,1fr)',gap:8}}>
                {mesesQ(modalHoja.quarter).map((mes,i)=>(
                  <div key={mes} style={{background:'var(--bg3)',borderRadius:8,padding:'10px 12px'}}>
                    <div style={{fontSize:11,fontWeight:600,color:'var(--accent2)',marginBottom:4}}>{mes}</div>
                    <div style={{fontSize:12,color:'var(--text2)'}}>Venta: {cop(Number(modalHoja['metaMes'+(i+1)])||0)}</div>
                    <div style={{fontSize:12,color:'var(--text2)'}}>Galones: {num(Number(modalHoja['metaGalonesMes'+(i+1)])||0)}</div>
                  </div>
                ))}
              </div>
            </div>
            {modalHoja.tieneCVC==='Sí'&&<div style={{background:'rgba(6,182,212,0.08)',border:'1px solid rgba(6,182,212,0.2)',borderRadius:10,padding:'12px 16px'}}><div style={{fontSize:12,fontWeight:600,color:'#06b6d4',marginBottom:4}}>CVC</div><div style={{fontSize:13}}>{modalHoja.montoCVC?cop(Number(modalHoja.montoCVC)):''} {modalHoja.detalleCVC}</div></div>}
            {modalHoja.tienePromotora==='Sí'&&<div style={{background:'rgba(168,139,250,0.08)',border:'1px solid rgba(168,139,250,0.2)',borderRadius:10,padding:'12px 16px'}}><div style={{fontSize:12,fontWeight:600,color:'#a78bfa',marginBottom:4}}>Promotora</div><div style={{fontSize:13}}>{modalHoja.nombrePromotora}{modalHoja.montoPromotora&&' — '+cop(Number(modalHoja.montoPromotora))+'/mes'}</div></div>}
            {(modalHoja.condicionesGenerales||modalHoja.condiciones)&&<div><div style={{fontSize:11,color:'var(--text3)',marginBottom:5,textTransform:'uppercase',letterSpacing:'0.05em'}}>Condiciones generales</div><div style={{background:'var(--bg3)',borderRadius:10,padding:'12px 16px',fontSize:13,lineHeight:1.6}}>{modalHoja.condicionesGenerales||modalHoja.condiciones}</div></div>}
            {modalHoja.acuerdos&&<div><div style={{fontSize:11,color:'var(--text3)',marginBottom:5,textTransform:'uppercase',letterSpacing:'0.05em'}}>Acuerdos especiales</div><div style={{background:'var(--green-soft)',border:'1px solid rgba(61,214,140,0.2)',borderRadius:10,padding:'12px 16px',fontSize:13,lineHeight:1.6}}>{modalHoja.acuerdos}</div></div>}
            {modalHoja.notas&&<div><div style={{fontSize:11,color:'var(--text3)',marginBottom:5,textTransform:'uppercase',letterSpacing:'0.05em'}}>Notas internas</div><div style={{background:'var(--yellow-soft)',border:'1px solid rgba(255,209,102,0.2)',borderRadius:10,padding:'12px 16px',fontSize:13,lineHeight:1.6}}>{modalHoja.notas}</div></div>}
            <div>
              <div style={{fontSize:11,color:'var(--text3)',marginBottom:8,textTransform:'uppercase',letterSpacing:'0.05em'}}>Historial de seguimiento</div>
              <div style={{display:'flex',flexDirection:'column',gap:7,marginBottom:10}}>
                {(modalHoja.historial||[]).length===0&&<div style={{fontSize:12,color:'var(--text3)',fontStyle:'italic'}}>Sin notas aún</div>}
                {(modalHoja.historial||[]).map((n,i)=>(
                  <div key={i} style={{display:'flex',gap:10,padding:'9px 12px',background:'var(--bg3)',borderRadius:8}}>
                    <span style={{fontSize:11,color:'var(--text3)',whiteSpace:'nowrap'}}>{n.fecha}</span>
                    <span style={{fontSize:13}}>{n.texto}</span>
                  </div>
                ))}
              </div>
              <div style={{display:'flex',gap:10}}>
                <input value={nuevaNota} onChange={e=>setNuevaNota(e.target.value)} onKeyDown={e=>e.key==='Enter'&&agregarNota(modalHoja.id)} placeholder="Agregar nota de seguimiento..." style={{flex:1}}/>
                <button onClick={()=>agregarNota(modalHoja.id)} style={S.btn('var(--accent)','#fff')}>Agregar</button>
              </div>
            </div>
          </div>
        </Modal>
      )}
    </div>
  )
}

// ═══════════════════════════════════════════════════════
// PENDIENTES
// ═══════════════════════════════════════════════════════
function Pendientes({ data, setData }) {
  const [modal, setModal] = useState(false)
  const [filtro, setFiltro] = useState('')
  const [editId, setEditId] = useState(null)
  const blank = { distribuidor:'', tarea:'', categoria:'', fechaLimite:'', prioridad:'Media', estado:'Pendiente', responsable:'', notas:'' }
  const [form, setForm] = useState(blank)
  const distribuidores = [...new Set([...data.pendientes.map(p=>p.distribuidor),...data.inversiones.map(i=>i.distribuidor)])].sort()
  const lista = data.pendientes.filter(p=>!filtro||p.estado===filtro).sort((a,b)=>['Alta','Media','Baja'].indexOf(a.prioridad)-['Alta','Media','Baja'].indexOf(b.prioridad))

  const submit = () => {
    if(!form.distribuidor||!form.tarea) return
    const entry={...form,id:editId||Date.now()}
    const pendientes=editId?data.pendientes.map(p=>p.id===editId?entry:p):[...data.pendientes,entry]
    const nd={...data,pendientes}; setData(nd); save(nd,editId?{}:{insertar:entry,tipo:'pendientes'}); setModal(false); setEditId(null); setForm(blank)
  }
  const del = id => { const nd={...data,pendientes:data.pendientes.filter(p=>p.id!==id)}; setData(nd); save(nd,{eliminar:id,tipo:'pendientes'}) }
  const edit = p => { setForm({...p}); setEditId(p.id); setModal(true) }
  const toggle = p => {
    const next={'Pendiente':'En curso','En curso':'Listo','Listo':'Cancelado','Cancelado':'Pendiente'}
    const nd={...data,pendientes:data.pendientes.map(x=>x.id===p.id?{...p,estado:next[p.estado]}:x)}; setData(nd); save(nd)
  }
  const counts={P:data.pendientes.filter(p=>p.estado==='Pendiente').length, E:data.pendientes.filter(p=>p.estado==='En curso').length, L:data.pendientes.filter(p=>p.estado==='Listo').length}

  return (
    <div style={{display:'flex',flexDirection:'column',gap:18}}>
      <div style={{display:'flex',gap:10,alignItems:'center',flexWrap:'wrap'}}>
        <div style={{display:'flex',gap:6}}>
          {[['','Todos',data.pendientes.length],['Pendiente','Pendiente',counts.P],['En curso','En curso',counts.E],['Listo','Listo',counts.L]].map(([v,l,c])=>(
            <button key={v} onClick={()=>setFiltro(v)} style={{...S.btn(filtro===v?'var(--accent-soft)':'var(--bg3)',filtro===v?'var(--accent2)':'var(--text2)'),padding:'5px 12px',fontSize:12}}>
              {l} <span style={{background:'var(--bg4)',borderRadius:4,padding:'0 5px',fontSize:11,marginLeft:2}}>{c}</span>
            </button>
          ))}
        </div>
        <button onClick={()=>{setEditId(null);setForm(blank);setModal(true)}} style={{...S.btn('var(--accent)','#fff'),marginLeft:'auto'}}><PlusCircle size={15}/> Nuevo pendiente</button>
      </div>
      <div style={{display:'flex',flexDirection:'column',gap:10}}>
        {lista.length===0&&<div style={{...S.card,padding:40,textAlign:'center',color:'var(--text3)'}}>No hay pendientes</div>}
        {lista.map(p=>(
          <div key={p.id} style={{...S.card,padding:'14px 18px',display:'flex',gap:14,alignItems:'flex-start'}}>
            <button onClick={()=>toggle(p)} style={{marginTop:3,width:22,height:22,borderRadius:'50%',border:`2px solid ${p.estado==='Listo'?'var(--green)':'var(--border2)'}`,background:p.estado==='Listo'?'var(--green-soft)':'transparent',color:'var(--green)',display:'flex',alignItems:'center',justifyContent:'center',cursor:'pointer',flexShrink:0}}>
              {p.estado==='Listo'&&<Check size={11}/>}
            </button>
            <div style={{flex:1,minWidth:0}}>
              <div style={{display:'flex',alignItems:'center',gap:7,flexWrap:'wrap',marginBottom:5}}>
                <span style={{fontWeight:500,fontSize:14,textDecoration:p.estado==='Cancelado'?'line-through':'none',color:p.estado==='Cancelado'?'var(--text3)':'var(--text)'}}>{p.tarea}</span>
                <Badge label={p.prioridad}/><Badge label={p.estado}/>
              </div>
              <div style={{display:'flex',gap:14,flexWrap:'wrap',fontSize:12,color:'var(--text3)'}}>
                <span style={{color:'var(--text2)',fontWeight:500}}>{p.distribuidor}</span>
                {p.categoria&&<span>{p.categoria}</span>}
                {p.fechaLimite&&<span>📅 {String(p.fechaLimite).slice(0,10)}</span>}
                {p.responsable&&<span>👤 {p.responsable}</span>}
              </div>
              {p.notas&&<p style={{marginTop:5,fontSize:12,color:'var(--text3)',borderLeft:'2px solid var(--border2)',paddingLeft:8}}>{p.notas}</p>}
            </div>
            <div style={{display:'flex',gap:6}}>
              <button onClick={()=>edit(p)} style={{...S.btn('var(--bg3)','var(--text2)'),padding:'4px 8px'}}><Edit2 size={13}/></button>
              <button onClick={()=>del(p.id)} style={{...S.btn('var(--red-soft)','var(--red)'),padding:'4px 8px'}}><Trash2 size={13}/></button>
            </div>
          </div>
        ))}
      </div>
      {modal&&(
        <Modal title={editId?'Editar pendiente':'Nuevo pendiente'} onClose={()=>{setModal(false);setEditId(null)}}>
          <div style={{display:'grid',gridTemplateColumns:'1fr 1fr',gap:14}}>
            <Field label="Distribuidor *" span>
              <input list="dist-pend" value={form.distribuidor} onChange={e=>setForm({...form,distribuidor:e.target.value})} placeholder="Nombre del distribuidor"/>
              <datalist id="dist-pend">{distribuidores.map(d=><option key={d} value={d}/>)}</datalist>
            </Field>
            <Field label="Tarea *" span><input value={form.tarea} onChange={e=>setForm({...form,tarea:e.target.value})} placeholder="Describe la tarea..."/></Field>
            <Field label="Categoría"><input value={form.categoria} onChange={e=>setForm({...form,categoria:e.target.value})} placeholder="Ej: Seguimiento..."/></Field>
            <Field label="Fecha límite"><input type="date" value={form.fechaLimite} onChange={e=>setForm({...form,fechaLimite:e.target.value})}/></Field>
            <Field label="Prioridad"><select value={form.prioridad} onChange={e=>setForm({...form,prioridad:e.target.value})}>{PRIORIDADES.map(p=><option key={p}>{p}</option>)}</select></Field>
            <Field label="Estado"><select value={form.estado} onChange={e=>setForm({...form,estado:e.target.value})}>{ESTADOS_PEND.map(s=><option key={s}>{s}</option>)}</select></Field>
            <Field label="Responsable"><input value={form.responsable} onChange={e=>setForm({...form,responsable:e.target.value})} placeholder="Nombre..."/></Field>
            <Field label="Notas" span><textarea value={form.notas} onChange={e=>setForm({...form,notas:e.target.value})} rows={2} style={{resize:'vertical'}} placeholder="Detalles adicionales..."/></Field>
          </div>
          <div style={{display:'flex',gap:10,justifyContent:'flex-end',marginTop:20}}>
            <button onClick={()=>{setModal(false);setEditId(null)}} style={S.btn('var(--bg3)','var(--text2)')}>Cancelar</button>
            <button onClick={submit} style={S.btn('var(--accent)','#fff')}><Check size={15}/> Guardar</button>
          </div>
        </Modal>
      )}
    </div>
  )
}

// ═══════════════════════════════════════════════════════
// APOYO CIERRE
// ═══════════════════════════════════════════════════════
function ApoyoCierre({ data, setData, usuario }) {
  const [mesActivo, setMesActivo] = useState('')
  const [comercialDetalle, setComercialDetalle] = useState(null)
  const [comercialActivo, setComercialActivo] = useState(null)
  const [modalAsignacion, setModalAsignacion] = useState(false)
  const [modalRedencion, setModalRedencion] = useState(false)
  const [enviandoEmail, setEnviandoEmail] = useState(false)
  const [formAsig, setFormAsig] = useState({ comercial:'', distribuidor:'', mes:'', anio:Number(ANIO_ACTUAL), monto:'' })
  const [formRed, setFormRed] = useState({ cliente:'', producto:'', valor:'', notas:'', copiarJefe:false })

  const SHEETS_URL = 'https://script.google.com/macros/s/AKfycbxpXwPP9P6Ik_WTXvoUKCscTZz2lbAARt_NV-2UUY-4bzajnIpEUcigT0VUrLklbKWI/exec'

  const _canalActual = usuario?.id || 'distribucion'
  const EMAILS = EMAILS_POR_CANAL[_canalActual] || EMAILS_POR_CANAL.distribucion
  const JEFES_CANAL = JEFES_POR_CANAL[_canalActual] || {}
  const EMAIL_JEFE = 'epabon@gulfcolombia.com'

  // Emails por unidad para notificaciones de tareas
  const EMAILS_UNIDAD = {
    industria:    'epabon@gulfcolombia.com',
    distribucion: 'msilva@prolub.com.co',
    zonas:        'msilva@prolub.com.co',
    diseno:       'aalvarado@gulfcolombia.com',
    lider:        'epabon@gulfcolombia.com',
  }

  const apoyos = data.apoyoCierre || []
  const redenciones = data.redenciones || []
  const distribuidores = [...new Set(data.inversiones.map(i=>i.distribuidor))].sort()
  const comerciales = [...new Set(apoyos.map(a=>a.comercial))].sort()
  const apoyosFiltrados = mesActivo ? apoyos.filter(a=>a.mes===mesActivo) : apoyos

  const getSaldo = (comercial, mes) => {
    const asig = apoyos.filter(a=>a.comercial===comercial&&(!mes||a.mes===mes)).reduce((s,a)=>s+(Number(a.monto)||0),0)
    const redim = redenciones.filter(r=>r.comercial===comercial&&(!mes||r.mes===mes)).reduce((s,r)=>s+(Number(r.valor)||0),0)
    return { asignado:asig, redimido:redim, saldo:asig-redim }
  }

  const guardarAsignacion = () => {
    if(!formAsig.comercial||!formAsig.mes||!formAsig.monto) return
    const nueva = { id:Date.now(), ...formAsig, monto:Number(formAsig.monto), anio:Number(formAsig.anio) }
    const nd = {...data, apoyoCierre:[...apoyos, nueva]}
    setData(nd); save(nd)
    setModalAsignacion(false)
    setFormAsig({ comercial:'', distribuidor:'', mes:'', anio:Number(ANIO_ACTUAL), monto:'' })
  }

  const guardarRedencion = async () => {
    if(!comercialActivo||!formRed.producto||!formRed.valor) return
    const saldoActual = getSaldo(comercialActivo.comercial, mesActivo||comercialActivo.mes)
    const nuevaSaldo = saldoActual.saldo - Number(formRed.valor)
    const nueva = {
      id: Date.now(),
      comercial: comercialActivo.comercial,
      distribuidor: comercialActivo.distribuidor,
      mes: mesActivo||comercialActivo.mes||'',
      anio: comercialActivo.anio||Number(ANIO_ACTUAL),
      cliente: formRed.cliente,
      producto: formRed.producto,
      valor: Number(formRed.valor),
      notas: formRed.notas,
      fecha: new Date().toLocaleDateString('es-CO'),
    }
    const nd = {...data, redenciones:[...redenciones, nueva]}
    setData(nd); save(nd)
    setModalRedencion(false)
    setFormRed({ cliente:'', producto:'', valor:'', notas:'', copiarJefe:false })

    const emailDest = EMAILS[comercialActivo.comercial]
    if(emailDest) {
      setEnviandoEmail(true)
      try {
        enviarViaJsonp(SHEETS_URL, {
            accion: 'enviar_correo',
            destinatario: emailDest,
            copia: EMAIL_JEFE,
            copiaJefe: formRed.copiarJefe ? Object.values(JEFES_CANAL).join(',') : '',
            comercial: comercialActivo.comercial,
            cliente: formRed.cliente,
            producto: formRed.producto,
            valorRedimido: Number(formRed.valor),
            nuevoSaldo: nuevaSaldo,
            mes: mesActivo||comercialActivo.mes||'',
            fecha: nueva.fecha,
            notas: formRed.notas,
          })
      } catch(e) { console.error('Error enviando email:', e) }
      setEnviandoEmail(false)
    }
  }

  const delAsig = id => { const nd={...data,apoyoCierre:apoyos.filter(a=>a.id!==id)};setData(nd);save(nd) }
  const delRed = id => { const nd={...data,redenciones:redenciones.filter(r=>r.id!==id)};setData(nd);save(nd) }

  const resumenComerciales = comerciales.map(c=>{
    const asigRows = mesActivo ? apoyos.filter(a=>a.comercial===c&&a.mes===mesActivo) : apoyos.filter(a=>a.comercial===c)
    const redsRows = mesActivo ? redenciones.filter(r=>r.comercial===c&&r.mes===mesActivo) : redenciones.filter(r=>r.comercial===c)
    const meses_c = [...new Set(asigRows.map(a=>a.mes))]
    const totalAsig = asigRows.reduce((s,a)=>s+(Number(a.monto)||0),0)
    const totalRedim = redsRows.reduce((s,r)=>s+(Number(r.valor)||0),0)
    return { comercial:c, meses:meses_c, totalAsig, totalRedim, saldo:totalAsig-totalRedim, redsRows, asigRows }
  }).filter(c=>!mesActivo||c.asigRows.length>0)

  const totalAsig = apoyosFiltrados.reduce((s,a)=>s+(Number(a.monto)||0),0)
  const totalRedim = redenciones.filter(r=>!mesActivo||r.mes===mesActivo).reduce((s,r)=>s+(Number(r.valor)||0),0)

  return (
    <div style={{display:'flex',flexDirection:'column',gap:18}}>
      {enviandoEmail&&<div style={{position:'fixed',top:70,right:24,background:'var(--accent)',color:'#fff',padding:'10px 18px',borderRadius:10,fontSize:13,zIndex:400}}>✉️ Enviando correo...</div>}
      <div style={{display:'flex',gap:10,alignItems:'center',flexWrap:'wrap'}}>
        <select value={mesActivo} onChange={e=>setMesActivo(e.target.value)} style={{width:160}}>
          <option value="">Todos los meses</option>
          {MESES.map(m=><option key={m}>{m}</option>)}
        </select>
        {mesActivo&&<button onClick={()=>setMesActivo('')} style={{...S.btn('var(--bg3)','var(--text2)'),padding:'5px 10px',fontSize:12}}>✕</button>}
        <button onClick={()=>setModalAsignacion(true)} style={{...S.btn('var(--accent)','#fff'),marginLeft:'auto'}}>
          <PlusCircle size={15}/> Asignar apoyo
        </button>
      </div>
      <div style={{display:'grid',gridTemplateColumns:'repeat(3,1fr)',gap:12}}>
        <KpiCard icon={DollarSign} label="Total asignado" value={cop(totalAsig)} sub={mesActivo||'Todos los meses'}/>
        <KpiCard icon={TrendingUp} label="Total redimido" value={cop(totalRedim)} accent="var(--orange)"/>
        <KpiCard icon={BarChart2} label="Saldo disponible" value={cop(totalAsig-totalRedim)} accent={totalAsig-totalRedim<0?'var(--red)':'var(--green)'}/>
      </div>
      <div style={{display:'flex',flexDirection:'column',gap:12}}>
        {resumenComerciales.length===0&&(
          <div style={{...S.card,padding:40,textAlign:'center',color:'var(--text3)'}}>No hay apoyos registrados. Usa <strong>Asignar apoyo</strong>.</div>
        )}
        {resumenComerciales.map((c,i)=>{
          const pct = c.totalAsig>0?(c.totalRedim/c.totalAsig)*100:0
          const expandido = comercialDetalle===c.comercial
          return (
            <div key={i} style={{...S.card}}>
              <div style={{padding:'14px 20px',display:'flex',alignItems:'center',gap:14,cursor:'pointer'}} onClick={()=>setComercialDetalle(expandido?null:c.comercial)}>
                <div style={{width:40,height:40,borderRadius:10,background:'var(--accent-soft)',display:'flex',alignItems:'center',justifyContent:'center',fontSize:16,fontWeight:700,color:'var(--accent2)',flexShrink:0}}>
                  {c.comercial[0]}
                </div>
                <div style={{flex:1,minWidth:0}}>
                  <div style={{display:'flex',alignItems:'center',gap:10,marginBottom:4}}>
                    <span style={{fontWeight:700,fontSize:15}}>{c.comercial}</span>
                    {EMAILS[c.comercial]&&<span style={{fontSize:11,color:'var(--text3)'}}>{EMAILS[c.comercial]}</span>}
                    <span style={{fontSize:11,background:'var(--bg4)',color:'var(--text2)',padding:'2px 8px',borderRadius:5}}>{c.meses.join(' · ')}</span>
                  </div>
                  <div style={{display:'flex',alignItems:'center',gap:10}}>
                    <div style={{flex:1,height:6,background:'var(--bg4)',borderRadius:3}}>
                      <div style={{width:Math.min(pct,100)+'%',height:'100%',background:pct>100?'var(--red)':pct>80?'var(--yellow)':'var(--orange)',borderRadius:3}}/>
                    </div>
                    <span style={{fontSize:12,color:'var(--text2)',whiteSpace:'nowrap'}}>
                      <strong style={{color:'var(--orange)',fontFamily:'var(--mono)'}}>{cop(c.totalRedim)}</strong>
                      <span style={{color:'var(--text3)'}}> / {cop(c.totalAsig)}</span>
                      <span style={{marginLeft:8,color:c.saldo<0?'var(--red)':'var(--green)',fontFamily:'var(--mono)',fontWeight:600}}> Saldo: {cop(c.saldo)}</span>
                    </span>
                  </div>
                </div>
                <div style={{display:'flex',gap:8,alignItems:'center'}}>
                  <button onClick={e=>{e.stopPropagation();
                    setComercialActivo({comercial:c.comercial,distribuidor:'',mes:mesActivo||c.meses[0]||'',anio:Number(ANIO_ACTUAL)})
                    setModalRedencion(true)
                  }} style={{...S.btn('var(--orange)','#fff'),fontSize:12,padding:'6px 14px'}}>
                    + Redención
                  </button>
                  <span style={{fontSize:14,color:'var(--text3)',transform:expandido?'rotate(180deg)':'rotate(0deg)'}}>▼</span>
                </div>
              </div>
              {expandido&&(
                <div style={{borderTop:'1px solid var(--border)',padding:'16px 20px',display:'flex',flexDirection:'column',gap:14}}>
                  <div>
                    <div style={{fontSize:10,color:'var(--text3)',textTransform:'uppercase',letterSpacing:'0.05em',marginBottom:8}}>Asignaciones</div>
                    <div style={{display:'flex',flexDirection:'column',gap:5}}>
                      {c.asigRows.map((a,j)=>(
                        <div key={j} style={{display:'flex',justifyContent:'space-between',alignItems:'center',padding:'7px 12px',background:'var(--bg3)',borderRadius:8}}>
                          <div>
                            <span style={{fontSize:12,fontWeight:500}}>{a.mes} {a.anio}</span>
                            {a.distribuidor&&<span style={{fontSize:11,color:'var(--text3)',marginLeft:8}}>→ {a.distribuidor}</span>}
                          </div>
                          <div style={{display:'flex',alignItems:'center',gap:8}}>
                            <span style={{fontFamily:'var(--mono)',fontWeight:600,color:'var(--accent2)'}}>{cop(a.monto)}</span>
                            <button onClick={()=>{if(window.confirm('¿Eliminar esta asignación de $'+a.monto.toLocaleString('es-CO')+'?'))delAsig(a.id)}} style={{...S.btn('var(--red)','#fff'),padding:'5px 10px',fontSize:12,fontWeight:600}}>🗑️ Eliminar</button>
                          </div>
                        </div>
                      ))}
                    </div>
                  </div>
                  {c.redsRows.length>0&&(
                    <div>
                      <div style={{fontSize:10,color:'var(--text3)',textTransform:'uppercase',letterSpacing:'0.05em',marginBottom:8}}>Redenciones por cliente</div>
                      {[...new Set(c.redsRows.map(r=>r.cliente||r.distribuidor||'Sin cliente'))].map(cliente=>{
                        const redsCliente = c.redsRows.filter(r=>(r.cliente||r.distribuidor||'Sin cliente')===cliente)
                        const totalCliente = redsCliente.reduce((s,r)=>s+(Number(r.valor)||0),0)
                        return (
                          <div key={cliente} style={{marginBottom:10,background:'var(--bg3)',borderRadius:10,overflow:'hidden'}}>
                            <div style={{padding:'8px 14px',display:'flex',justifyContent:'space-between',alignItems:'center',borderBottom:'1px solid var(--border)'}}>
                              <span style={{fontSize:12,fontWeight:600,color:'var(--accent2)'}}>👤 {cliente}</span>
                              <span style={{fontFamily:'var(--mono)',fontSize:12,fontWeight:600,color:'var(--orange)'}}>{cop(totalCliente)}</span>
                            </div>
                            {redsCliente.map((r,j)=>(
                              <div key={j} style={{display:'flex',justifyContent:'space-between',alignItems:'flex-start',padding:'7px 14px',borderBottom:j<redsCliente.length-1?'1px solid var(--border)':'none'}}>
                                <div style={{flex:1,minWidth:0}}>
                                  <div style={{fontSize:12,fontWeight:500}}>{r.producto}</div>
                                  <div style={{fontSize:11,color:'var(--text3)'}}>{r.fecha} {r.mes&&'· '+r.mes}</div>
                                  {r.notas&&<div style={{fontSize:11,color:'var(--text3)'}}>{r.notas}</div>}
                                </div>
                                <div style={{display:'flex',alignItems:'center',gap:7,flexShrink:0,marginLeft:10}}>
                                  <span style={{fontFamily:'var(--mono)',fontWeight:600,color:'var(--orange)'}}>{cop(r.valor)}</span>
                                  <button onClick={()=>delRed(r.id)} style={{...S.btn('var(--red-soft)','var(--red)'),padding:'3px 6px'}}><Trash2 size={11}/></button>
                                </div>
                              </div>
                            ))}
                          </div>
                        )
                      })}
                    </div>
                  )}
                  {c.redsRows.length===0&&<div style={{fontSize:12,color:'var(--text3)',fontStyle:'italic'}}>Sin redenciones aún</div>}
                </div>
              )}
            </div>
          )
        })}
      </div>

      {modalAsignacion&&(
        <Modal title="Asignar apoyo de cierre" onClose={()=>setModalAsignacion(false)}>
          <div style={{display:'flex',flexDirection:'column',gap:14}}>
            <Field label="Comercial *">
              <input list="comerciales-list" value={formAsig.comercial} onChange={e=>setFormAsig({...formAsig,comercial:e.target.value})} placeholder="Nombre del comercial"/>
              <datalist id="comerciales-list">{comerciales.map(c=><option key={c} value={c}/>)}</datalist>
            </Field>
            <Field label="Distribuidor">
              <input list="dist-apoyo" value={formAsig.distribuidor} onChange={e=>setFormAsig({...formAsig,distribuidor:e.target.value})} placeholder="Ej: LUBRICAFE S.A.S."/>
              <datalist id="dist-apoyo">{distribuidores.map(d=><option key={d} value={d}/>)}</datalist>
            </Field>
            <div style={{display:'grid',gridTemplateColumns:'1fr 1fr',gap:12}}>
              <Field label="Mes *"><select value={formAsig.mes} onChange={e=>setFormAsig({...formAsig,mes:e.target.value})}><option value="">Selecciona...</option>{MESES.map(m=><option key={m}>{m}</option>)}</select></Field>
              <Field label="Año"><input type="number" value={formAsig.anio} onChange={e=>setFormAsig({...formAsig,anio:e.target.value})} placeholder={ANIO_ACTUAL}/></Field>
            </div>
            <Field label="Monto asignado (COP) *"><input type="number" value={formAsig.monto} onChange={e=>setFormAsig({...formAsig,monto:e.target.value})} placeholder="Ej: 1200000"/></Field>
          </div>
          <div style={{display:'flex',gap:10,justifyContent:'flex-end',marginTop:20}}>
            <button onClick={()=>setModalAsignacion(false)} style={S.btn('var(--bg3)','var(--text2)')}>Cancelar</button>
            <button onClick={guardarAsignacion} style={S.btn('var(--accent)','#fff')}><Check size={15}/> Guardar</button>
          </div>
        </Modal>
      )}

      {modalRedencion&&comercialActivo&&(
        <Modal title={'Registrar redención — '+comercialActivo.comercial} onClose={()=>setModalRedencion(false)}>
          <div style={{padding:'10px 14px',background:'var(--bg3)',borderRadius:8,marginBottom:14,fontSize:12,color:'var(--text2)',display:'flex',alignItems:'center',gap:10,flexWrap:'wrap'}}>
            <span>Comercial: <strong>{comercialActivo.comercial}</strong></span>
            {(mesActivo||comercialActivo.mes)&&<span>· Mes: <strong>{mesActivo||comercialActivo.mes}</strong></span>}
            {(()=>{ const s = getSaldo(comercialActivo.comercial, mesActivo||comercialActivo.mes); return s.asignado>0 ? <span>· Saldo: <strong style={{color:s.saldo<0?'var(--red)':'var(--green)'}}>{cop(s.saldo)}</strong></span> : null })()}
            {EMAILS[comercialActivo.comercial]&&<span style={{color:'var(--text3)'}}>· ✉️ {EMAILS[comercialActivo.comercial]}</span>}
          </div>
          <div style={{display:'flex',flexDirection:'column',gap:14}}>
            <Field label="Cliente que redime *">
              <input list="clientes-red" value={formRed.cliente} onChange={e=>setFormRed({...formRed,cliente:e.target.value})} placeholder="Ej: LUBRICAFE S.A.S...."/>
              <datalist id="clientes-red">{distribuidores.map(d=><option key={d} value={d}/>)}</datalist>
            </Field>
            <Field label="Producto / Concepto redimido *"><input value={formRed.producto} onChange={e=>setFormRed({...formRed,producto:e.target.value})} placeholder="Ej: Producto Plan Expreso..."/></Field>
            <Field label="Valor redimido (COP) *"><input type="number" value={formRed.valor} onChange={e=>setFormRed({...formRed,valor:e.target.value})} placeholder="0"/></Field>
            <Field label="Notas"><textarea value={formRed.notas} onChange={e=>setFormRed({...formRed,notas:e.target.value})} rows={2} style={{resize:'vertical'}} placeholder="Observaciones..."/></Field>
          </div>
          <div style={{background:'rgba(255,159,67,0.08)',border:'1px solid rgba(255,159,67,0.2)',borderRadius:8,padding:'8px 12px',fontSize:11,color:'var(--orange)',marginTop:14}}>
            ✉️ Al registrar se enviará correo automático a <strong>{EMAILS[comercialActivo.comercial]||'comercial'}</strong> con copia al líder
          </div>
          <div style={{display:'flex',gap:10,justifyContent:'flex-end',marginTop:14}}>
            <button onClick={()=>setModalRedencion(false)} style={S.btn('var(--bg3)','var(--text2)')}>Cancelar</button>
            <button onClick={guardarRedencion} style={S.btn('var(--orange)','#fff')}><Check size={15}/> Registrar y enviar correo</button>
          </div>
        </Modal>
      )}
    </div>
  )
}

// ═══════════════════════════════════════════════════════
// EXPORTAR EXCEL
// ═══════════════════════════════════════════════════════
function exportarExcel(data) {
  const wb = XLSX.utils.book_new()
  const ws1 = XLSX.utils.json_to_sheet(data.inversiones.map(i=>({ Fecha:i.fecha, 'Año':i.anio, Mes:i.mes, Distribuidor:i.distribuidor, 'Tipo Plan':i.tipoPlan, Concepto:i.concepto, 'Inversión COP':i.inversion, 'Galones Plan':i.galonesPlan||'', Notas:i.notas })))
  ws1['!cols']=[12,8,12,25,22,20,16,12,30].map(w=>({wch:w}))
  XLSX.utils.book_append_sheet(wb,ws1,'Inversiones')
  const ws2 = XLSX.utils.json_to_sheet(data.ventas.map(v=>({ 'Año':v.anio, Mes:v.mes, Distribuidor:v.distribuidor, Galones:v.galones, 'Venta Neta COP':v.ventaNeta, 'Precio por Galón':v.galones>0?Math.round(v.ventaNeta/v.galones):0 })))
  ws2['!cols']=[8,12,25,12,16,16].map(w=>({wch:w}))
  XLSX.utils.book_append_sheet(wb,ws2,'Ventas')
  const ws3 = XLSX.utils.json_to_sheet(data.presupuestos.map(p=>{ const inv=data.inversiones.filter(i=>normMes(i.mes)===normMes(p.mes)&&i.anio===p.anio).reduce((s,i)=>s+(i.inversion||0),0); return {'Año':p.anio,Mes:p.mes,'Presupuesto COP':p.monto,'Invertido COP':inv,'Diferencia':inv-p.monto,'% Ejec':p.monto>0?((inv/p.monto)*100).toFixed(1)+'%':'0%'} }))
  ws3['!cols']=[8,12,16,14,14,10].map(w=>({wch:w}))
  XLSX.utils.book_append_sheet(wb,ws3,'Presupuesto')
  const ws4 = XLSX.utils.json_to_sheet(data.planes.map(p=>({ Distribuidor:p.distribuidor, 'Año':p.anio, Quarter:p.quarter, Estado:p.estado, 'Tipos de Plan':(p.tiposPlan||[]).join(', '), 'Meta Galones':p.metaGalones, 'Meta Venta COP':p.metaVenta, Condiciones:p.condiciones, Acuerdos:p.acuerdos, Notas:p.notas })))
  ws4['!cols']=[25,8,8,15,30,14,16,40,40,30].map(w=>({wch:w}))
  XLSX.utils.book_append_sheet(wb,ws4,'Planes')
  const ws5 = XLSX.utils.json_to_sheet(data.pendientes.map(p=>({ Distribuidor:p.distribuidor, Tarea:p.tarea, Categoria:p.categoria, 'Fecha Limite':p.fechaLimite, Prioridad:p.prioridad, Estado:p.estado, Responsable:p.responsable, Notas:p.notas })))
  ws5['!cols']=[22,35,16,13,10,12,16,28].map(w=>({wch:w}))
  XLSX.utils.book_append_sheet(wb,ws5,'Pendientes')
  const ws6 = XLSX.utils.json_to_sheet((data.gastosPresupuesto||[]).filter(g=>g.mes||g.gasto).map((g,i)=>({'id':g.id||Date.now()+i,'año':g.anio||Number(ANIO_ACTUAL),'Mes':g.mes||'','Gasto (Nom. Producto, Cliente)':g.gasto||'','Valor Factura':Number(g.valorFactura)||0,'Canal':g.canal||'','Observación (ATJ)':g.observacion||'','Estado':g.estado||'Pendiente','Centro de Costos':g.centroCostos||'','Orden de Compra':g.ordenCompra||'','NIT Proveedor':g.nitProveedor||'','Nom. Proveedor':g.nomProveedor||'','Doc. Cargado':g.docCargado||'','Obs. Katherine':g.obsKatherine||'','notas':g.notas||''})))
  ws6['!cols']=[14,8,12,35,16,10,25,12,16,14,14,18,10,18,20].map(w=>({wch:w}))
  XLSX.utils.book_append_sheet(wb,ws6,'GASTOS_PRESUPUESTO')
  XLSX.writeFile(wb,`Tracker_${new Date().toISOString().slice(0,10)}.xlsx`)
}

// ═══════════════════════════════════════════════════════
// IMPORTAR EXCEL
// ═══════════════════════════════════════════════════════
function parsearExcel(file, data, setData, onDone) {
  const reader = new FileReader()
  reader.onload = e => {
    try {
      const wb = XLSX.read(e.target.result, {type:'array'})
      const importados = {}
      const leer = name => {
        const ws = wb.Sheets[name] || wb.Sheets[wb.SheetNames.find(n=>n.toLowerCase().includes(name.toLowerCase()))]
        return ws ? XLSX.utils.sheet_to_json(ws, {defval:''}) : null
      }
      const primeraRows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], {defval:''})
      const cols0 = primeraRows[0] ? Object.keys(primeraRows[0]) : []
      const esInv   = cols0.some(c=>c.toLowerCase().includes('distribuidor'))
      const esGasto = cols0.some(c=>c.toLowerCase().includes('gasto')||c.toLowerCase().includes('nom. producto')||c.toLowerCase().includes('valor factura'))

      const invRows = leer('Inversiones') || (esInv && !esGasto ? primeraRows : null)
      if(invRows?.length) {
        const nuevas=invRows.filter(r=>r['Distribuidor']||r['distribuidor']).map((r,i)=>({
          id:Date.now()+i, fecha:String(r['Fecha']||''),
          anio:Number(r['Año']||r['Ano']||r['año']||Number(ANIO_ACTUAL)), mes:normMes(String(r['Mes']||'').trim()),
          distribuidor:String(r['Distribuidor']||r['distribuidor']||'').trim(),
          tipoPlan:String(r['Tipo Plan']||'').trim(), concepto:String(r['Concepto']||'').trim(),
          inversion:parseN(r['Inversión COP']||r['Inversion COP']||r['Inversión']||r['Inversion']||0),
          galonesPlan:r['Galones Plan']?parseN(r['Galones Plan']):'',
          notas:String(r['Notas']||'').trim(),
        }))
        if(nuevas.length){data={...data,inversiones:[...data.inversiones,...nuevas]};importados.Inversiones=nuevas.length}
      }
      const ventRows = leer('Ventas') || leer('Hoja2')
      if(ventRows?.length) {
        const nuevas=ventRows.filter(r=>r['Distribuidor']||r['distribuidor']).map((r,i)=>({
          id:Date.now()+10000+i,
          anio:Number(r['Año']||r['Ano']||r['año']||Number(ANIO_ACTUAL)),
          mes:normMes(String(r['Mes']||r['mes']||'').trim()),
          distribuidor:String(r['Distribuidor']||r['distribuidor']||'').trim(),
          galones:parseN(r['Galones']||r['galones']||0),
          ventaNeta:parseN(r['Venta Neta']||r['Venta Neta COP']||r['ventaNeta']||0),
          notas:'',
        }))
        if(nuevas.length){data={...data,ventas:[...data.ventas,...nuevas]};importados.Ventas=nuevas.length}
      }
      const presRows = leer('Presupuesto')
      if(presRows?.length) {
        const nuevas=presRows.filter(r=>r['Mes']||r['mes']).map((r,i)=>({
          id:Date.now()+20000+i, anio:Number(r['Año']||r['Ano']||Number(ANIO_ACTUAL)),
          mes:normMes(String(r['Mes']||r['mes']||'').trim()), monto:parseN(r['Presupuesto COP']||r['Presupuesto']||0),
        }))
        if(nuevas.length){data={...data,presupuestos:[...data.presupuestos,...nuevas]};importados.Presupuesto=nuevas.length}
      }
      const planRows = leer('Planes')
      if(planRows?.length) {
        const nuevas=planRows.filter(r=>r['Distribuidor']||r['distribuidor']).map((r,i)=>({
          id:Date.now()+30000+i, distribuidor:String(r['Distribuidor']||r['distribuidor']||'').trim(),
          anio:Number(r['Año']||r['Ano']||Number(ANIO_ACTUAL)), quarter:r['Quarter']||'Q1', estado:r['Estado']||'Activo',
          tiposPlan:String(r['Tipos de Plan']||'').split(',').map(s=>s.trim()).filter(Boolean),
          metaGalones:parseN(r['Meta Galones']||0), metaVenta:parseN(r['Meta Venta COP']||0),
          condiciones:String(r['Condiciones']||''), acuerdos:String(r['Acuerdos']||''),
          notas:String(r['Notas']||''), historial:[],
        }))
        if(nuevas.length){data={...data,planes:[...data.planes,...nuevas]};importados.Planes=nuevas.length}
      }
      const pendRows = leer('Pendientes')
      if(pendRows?.length) {
        const nuevas=pendRows.filter(r=>r['Distribuidor']||r['distribuidor']).map((r,i)=>({
          id:Date.now()+40000+i, distribuidor:String(r['Distribuidor']||r['distribuidor']||'').trim(),
          tarea:String(r['Tarea']||r['Tarea / Pendiente']||'').trim(),
          categoria:String(r['Categoria']||r['Categoría']||'').trim(),
          fechaLimite:String(r['Fecha Limite']||r['Fecha Límite']||''),
          prioridad:String(r['Prioridad']||'Media'), estado:String(r['Estado']||'Pendiente'),
          responsable:String(r['Responsable']||''), notas:String(r['Notas']||''),
        }))
        if(nuevas.length){data={...data,pendientes:[...data.pendientes,...nuevas]};importados.Pendientes=nuevas.length}
      }
      const gastosRows = leer('Presupuesto Mercadeo') || leer('Presupuesto Gastos') || leer('Control Presupuesto') || (esGasto ? primeraRows : null)
      if(gastosRows?.length) {
        const nuevas=gastosRows
          .filter(r=>(r['Gasto (Nom. Producto, Cliente)']||r['Gasto'])&&r['Gasto (Nom. Producto, Cliente)']!=='Gasto (Nom. Producto, Cliente)')
          .map((r,i)=>{
            const docCargado = r['\u00bfDocumento Cargado a la Carpeta?']||r['Documento Cargado']
            const estadoRaw = String(r['Estado']||'')
            let estado = 'Pendiente'
            if(estadoRaw && !estadoRaw.startsWith('=IF') && !estadoRaw.startsWith('=if')) {
              estado = estadoRaw.trim()
            } else {
              estado = (docCargado===true||docCargado==='TRUE'||docCargado==='true'||docCargado==='Sí') ? 'Ingresado' : 'Pendiente'
            }
            const rawVal = r['Valor Factura']
            let valorFactura = 0
            if(typeof rawVal==='number') valorFactura = Math.abs(rawVal)
            else if(rawVal && !String(rawVal).startsWith('=')) valorFactura = parseN(rawVal)
            return {
              id: Date.now()+50000+i,
              anio: Number(r['Año']||r['Ano']||Number(ANIO_ACTUAL)),
              mes: normMes(String(r['Mes']||'Sin mes').trim()),
              gasto: String(r['Gasto (Nom. Producto, Cliente)']||r['Gasto']||'').trim(),
              valorFactura,
              canal: String(r['Canal']||'').trim(),
              observacion: String(r['Observación (ATJ, otros)']||r['Observacion']||'').trim(),
              estado,
              centroCostos: String(r['Centro de Costos']||'').trim(),
              ordenCompra: String(r['Orden de Compra']||'').trim(),
              nitProveedor: String(r['Nit Proveedor']||'').trim(),
              nomProveedor: String(r['Nom. Proveedor']||'').trim(),
              docCargado: (docCargado===true||docCargado==='TRUE'||docCargado==='Sí') ? 'Sí' : 'No',
              obsKatherine: String(r['Observación Katherine']||r['Observacion Katherine']||'').trim(),
              notas: '',
            }
          }).filter(r=>r.gasto)
        if(nuevas.length){
          data={...data,gastosPresupuesto:[...(data.gastosPresupuesto||[]),...nuevas]}
          importados['Presupuesto gastos']=nuevas.length
        }
      }
      setData(data);save(data)
      onDone({importados,errores:[]})
    } catch(err) { onDone({importados:{},errores:['Error: '+err.message]}) }
  }
  reader.readAsArrayBuffer(file)
}

// ═══════════════════════════════════════════════════════
// ASISTENTE IA
// ═══════════════════════════════════════════════════════
function Asistente({ data, setData, onClose }) {
  const [msgs, setMsgs] = useState([{ role:'assistant', content:'¡Hola! Soy Proli 🤖, tu asistente de PROLI Marketing 360. Puedo ayudarte a revisar datos, inversión, ventas, pendientes y proyectos. ¿Qué quieres revisar hoy?' }])
  const [input, setInput] = useState('')
  const [loading, setLoading] = useState(false)
  const bottomRef = useRef(null)
  useEffect(()=>{ bottomRef.current?.scrollIntoView({behavior:'smooth'}) },[msgs])

  const resumen = () => JSON.stringify({
    totalInversiones: data.inversiones.reduce((s,i)=>s+(i.inversion||0),0),
    totalVentaNeta: data.ventas.reduce((s,v)=>s+(v.ventaNeta||0),0),
    pendientesAbiertos: data.pendientes.filter(p=>p.estado!=='Listo'&&p.estado!=='Cancelado').length,
    planesActivos: data.planes.filter(p=>p.estado==='Activo').length,
    distribuidores: [...new Set(data.inversiones.map(i=>i.distribuidor))],
    ultimasInversiones: data.inversiones.slice(-5),
    presupuestos: data.presupuestos,
  })

  const ejecutar = (accionStr, currentData) => {
    try {
      const obj = JSON.parse(accionStr)
      if(obj.tipo==='crear_pendiente'){
        const nuevo={id:Date.now(),distribuidor:obj.distribuidor||'',tarea:obj.tarea||'',categoria:obj.categoria||'',fechaLimite:obj.fechaLimite||'',prioridad:obj.prioridad||'Media',estado:'Pendiente',responsable:obj.responsable||'',notas:obj.notas||''}
        const nd={...currentData,pendientes:[...currentData.pendientes,nuevo]}; setData(nd); save(nd)
        return '✅ Pendiente creado: **'+nuevo.tarea+'** para '+nuevo.distribuidor
      }
      if(obj.tipo==='crear_inversion'){
        const nueva={id:Date.now(),fecha:obj.fecha||new Date().toISOString().slice(0,10),anio:Number(obj.anio||new Date().getFullYear()),mes:normMes(obj.mes||''),distribuidor:obj.distribuidor||'',tipoPlan:obj.tipoPlan||'',concepto:obj.concepto||'',inversion:Number(obj.inversion||0),galonesPlan:obj.galonesPlan||'',notas:obj.notas||''}
        const nd={...currentData,inversiones:[...currentData.inversiones,nueva]}; setData(nd); save(nd)
        return '✅ Inversión registrada: '+nueva.distribuidor+' — '+cop(nueva.inversion)
      }
      if(obj.tipo==='crear_presupuesto'){
        const nuevo={id:Date.now(),anio:Number(obj.anio||new Date().getFullYear()),mes:normMes(obj.mes||''),monto:Number(obj.monto||0)}
        const nd={...currentData,presupuestos:[...currentData.presupuestos,nuevo]}; setData(nd); save(nd)
        return '✅ Presupuesto creado: '+nuevo.mes+' '+nuevo.anio+' — '+cop(nuevo.monto)
      }
    } catch(e){}
    return null
  }

  const respuestaLocal = (pregunta) => {
    const q = String(pregunta||'').toLowerCase()

    const inversiones = data.inversiones || []
    const ventas = data.ventas || []
    const pendientes = data.pendientes || []
    const tareas = data.tareasAsignadas || []
    const proyectos = data.proyectos || []
    const presupuestos = data.presupuestos || []
    const gastos = data.gastosPresupuesto || []

    const totalInv = inversiones.reduce((s,i)=>s+(Number(i.inversion)||0),0)
    const totalVenta = ventas.reduce((s,v)=>s+(Number(v.ventaNeta)||0),0)
    const totalPres = presupuestos.reduce((s,p)=>s+(Number(p.monto)||0),0)
    const totalGasto = gastos.reduce((s,g)=>s+(Number(g.valorFactura)||0),0)
    const disponible = totalPres-totalGasto
    const pctInvVenta = totalVenta>0 ? (totalInv/totalVenta)*100 : 0

    const pendientesAbiertos = pendientes.filter(p=>!['Listo','Finalizada','Cancelado','Cancelada'].includes(p.estado)).length
    const tareasAbiertas = tareas.filter(p=>!['Listo','Finalizada','Cancelado','Cancelada'].includes(p.estado)).length
    const proyectosAbiertos = proyectos.filter(p=>!['Listo','Finalizada','Cancelado','Cancelada'].includes(p.estado)).length

    const agrupar = (arr, campo, valorCampo='inversion') => {
      const m={}
      arr.forEach(x=>{
        const k=String(x[campo]||'Sin clasificar').trim()||'Sin clasificar'
        m[k]=(m[k]||0)+(Number(x[valorCampo])||0)
      })
      return Object.entries(m).map(([nombre,valor])=>({nombre,valor})).sort((a,b)=>b.valor-a.valor)
    }

    const porCliente = agrupar(inversiones,'distribuidor')
    const porConcepto = agrupar(inversiones,'concepto')
    const porPlan = agrupar(inversiones,'tipoPlan')

    if(q.includes('pendiente') || q.includes('tarea')) {
      return `Tienes ${pendientesAbiertos+tareasAbiertas} pendientes abiertos: ${tareasAbiertas} tareas asignadas y ${pendientesAbiertos} pendientes comerciales. Además hay ${proyectosAbiertos} proyectos abiertos.`
    }

    if(q.includes('proyecto')) {
      return proyectosAbiertos>0
        ? `Actualmente hay ${proyectosAbiertos} proyectos abiertos y ${proyectos.length-proyectosAbiertos} cerrados/finalizados.`
        : `No veo proyectos abiertos en los datos cargados actualmente.`
    }

    if(q.includes('dónde') || q.includes('donde') || q.includes('invirtiendo') || q.includes('inversión') || q.includes('inversion')) {
      const topC = porCliente[0]
      const topConcepto = porConcepto[0]
      const topPlan = porPlan[0]
      return `La inversión acumulada es ${cop(totalInv)}.${topC?` El cliente con mayor inversión es ${topC.nombre} con ${cop(topC.valor)}.`:''}${topConcepto?` El concepto principal es ${topConcepto.nombre} con ${cop(topConcepto.valor)}.`:''}${topPlan?` El tipo de plan más fuerte es ${topPlan.nombre}.`:''}`
    }

    if(q.includes('venta')) {
      return `La venta neta cargada es ${cop(totalVenta)} y la inversión representa ${pctInvVenta.toFixed(1)}% de esa venta.`
    }

    if(q.includes('presupuesto') || q.includes('gast')) {
      return `Presupuesto registrado: ${cop(totalPres)}. Gastado: ${cop(totalGasto)}. Disponible: ${cop(disponible)}.${totalPres>0?` Ejecución: ${((totalGasto/totalPres)*100).toFixed(1)}%.`:''}`
    }

    if(q.includes('insight') || q.includes('opin') || q.includes('recom')) {
      const topConcepto = porConcepto[0]
      const topCliente = porCliente[0]
      const concentracion = topConcepto && totalInv>0 ? (topConcepto.valor/totalInv)*100 : 0
      const ejecPres = totalPres>0 ? (totalGasto/totalPres)*100 : 0
      let insight = `Insight de Proli 🤖: la inversión representa ${pctInvVenta.toFixed(1)}% de la venta registrada.`
      if(topConcepto) insight += ` ${topConcepto.nombre} concentra ${concentracion.toFixed(1)}% de la inversión.`
      if(topCliente) insight += ` El cliente con mayor inversión es ${topCliente.nombre} con ${cop(topCliente.valor)}.`
      if(totalPres>0) insight += ` El presupuesto lleva ${ejecPres.toFixed(1)}% de ejecución.`
      if(ejecPres>=90) insight += ` Revisa la disponibilidad restante porque la ejecución está alta.`
      if(tareasAbiertas+pendientesAbiertos+proyectosAbiertos>0) insight += ` Hay ${tareasAbiertas+pendientesAbiertos+proyectosAbiertos} frentes abiertos entre tareas, pendientes y proyectos.`
      return insight
    }

    return `Resumen de Proli 🤖\n• Inversión: ${cop(totalInv)}\n• Venta neta: ${cop(totalVenta)}\n• % inversión/venta: ${pctInvVenta.toFixed(1)}%\n• Presupuesto: ${cop(totalPres)}\n• Gastado: ${cop(totalGasto)}\n• Disponible: ${cop(disponible)}\n• Tareas pendientes: ${tareasAbiertas}\n• Proyectos abiertos: ${proyectosAbiertos}`
  }

  const enviar = async () => {
    if(!input.trim()||loading) return
    const userMsg=input.trim()
    setInput('')
    const newMsgs=[...msgs,{role:'user',content:userMsg}]
    setMsgs(newMsgs)
    setLoading(true)

    try {
      await new Promise(r=>setTimeout(r,350))
      const resp = respuestaLocal(userMsg)
      setMsgs([...newMsgs,{role:'assistant',content:resp}])
    } catch(e) {
      console.error('Error Proli:',e)
      setMsgs([...newMsgs,{role:'assistant',content:'No pude procesar ese resumen. Intenta con “Dame un resumen de mis datos”.'}])
    } finally {
      setLoading(false)
    }
  }

  const ejemplos=['Dame un resumen de mis datos','¿Dónde estamos invirtiendo más?','¿Cómo va el presupuesto?','Dame un insight de Marketing']

  return (
    <div style={{position:'fixed',bottom:90,right:24,width:380,height:520,background:'var(--bg2)',border:'1px solid var(--border2)',borderRadius:16,display:'flex',flexDirection:'column',zIndex:300,boxShadow:'0 16px 48px rgba(0,0,0,0.5)'}}>
      <div style={{padding:'14px 18px',borderBottom:'1px solid var(--border)',display:'flex',alignItems:'center',justifyContent:'space-between',background:'var(--bg3)',borderRadius:'16px 16px 0 0'}}>
        <div style={{display:'flex',alignItems:'center',gap:10}}>
          <div style={{width:34,height:34,borderRadius:10,overflow:'hidden',background:'#fff',boxShadow:'0 2px 8px rgba(108,63,196,.25)'}}>
            <img src="/pwa-512x512.png" onError={e=>{e.currentTarget.onerror=null;e.currentTarget.src="/proli-mascota.png"}} alt="Proli" style={{width:'100%',height:'100%',objectFit:'cover'}}/>
          </div>
          <div>
            <div style={{fontWeight:800,fontSize:13}}>Proli 🤖</div>
            <div style={{fontSize:10,color:'var(--text3)'}}>Tu asistente de Marketing · <span style={{color:'var(--green)'}}>● En línea</span></div>
          </div>
        </div>
        <button onClick={onClose} style={{background:'none',border:'none',color:'var(--text3)',cursor:'pointer',display:'flex'}}><X size={16}/></button>
      </div>
      <div style={{flex:1,overflowY:'auto',padding:'14px 16px',display:'flex',flexDirection:'column',gap:10}}>
        {msgs.map((m,i)=>(
          <div key={i} style={{display:'flex',gap:8,flexDirection:m.role==='user'?'row-reverse':'row',alignItems:'flex-end'}}>
            {m.role==='assistant'&&<div style={{width:28,height:28,borderRadius:8,overflow:'hidden',background:'#fff',flexShrink:0}}><img src="/pwa-512x512.png" onError={e=>{e.currentTarget.onerror=null;e.currentTarget.src="/proli-mascota.png"}} alt="Proli" style={{width:'100%',height:'100%',objectFit:'cover'}}/></div>}
            <div style={{maxWidth:'80%',padding:'9px 13px',borderRadius:m.role==='user'?'12px 12px 2px 12px':'12px 12px 12px 2px',background:m.role==='user'?'var(--accent)':'var(--bg3)',color:m.role==='user'?'#fff':'var(--text)',fontSize:13,lineHeight:1.5,whiteSpace:'pre-wrap'}}>{m.content}</div>
          </div>
        ))}
        {loading&&<div style={{display:'flex',gap:8,alignItems:'flex-end'}}>
          <div style={{width:28,height:28,borderRadius:8,overflow:'hidden',background:'#fff'}}><img src="/pwa-512x512.png" onError={e=>{e.currentTarget.onerror=null;e.currentTarget.src="/proli-mascota.png"}} alt="Proli" style={{width:'100%',height:'100%',objectFit:'cover'}}/></div>
          <div style={{padding:'9px 14px',borderRadius:'12px 12px 12px 2px',background:'var(--bg3)',fontSize:13,color:'var(--text3)'}}>Pensando...</div>
        </div>}
        <div ref={bottomRef}/>
      </div>
      {msgs.length<=1&&(
        <div style={{padding:'0 12px 8px',display:'flex',flexWrap:'wrap',gap:5}}>
          {ejemplos.map((e,i)=>(
            <button key={i} onClick={()=>setInput(e)} style={{fontSize:10,color:'var(--accent2)',background:'var(--accent-soft)',border:'1px solid rgba(108,99,255,0.2)',borderRadius:6,padding:'4px 8px',cursor:'pointer',fontFamily:'var(--font)',textAlign:'left'}}>{e}</button>
          ))}
        </div>
      )}
      <div style={{padding:'10px 12px',borderTop:'1px solid var(--border)',display:'flex',gap:8}}>
        <input value={input} onChange={e=>setInput(e.target.value)} onKeyDown={e=>e.key==='Enter'&&!e.shiftKey&&enviar()} placeholder="Pregúntale a Proli..." style={{flex:1,fontSize:13,padding:'8px 12px'}} disabled={loading}/>
        <button onClick={enviar} disabled={loading||!input.trim()} style={{background:'var(--accent)',color:'#fff',border:'none',borderRadius:8,padding:'8px 12px',cursor:'pointer',display:'flex',alignItems:'center',opacity:loading||!input.trim()?0.5:1}}><Send size={14}/></button>
      </div>
    </div>
  )
}


// ═══════════════════════════════════════════════════════
// TAREAS ASIGNADAS — vista del canal
// ═══════════════════════════════════════════════════════
// ═══════════════════════════════════════════════════════
// COMPONENTES COMPARTIDOS DE TAREAS (diseño limpio)
// ═══════════════════════════════════════════════════════
const ORDEN_ESTADOS = {'En proceso':0,'En revisión':0.5,'Pendiente':1,'Finalizada':3,'Listo':3,'Cancelada':4}
const fechaLimiteItem = t => t?.fechaLimite || t?.fechaEntrega || ''
const estaCerrada = t => ['Finalizada','Listo','Cancelada'].includes(t?.estado)

function diasParaVencer(t) {
  const f = parseFechaFlexible(fechaLimiteItem(t))
  if(!f) return null
  const hoy = new Date(); hoy.setHours(0,0,0,0)
  const d = new Date(f); d.setHours(0,0,0,0)
  return Math.round((d-hoy)/86400000)
}

function ordenarTareas(lista) {
  return lista.slice().sort((a,b)=>{
    const ea = ORDEN_ESTADOS[a.estado] ?? (a.estado?2:1), eb = ORDEN_ESTADOS[b.estado] ?? (b.estado?2:1)
    if(ea!==eb) return ea-eb
    return String(fechaLimiteItem(a)||'9999').localeCompare(String(fechaLimiteItem(b)||'9999'))
  })
}

// Comentarios guardados como texto JSON: [{a:autor, f:fecha, t:texto}]
function parseComentarios(v) {
  if(Array.isArray(v)) return v
  if(!v) return []
  try { const r = JSON.parse(v); return Array.isArray(r) ? r : [] } catch { return [] }
}
function agregarComentarioA(item, autor, texto) {
  const lista = parseComentarios(item?.comentarios)
  const f = new Date()
  const fecha = `${f.getFullYear()}-${String(f.getMonth()+1).padStart(2,'0')}-${String(f.getDate()).padStart(2,'0')} ${String(f.getHours()).padStart(2,'0')}:${String(f.getMinutes()).padStart(2,'0')}`
  return JSON.stringify([...lista, {a:autor, f:fecha, t:texto}])
}

const COLOR_ESTADO = {
  'En proceso':{c:'#2457d6',bg:'#dbeafe'},
  'Pendiente':{c:'#b45309',bg:'#fef3c7'},
  'En revisión':{c:'#7c3aed',bg:'#ede9fe'},
  'Finalizada':{c:'var(--green)',bg:'var(--green-soft)'},
  'Listo':{c:'var(--green)',bg:'var(--green-soft)'},
  'Cancelada':{c:'#64748b',bg:'#f1f5f9'},
}

// Un color por persona para reconocerla de un vistazo.
const COLOR_PERSONA = {
  'emma':{c:'#f15a22',bg:'#ffedd5'},
  'maria p':{c:'#db2777',bg:'#fce7f3'},
  'juan':{c:'#d97706',bg:'#fef3c7'},
  'camilo':{c:'#0d9488',bg:'#ccfbf1'},
  'brayan':{c:'#2457d6',bg:'#dbeafe'},
}
const colorPersona = n => COLOR_PERSONA[normalizarNombreResponsable(n)] || {c:'#475569',bg:'#e2e8f0'}

// Chip de origen con color: asignada (cian), personal (ámbar), proyecto (rosa)
function ChipOrigen({ texto }) {
  const t = String(texto||'')
  const estilo = t.startsWith('✍️') ? {c:'#0e7490',bg:'#cffafe'} : t.startsWith('🙋') ? {c:'#b45309',bg:'#fef3c7'} : t.startsWith('🗂️') ? {c:'#be185d',bg:'#fce7f3'} : {c:'#475569',bg:'#f1f5f9'}
  return <span style={{fontSize:10.5,fontWeight:700,padding:'2px 8px',borderRadius:999,background:estilo.bg,color:estilo.c,whiteSpace:'nowrap',overflow:'hidden',textOverflow:'ellipsis',maxWidth:260}}>{t}</span>
}

// Secciones: En proceso → Pendientes → Otros → Finalizadas (plegadas) → Canceladas (plegadas)
function SeccionesPorEstado({ items, render, vacio='No hay tareas.' }) {
  const [abiertas, setAbiertas] = useState({})
  const grupos = [
    ['proceso','En proceso','#2457d6',t=>t.estado==='En proceso',false],
    ['pendiente','Pendientes','#d97706',t=>!t.estado||t.estado==='Pendiente',false],
    ['otros','Otros','var(--text3)',t=>t.estado&&!(t.estado in ORDEN_ESTADOS),false],
    ['fin','Finalizadas','var(--green)',t=>t.estado==='Finalizada'||t.estado==='Listo',true],
    ['cancel','Canceladas','#94a3b8',t=>t.estado==='Cancelada',true],
  ]
  if(!items.length) return <div style={{...S.card,padding:36,textAlign:'center',color:'var(--text3)',fontSize:13}}>{vacio}</div>
  return (
    <div style={{display:'flex',flexDirection:'column',gap:14}}>
      {grupos.map(([id,titulo,color,filtro,plegable])=>{
        const lista = ordenarTareas(items.filter(filtro))
        if(!lista.length) return null
        const abierto = !plegable || abiertas[id]
        return (
          <div key={id} style={{display:'flex',flexDirection:'column',gap:8}}>
            <div onClick={plegable?()=>setAbiertas(a=>({...a,[id]:!a[id]})):undefined} style={{display:'flex',alignItems:'center',gap:8,cursor:plegable?'pointer':'default',userSelect:'none'}}>
              <span style={{width:8,height:8,borderRadius:'50%',background:color}}/>
              <span style={{fontSize:13,fontWeight:700,color:'var(--text)'}}>{titulo}</span>
              <span style={{fontSize:12,color:'var(--text3)'}}>{lista.length}</span>
              {plegable&&<span style={{fontSize:12,color:'var(--accent2)',fontWeight:600}}>{abierto?'Ocultar':'Mostrar'}</span>}
              <div style={{flex:1,height:1,background:'var(--border)'}}/>
            </div>
            {abierto&&lista.map(render)}
          </div>
        )
      })}
    </div>
  )
}

function ComentariosTarea({ comentarios, autor, onAgregar }) {
  const lista = parseComentarios(comentarios)
  const [texto, setTexto] = useState('')
  const [guardando, setGuardando] = useState(false)
  const enviar = async () => {
    const t = texto.trim()
    if(!t || guardando) return
    setGuardando(true)
    try { await onAgregar(t); setTexto('') } finally { setGuardando(false) }
  }
  return (
    <div onClick={e=>e.stopPropagation()} style={{borderTop:'1px dashed var(--border2)',paddingTop:10,display:'flex',flexDirection:'column',gap:7}}>
      {lista.length===0&&<div style={{fontSize:11.5,color:'var(--text3)'}}>Aún no hay comentarios de avance.</div>}
      {lista.map((c,i)=>(
        <div key={i} style={{fontSize:12,background:'var(--bg3)',borderRadius:8,padding:'7px 10px'}}>
          <div style={{fontSize:10.5,color:'var(--text3)',marginBottom:2}}><strong style={{color:'var(--accent2)'}}>{c.a}</strong> · {c.f}</div>
          <div style={{color:'var(--text)',whiteSpace:'pre-wrap'}}>{c.t}</div>
        </div>
      ))}
      <div style={{display:'flex',gap:6}}>
        <input value={texto} onChange={e=>setTexto(e.target.value)} onKeyDown={e=>{if(e.key==='Enter')enviar()}}
          placeholder={`Escribe un avance como ${autor}...`} style={{flex:1,fontSize:12}}/>
        <button disabled={guardando||!texto.trim()} onClick={enviar} style={{...S.btn(texto.trim()?'var(--accent)':'var(--bg3)',texto.trim()?'#fff':'var(--text3)'),fontSize:12,padding:'6px 12px'}}>
          {guardando?'…':'Agregar'}
        </button>
      </div>
    </div>
  )
}

// Tarjeta única para tareas asignadas, personales y subtareas.
function TarjetaTarea({ t, origen, autor, onEstado, onEditar, onEliminar, onComentar, extra }) {
  const [verComentarios, setVerComentarios] = useState(false)
  const cerrada = estaCerrada(t)
  const ce = COLOR_ESTADO[t.estado] || COLOR_ESTADO['Pendiente']
  const nComentarios = parseComentarios(t.comentarios).length
  return (
    <div style={{...S.card,padding:'12px 16px',borderLeft:'3px solid '+ce.c,display:'flex',flexDirection:'column',gap:8,opacity:cerrada?.88:1}}>
      <div style={{display:'flex',gap:12,alignItems:'flex-start'}}>
        <div style={{flex:1,minWidth:0,display:'flex',flexDirection:'column',gap:5}}>
          <div style={{display:'flex',gap:7,alignItems:'center',flexWrap:'wrap'}}>
            <span style={{fontWeight:700,fontSize:13.5,color:'var(--text)',textDecoration:t.estado==='Cancelada'?'line-through':'none'}}>{t.nombre}</span>
            {!cerrada&&fechaLimiteItem(t)&&<BadgeVencimiento item={t}/>}
            {(t.prioridad==='Alta'||t.prioridad==='Urgente')&&<BadgePrioridad prioridad={t.prioridad}/>}
          </div>
          {t.descripcion&&<div style={{fontSize:12,color:'var(--text2)',lineHeight:1.4,display:'-webkit-box',WebkitLineClamp:2,WebkitBoxOrient:'vertical',overflow:'hidden'}}>{t.descripcion}</div>}
          <div style={{display:'flex',gap:12,flexWrap:'wrap',fontSize:11,color:'var(--text3)'}}>
            {origen&&<ChipOrigen texto={origen}/>}
            {fechaLimiteItem(t)&&<span>📅 {String(fechaLimiteItem(t)).slice(0,10)}</span>}
            {Number(t.tiempoMinutos)>0&&<span style={{color:'var(--green)'}}>⏱️ {formatoTiempoTarea(t)}</span>}
            {cerrada&&t.fechaFinalizacion&&<span>✅ {String(t.fechaFinalizacion).slice(0,10).replace(/,$/,'')}</span>}
            {extra}
          </div>
        </div>
        <div style={{display:'flex',gap:4,alignItems:'center',flexShrink:0}}>
          <select value={t.estado||'Pendiente'} onChange={e=>onEstado(e.target.value)}
            style={{fontSize:11.5,padding:'5px 8px',borderRadius:8,border:'1px solid transparent',background:ce.bg,color:ce.c,fontWeight:700,cursor:'pointer',width:'auto'}}>
            {['Pendiente','En proceso','Finalizada','Cancelada'].map(s=><option key={s}>{s}</option>)}
          </select>
          {onComentar&&<button title="Comentarios de avance" onClick={()=>setVerComentarios(v=>!v)} style={{border:'none',background:verComentarios?'var(--accent-soft)':'transparent',borderRadius:7,cursor:'pointer',color:nComentarios?'var(--accent2)':'var(--text3)',padding:'5px 7px',fontSize:12,fontWeight:700,display:'flex',alignItems:'center',gap:3}}>
            <MessageCircle size={14}/>{nComentarios>0&&nComentarios}
          </button>}
          {onEditar&&<button title="Editar" onClick={onEditar} style={{border:'none',background:'transparent',cursor:'pointer',color:'var(--text3)',padding:'5px 6px'}}><Edit2 size={13}/></button>}
          {onEliminar&&<button title="Eliminar" onClick={onEliminar} style={{border:'none',background:'transparent',cursor:'pointer',color:'var(--text3)',padding:'5px 6px'}}><Trash2 size={13}/></button>}
        </div>
      </div>
      {verComentarios&&onComentar&&<ComentariosTarea comentarios={t.comentarios} autor={autor} onAgregar={onComentar}/>}
    </div>
  )
}

// ═══════════════════════════════════════════════════════
// MI SEMANA — lo que vence, junto, en un solo lugar
// ═══════════════════════════════════════════════════════
function etiquetaDias(d) {
  if(d===null) return 'Sin fecha'
  if(d<0) return `Vencida hace ${-d} día${d===-1?'':'s'}`
  if(d===0) return 'Hoy'
  if(d===1) return 'Mañana'
  return `En ${d} días`
}

function subtareasDeData(data) {
  const mapa = new Map()
  ;[
    ...(data.proyectos||[]).flatMap(p=>(Array.isArray(p.subtareas)?p.subtareas:[]).map(s=>({...s,proyecto:s.proyecto||p.nombre}))),
    ...(data.subtareasProyectos||[]),
  ].forEach(s=>{
    const x = {...limpiarFechasObj(s),proyecto:recuperarNombre(s.proyecto),nombre:recuperarNombre(s.nombre)}
    const k = String(x.id||`${x.proyecto}_${x.nombre}`)
    const prev = mapa.get(k)
    const score = y => (y.fechaFinalizacion?2:0)+(estaCerrada(y)?1:0)
    if(!prev || score(x)>=score(prev)) mapa.set(k,x)
  })
  return [...mapa.values()]
}

function FilaSemana({ t, onIr }) {
  const ce = COLOR_ESTADO[t.estado] || COLOR_ESTADO['Pendiente']
  const d = diasParaVencer(t)
  return (
    <div onClick={()=>onIr&&onIr(t.__destino)} style={{...S.card,padding:'10px 14px',display:'flex',alignItems:'center',gap:10,cursor:'pointer',borderLeft:'3px solid '+ce.c}}>
      <div style={{flex:1,minWidth:0}}>
        <div style={{fontWeight:700,fontSize:13,color:'var(--text)',overflow:'hidden',textOverflow:'ellipsis',whiteSpace:'nowrap'}}>{t.nombre}</div>
        <div style={{marginTop:4,display:'flex'}}><ChipOrigen texto={t.__origen}/></div>
      </div>
      <span style={{fontSize:11,fontWeight:700,padding:'3px 9px',borderRadius:999,background:ce.bg,color:ce.c,whiteSpace:'nowrap'}}>{t.estado||'Pendiente'}</span>
      <span style={{fontSize:11.5,fontWeight:700,whiteSpace:'nowrap',minWidth:92,textAlign:'right',color:d!==null&&d<0?'var(--red)':d===0?'#dc2626':'var(--text2)'}}>{etiquetaDias(d)}</span>
    </div>
  )
}

function MiSemana({ data, usuario, onIr }) {
  const persona = nombrePersonaPorUsuario(usuario)
  const esMio = t => normalizarNombreResponsable(t.responsable)===normalizarNombreResponsable(persona)
  const [vistaCal, setVistaCal] = useState('semana')   // semana | mes
  const [ancla, setAncla] = useState(()=>{ const d=new Date(); d.setHours(0,0,0,0); return d })
  const [verVencidas, setVerVencidas] = useState(false)
  const [verSinFecha, setVerSinFecha] = useState(false)
  const [diaAbierto, setDiaAbierto] = useState(null)

  const todas = [
    ...(data.tareasAsignadas||[]).filter(esMio).map(t=>({...t,__origen:`✍️ Asignada por ${t.asignadoPor||NOMBRE_LIDER}`,__destino:'tareasasignadas',__tipo:'asignada'})),
    ...(data.misTareas||[]).filter(esMio).map(t=>({...t,__origen:'🙋 Personal',__destino:'tareasProyectos',__tipo:'personal'})),
    ...subtareasDeData(data).filter(esMio).map(t=>({...t,__origen:`🗂️ ${t.proyecto||'Proyecto'}`,__destino:'tareasProyectos',__tipo:'proyecto'})),
  ]
  const abiertas = todas.filter(t=>!estaCerrada(t))
  const hoy0 = new Date(); hoy0.setHours(0,0,0,0)
  const hace7 = new Date(hoy0); hace7.setDate(hace7.getDate()-7)
  const hechas = t => t.estado==='Finalizada' || t.estado==='Listo'
  const hechasSemana = todas.filter(t=>hechas(t) && (parseFechaFlexible(t.fechaFinalizacion)||0) >= hace7)
  const vencidas = abiertas.filter(t=>{const d=diasParaVencer(t);return d!==null&&d<0}).sort((a,b)=>diasParaVencer(a)-diasParaVencer(b))
  const sinFecha = abiertas.filter(t=>diasParaVencer(t)===null)
  const venceHoy = abiertas.filter(t=>diasParaVencer(t)===0)
  const proximos7 = abiertas.filter(t=>{const d=diasParaVencer(t);return d!==null&&d>=1&&d<=7})

  // Cada actividad va en el día de su fecha límite (las cerradas sin cancelar también, con ✓)
  const claveDia = d => `${d.getFullYear()}-${d.getMonth()}-${d.getDate()}`
  const porDia = new Map()
  todas.filter(t=>t.estado!=='Cancelada').forEach(t=>{
    const f = parseFechaFlexible(fechaLimiteItem(t)); if(!f) return
    const k = claveDia(f); if(!porDia.has(k)) porDia.set(k,[]); porDia.get(k).push(t)
  })
  const orden = t => (hechas(t)?2:t.estado==='En proceso'?0:1)
  const delDia = d => (porDia.get(claveDia(d))||[]).slice().sort((a,b)=>orden(a)-orden(b))

  const sumarDias = (d,n) => { const x=new Date(d); x.setDate(x.getDate()+n); return x }
  const lunesDe = d => sumarDias(d, -((d.getDay()+6)%7))
  const inicioSemana = lunesDe(ancla)
  const diasSemana = Array.from({length:7},(_,i)=>sumarDias(inicioSemana,i))
  const primeroMes = new Date(ancla.getFullYear(), ancla.getMonth(), 1)
  const inicioMes = lunesDe(primeroMes)
  const semanasMes = Math.ceil((((primeroMes.getDay()+6)%7) + new Date(ancla.getFullYear(), ancla.getMonth()+1, 0).getDate())/7)
  const diasMes = Array.from({length:semanasMes*7},(_,i)=>sumarDias(inicioMes,i))
  const mover = n => setAncla(a => vistaCal==='semana' ? sumarDias(a,7*n) : new Date(a.getFullYear(), a.getMonth()+n, 1))
  const esHoy = d => d.getTime()===hoy0.getTime()
  const fmtCorto = d => d.toLocaleDateString('es-CO',{day:'numeric',month:'short'})
  const tituloRango = vistaCal==='semana'
    ? `${fmtCorto(diasSemana[0])} – ${fmtCorto(diasSemana[6])} ${diasSemana[6].getFullYear()}`
    : (s=>s.charAt(0).toUpperCase()+s.slice(1))(ancla.toLocaleDateString('es-CO',{month:'long',year:'numeric'}))
  const NOMBRES_DIA = ['Lun','Mar','Mié','Jue','Vie','Sáb','Dom']
  const COLOR_TIPO = { asignada:'#2457d6', personal:'#f37021', proyecto:'#0d9488' }

  const fechaHoyTxt = new Date().toLocaleDateString('es-CO',{weekday:'long',day:'numeric',month:'long'})
  const fechaHoy = fechaHoyTxt.charAt(0).toUpperCase()+fechaHoyTxt.slice(1)

  const Tarjeta = ({ t, compacta }) => {
    const ce = COLOR_ESTADO[t.estado] || COLOR_ESTADO['Pendiente']
    const ok = hechas(t)
    const venc = !ok && (diasParaVencer(t)??0) < 0
    const c = COLOR_TIPO[t.__tipo]
    return (
      <div onClick={()=>onIr&&onIr(t.__destino)} title={`${t.nombre}\n${t.__origen}\n${t.estado||'Pendiente'}`}
        style={{cursor:'pointer',background:ok?'#f1f5f9':`color-mix(in srgb, ${c} 9%, white)`,borderLeft:`3px solid ${ok?'#94a3b8':c}`,borderRadius:8,padding:compacta?'3px 6px':'7px 8px',
          outline:venc?'1.5px solid #e03c3c':'none',transition:'transform .12s',opacity:ok?.75:1}}
        onMouseEnter={e=>e.currentTarget.style.transform='translateY(-1px)'} onMouseLeave={e=>e.currentTarget.style.transform='none'}>
        <div style={{fontSize:compacta?11:12,fontWeight:700,color:ok?'#64748b':'var(--text)',lineHeight:1.25,textDecoration:ok?'line-through':'none',
          overflow:'hidden',display:'-webkit-box',WebkitLineClamp:compacta?1:2,WebkitBoxOrient:'vertical'}}>{ok?'✓ ':''}{t.nombre}</div>
        {!compacta&&(
          <div style={{display:'flex',alignItems:'center',gap:4,marginTop:4,flexWrap:'wrap'}}>
            <span style={{fontSize:10,color:c,fontWeight:700,overflow:'hidden',textOverflow:'ellipsis',whiteSpace:'nowrap',maxWidth:'100%'}}>{t.__tipo==='proyecto'?`🗂️ ${t.proyecto||'Proyecto'}`:t.__tipo==='personal'?'🙋 Personal':'✍️ Asignada'}</span>
            {!ok&&t.estado==='En proceso'&&<span style={{fontSize:9.5,fontWeight:700,padding:'1px 6px',borderRadius:999,background:ce.bg,color:ce.c}}>En proceso</span>}
          </div>
        )}
      </div>
    )
  }

  const chip = (n,label,color,emoji) => (
    <div style={{...S.card,padding:'10px 14px',display:'flex',alignItems:'center',gap:10,borderTop:'3px solid '+color}}>
      <span style={{fontSize:20}}>{emoji}</span>
      <div><div style={{fontSize:20,fontWeight:800,color,lineHeight:1}}>{n}</div><div style={{fontSize:11,color:'var(--text3)',fontWeight:600,marginTop:3}}>{label}</div></div>
    </div>
  )
  const btnSeg = (activo) => ({border:'none',cursor:'pointer',fontFamily:'var(--font)',fontSize:12.5,fontWeight:activo?700:500,padding:'7px 14px',borderRadius:8,background:activo?'#fff':'transparent',color:activo?'var(--accent2)':'var(--text2)',boxShadow:activo?'0 1px 4px rgba(30,16,64,.12)':'none'})
  const btnNav = {border:'1px solid var(--border)',background:'#fff',borderRadius:8,cursor:'pointer',padding:'6px 11px',fontSize:13,fontWeight:700,color:'var(--text2)',fontFamily:'var(--font)'}

  return (
    <div style={{display:'flex',flexDirection:'column',gap:16}}>
      <div>
        <h2 style={{fontSize:20,margin:0}}>Hola {persona} 👋</h2>
        <div style={{fontSize:12.5,color:'var(--text3)',marginTop:4}}>{fechaHoy}</div>
      </div>

      <div style={{display:'grid',gridTemplateColumns:'repeat(auto-fit,minmax(150px,1fr))',gap:10}}>
        {chip(venceHoy.length,'Para hoy',venceHoy.length?'#dc2626':'#64748b','📌')}
        {chip(proximos7.length,'Próximos 7 días','#f37021','🗓️')}
        {chip(abiertas.filter(t=>t.estado==='En proceso').length,'En proceso','#2457d6','⚙️')}
        {chip(hechasSemana.length,'Hechas en 7 días','#16a25a','✅')}
      </div>

      {vencidas.length>0&&(
        <div style={{background:'#fef2f2',border:'1px solid #fecaca',borderRadius:12,padding:'10px 14px'}}>
          <div onClick={()=>setVerVencidas(v=>!v)} style={{display:'flex',alignItems:'center',gap:8,cursor:'pointer'}}>
            <span style={{fontSize:15}}>⏰</span>
            <span style={{fontSize:13,fontWeight:800,color:'#b91c1c'}}>Tienes {vencidas.length} {vencidas.length===1?'actividad vencida':'actividades vencidas'}</span>
            <span style={{fontSize:12,color:'#b91c1c',marginLeft:'auto',fontWeight:600}}>{verVencidas?'Ocultar ▴':'Ver ▾'}</span>
          </div>
          {verVencidas&&<div style={{display:'flex',flexDirection:'column',gap:6,marginTop:10}}>{vencidas.map(t=><FilaSemana key={t.__destino+'_'+t.id} t={t} onIr={onIr}/>)}</div>}
        </div>
      )}

      {/* Calendario */}
      <div style={{...S.card,padding:14,display:'flex',flexDirection:'column',gap:12}}>
        <div style={{display:'flex',alignItems:'center',gap:8,flexWrap:'wrap'}}>
          <button onClick={()=>mover(-1)} style={btnNav}>‹</button>
          <button onClick={()=>setAncla(new Date(hoy0))} style={{...btnNav,fontSize:12}}>Hoy</button>
          <button onClick={()=>mover(1)} style={btnNav}>›</button>
          <span style={{fontSize:16,fontWeight:800,color:'var(--text)',marginLeft:6}}>{tituloRango}</span>
          <div style={{display:'flex',gap:10,marginLeft:'auto',alignItems:'center',flexWrap:'wrap'}}>
            {[['asignada','Asignadas'],['personal','Personales'],['proyecto','Proyectos']].map(([k,l])=>(
              <span key={k} style={{display:'flex',alignItems:'center',gap:4,fontSize:11,color:'var(--text2)'}}><span style={{width:9,height:9,borderRadius:3,background:COLOR_TIPO[k]}}/>{l}</span>
            ))}
            <div style={{display:'flex',background:'var(--bg3)',borderRadius:10,padding:3}}>
              <button onClick={()=>setVistaCal('semana')} style={btnSeg(vistaCal==='semana')}>Semana</button>
              <button onClick={()=>setVistaCal('mes')} style={btnSeg(vistaCal==='mes')}>Mes</button>
            </div>
          </div>
        </div>

        <div style={{overflowX:'auto'}}>
          {vistaCal==='semana' ? (
            <div style={{display:'grid',gridTemplateColumns:'repeat(7,minmax(130px,1fr))',gap:8,minWidth:920}}>
              {diasSemana.map((d,i)=>{
                const items = delDia(d)
                const hoyEs = esHoy(d)
                const finde = i>=5
                return (
                  <div key={i} style={{borderRadius:12,background:hoyEs?'#fff7ed':finde?'#f8fafc':'#fff',border:hoyEs?'2px solid #f37021':'1px solid var(--border)',minHeight:340,display:'flex',flexDirection:'column'}}>
                    <div style={{padding:'9px 10px 7px',borderBottom:'1px solid var(--border)',display:'flex',alignItems:'baseline',gap:6}}>
                      <span style={{fontSize:11,fontWeight:700,color:hoyEs?'#f37021':'var(--text3)',textTransform:'uppercase'}}>{NOMBRES_DIA[i]}</span>
                      <span style={{fontSize:20,fontWeight:800,color:hoyEs?'#f37021':'var(--text)'}}>{d.getDate()}</span>
                      {hoyEs&&<span style={{fontSize:10,fontWeight:800,color:'#fff',background:'#f37021',borderRadius:999,padding:'1px 7px',marginLeft:'auto'}}>HOY</span>}
                      {!hoyEs&&items.length>0&&<span style={{fontSize:10.5,color:'var(--text3)',marginLeft:'auto'}}>{items.length}</span>}
                    </div>
                    <div style={{padding:7,display:'flex',flexDirection:'column',gap:6,flex:1}}>
                      {items.length ? items.map(t=><Tarjeta key={t.__destino+'_'+t.id} t={t}/>)
                        : <div style={{margin:'auto',fontSize:11,color:'#cbd5e1'}}>Libre</div>}
                    </div>
                  </div>
                )
              })}
            </div>
          ) : (
            <div style={{minWidth:860}}>
              <div style={{display:'grid',gridTemplateColumns:'repeat(7,1fr)',gap:6,marginBottom:6}}>
                {NOMBRES_DIA.map(n=><div key={n} style={{fontSize:11,fontWeight:700,color:'var(--text3)',textTransform:'uppercase',textAlign:'center'}}>{n}</div>)}
              </div>
              <div style={{display:'grid',gridTemplateColumns:'repeat(7,1fr)',gap:6}}>
                {diasMes.map((d,i)=>{
                  const items = delDia(d)
                  const fuera = d.getMonth()!==ancla.getMonth()
                  const hoyEs = esHoy(d)
                  const k = claveDia(d)
                  const todo = diaAbierto===k
                  return (
                    <div key={i} style={{borderRadius:10,minHeight:104,padding:6,background:hoyEs?'#fff7ed':fuera?'#f8fafc':'#fff',border:hoyEs?'2px solid #f37021':'1px solid var(--border)',opacity:fuera?.55:1,display:'flex',flexDirection:'column',gap:4}}>
                      <div style={{fontSize:12,fontWeight:800,color:hoyEs?'#f37021':'var(--text2)'}}>{d.getDate()}</div>
                      {(todo?items:items.slice(0,3)).map(t=><Tarjeta key={t.__destino+'_'+t.id} t={t} compacta/>)}
                      {items.length>3&&<button onClick={()=>setDiaAbierto(todo?null:k)} style={{border:'none',background:'none',cursor:'pointer',fontSize:10.5,fontWeight:700,color:'var(--accent2)',textAlign:'left',padding:0,fontFamily:'var(--font)'}}>{todo?'Ver menos':`+${items.length-3} más`}</button>}
                    </div>
                  )
                })}
              </div>
            </div>
          )}
        </div>
      </div>

      {sinFecha.length>0&&(
        <div style={{...S.card,padding:'10px 14px'}}>
          <div onClick={()=>setVerSinFecha(v=>!v)} style={{display:'flex',alignItems:'center',gap:8,cursor:'pointer'}}>
            <span>📝</span><span style={{fontSize:13,fontWeight:700}}>Sin fecha límite</span><span style={{fontSize:12,color:'var(--text3)'}}>{sinFecha.length}</span>
            <span style={{fontSize:12,color:'var(--accent2)',marginLeft:'auto',fontWeight:600}}>{verSinFecha?'Ocultar ▴':'Ver ▾'}</span>
          </div>
          {verSinFecha&&<div style={{display:'flex',flexDirection:'column',gap:6,marginTop:10}}>{sinFecha.map(t=><FilaSemana key={t.__destino+'_'+t.id} t={t} onIr={onIr}/>)}</div>}
        </div>
      )}
    </div>
  )
}

// ═══════════════════════════════════════════════════════
// TABLERO DEL EQUIPO (líder)
// ═══════════════════════════════════════════════════════
function TableroEquipo() {
  const [items, setItems] = useState([])
  const [cargando, setCargando] = useState(true)
  const [abierto, setAbierto] = useState({})

  const refrescar = async () => {
    setCargando(true)
    try {
      const fuentes = ['distribucion'] // todo está en el archivo central
      const resultados = (await Promise.all(fuentes.map(uid=>cargarDesdeSheets(uid).catch(()=>null)))).filter(Boolean)
      const mapa = new Map()
      const score = y => (y.fechaFinalizacion?2:0)+(Number(y.tiempoMinutos||0)>0?1:0)+(estaCerrada(y)?1:0)
      const add = (tipo,x) => {
        const k = tipo+'|'+String(x.id||x.nombre)
        const prev = mapa.get(k)
        if(!prev || score(x)>=score(prev)) mapa.set(k,{...x,__tipo:tipo})
      }
      resultados.forEach(d=>{
        ;(d.tareasAsignadas||[]).forEach(t=>add('asignada',t))
        ;(d.misTareas||[]).forEach(t=>add('personal',t))
        subtareasDeData(d).forEach(t=>add('subtarea',t))
      })
      setItems([...mapa.values()])
    } finally { setCargando(false) }
  }
  useEffect(()=>{ refrescar() },[])

  const hace7 = new Date(); hace7.setHours(0,0,0,0); hace7.setDate(hace7.getDate()-7)
  const origen = t => t.__tipo==='personal'?'🙋 Personal':t.__tipo==='subtarea'?`🗂️ ${t.proyecto||'Proyecto'}`:`✍️ ${t.asignadoPor||NOMBRE_LIDER}`

  const personas = RESPONSABLES.map(nombre=>{
    const mias = items.filter(t=>normalizarNombreResponsable(t.responsable)===normalizarNombreResponsable(nombre))
    const abiertas = mias.filter(t=>!estaCerrada(t))
    const vencidas = abiertas.filter(t=>{const d=diasParaVencer(t);return d!==null&&d<0})
    const pronto = abiertas.filter(t=>{const d=diasParaVencer(t);return d!==null&&d>=0&&d<=2})
    const hechas = mias.filter(t=>(t.estado==='Finalizada'||t.estado==='Listo')&&(parseFechaFlexible(t.fechaFinalizacion)||0)>=hace7)
    const minutos = hechas.reduce((s,t)=>s+(Number(t.tiempoMinutos)||0),0)
    const semaforo = vencidas.length ? {c:'#dc2626',bg:'#fee2e2',l:'Con vencidas'} : pronto.length ? {c:'#d97706',bg:'#fef3c7',l:'Atención'} : {c:'#16a34a',bg:'#dcfce7',l:'Al día'}
    const urgentes = abiertas.slice().sort((a,b)=>(diasParaVencer(a)??999)-(diasParaVencer(b)??999))
    return {nombre,abiertas,vencidas,pronto,hechas,minutos,semaforo,urgentes,enProceso:abiertas.filter(t=>t.estado==='En proceso')}
  })
  const tot = k => personas.reduce((s,p)=>s+p[k].length,0)

  const mini = (n,label,color) => (
    <div style={{background:`color-mix(in srgb, ${color} 8%, white)`,borderRadius:9,padding:'8px 6px',textAlign:'center'}}>
      <div style={{fontSize:17,fontWeight:800,color}}>{n}</div>
      <div style={{fontSize:10,color:'var(--text3)',fontWeight:600}}>{label}</div>
    </div>
  )

  return (
    <div style={{display:'flex',flexDirection:'column',gap:18}}>
      <div style={{display:'flex',justifyContent:'space-between',alignItems:'center',gap:10,flexWrap:'wrap'}}>
        <div>
          <h2 style={{fontSize:20,margin:0}}>Tablero del equipo</h2>
          <div style={{fontSize:12,color:'var(--text3)',marginTop:4}}>Tareas asignadas, personales y de proyectos de cada persona</div>
        </div>
        <button onClick={refrescar} style={S.btn('var(--bg3)','var(--text2)')}>{cargando?'Cargando…':'↻ Actualizar'}</button>
      </div>

      <div style={{display:'grid',gridTemplateColumns:'repeat(auto-fit,minmax(140px,1fr))',gap:10}}>
        {[[tot('abiertas'),'Abiertas','#f15a22'],[tot('enProceso'),'En proceso','#2457d6'],[tot('vencidas'),'Vencidas',tot('vencidas')?'#e03c3c':'#16a25a'],[tot('hechas'),'Hechas en 7 días','#0d9488']].map(([n,l,c])=>(
          <div key={l} style={{...S.card,padding:'12px 14px',borderTop:'3px solid '+c,background:`linear-gradient(180deg, color-mix(in srgb, ${c} 9%, white) 0%, #fff 70%)`}}>
            <div style={{fontSize:22,fontWeight:800,color:c}}>{n}</div>
            <div style={{fontSize:11,color:'var(--text3)',fontWeight:600}}>{l}</div>
          </div>
        ))}
      </div>

      <div style={{display:'grid',gridTemplateColumns:'repeat(auto-fill,minmax(300px,1fr))',gap:14}}>
        {personas.map(p=>{
          const lista = abierto[p.nombre] ? p.urgentes : p.urgentes.slice(0,4)
          return (
            <div key={p.nombre} style={{...S.card,padding:'14px 16px',display:'flex',flexDirection:'column',gap:12,borderTop:'3px solid '+p.semaforo.c}}>
              <div style={{display:'flex',alignItems:'center',gap:10}}>
                <div style={{width:38,height:38,borderRadius:'50%',background:colorPersona(p.nombre).c,color:'#fff',display:'flex',alignItems:'center',justifyContent:'center',fontWeight:800,fontSize:15,boxShadow:`0 3px 10px ${colorPersona(p.nombre).bg}`}}>{p.nombre.charAt(0)}</div>
                <div style={{flex:1}}>
                  <div style={{fontWeight:800,fontSize:15,color:'var(--text)'}}>{p.nombre}</div>
                  <div style={{fontSize:11,color:'var(--text3)'}}>⏱️ {p.minutos?formatoTiempoTarea({tiempoMinutos:p.minutos}):'Sin tiempo'} en 7 días</div>
                </div>
                <span style={{fontSize:11,fontWeight:700,padding:'4px 10px',borderRadius:999,background:p.semaforo.bg,color:p.semaforo.c}}>● {p.semaforo.l}</span>
              </div>
              <div style={{display:'grid',gridTemplateColumns:'repeat(4,1fr)',gap:6}}>
                {mini(p.abiertas.length,'Abiertas','#f15a22')}
                {mini(p.enProceso.length,'En proceso','#2457d6')}
                {mini(p.vencidas.length,'Vencidas',p.vencidas.length?'#e03c3c':'#94a3b8')}
                {mini(p.hechas.length,'Hechas','#0d9488')}
              </div>
              {p.urgentes.length>0 ? (
                <div style={{display:'flex',flexDirection:'column',gap:4}}>
                  {lista.map(t=>{
                    const d = diasParaVencer(t)
                    return (
                      <div key={t.__tipo+t.id} style={{display:'flex',alignItems:'center',gap:8,fontSize:12,padding:'5px 0',borderBottom:'1px solid var(--border)'}}>
                        <span style={{width:6,height:6,borderRadius:'50%',flexShrink:0,background:(COLOR_ESTADO[t.estado]||COLOR_ESTADO['Pendiente']).c}}/>
                        <div style={{flex:1,minWidth:0}}>
                          <div style={{overflow:'hidden',textOverflow:'ellipsis',whiteSpace:'nowrap',color:'var(--text)',fontWeight:600}}>{t.nombre}</div>
                          <div style={{marginTop:3,display:'flex'}}><ChipOrigen texto={origen(t)}/></div>
                        </div>
                        <span style={{fontSize:11,fontWeight:700,whiteSpace:'nowrap',color:d!==null&&d<0?'var(--red)':d!==null&&d<=2?'#d97706':'var(--text3)'}}>{etiquetaDias(d)}</span>
                      </div>
                    )
                  })}
                  {p.urgentes.length>4&&<button onClick={()=>setAbierto(a=>({...a,[p.nombre]:!a[p.nombre]}))} style={{border:'none',background:'transparent',color:'var(--accent2)',fontWeight:700,fontSize:12,cursor:'pointer',textAlign:'left',padding:'4px 0'}}>{abierto[p.nombre]?'Ver menos':`Ver las ${p.urgentes.length} abiertas`}</button>}
                </div>
              ) : <div style={{fontSize:12,color:'var(--text3)'}}>Sin pendientes abiertos 🎉</div>}
            </div>
          )
        })}
      </div>
    </div>
  )
}

// ═══════════════════════════════════════════════════════
// INDICADORES DEL EQUIPO (líder)
// ═══════════════════════════════════════════════════════
const COLOR_TIPO = { asignada:'#0891b2', personal:'#d97706', subtarea:'#db2777' }
const NOMBRE_TIPO = { asignada:'Asignadas', personal:'Personales', subtarea:'Proyectos' }
const MESES_CORTOS = ['Ene','Feb','Mar','Abr','May','Jun','Jul','Ago','Sep','Oct','Nov','Dic']
const claveMes = d => `${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}`
const nombreMes = k => { const [y,m]=k.split('-').map(Number); return `${MESES_CORTOS[m-1]} ${y}` }
const mesAnterior = k => { const [y,m]=k.split('-').map(Number); const d=new Date(y,m-2,1); return claveMes(d) }
const soloFecha = d => { if(!d) return null; const x=new Date(d); x.setHours(0,0,0,0); return x }

function medirGrupo(lista) {
  const conLimite = lista.filter(t=>t.__lim)
  const aTiempo = conLimite.filter(t=>t.__fin<=t.__lim).length
  const conDias = lista.filter(t=>t.__dias!==null)
  return {
    n: lista.length,
    pctATiempo: conLimite.length ? Math.round(aTiempo/conLimite.length*100) : null,
    diasProm: conDias.length ? Math.round(conDias.reduce((s,t)=>s+t.__dias,0)/conDias.length*10)/10 : null,
    horas: Math.round(lista.reduce((s,t)=>s+(Number(t.tiempoMinutos)||0),0)/6)/10,
    horasTipo: ['asignada','personal','subtarea'].reduce((o,k)=>({...o,[k]:Math.round(lista.filter(t=>t.__tipo===k).reduce((s,t)=>s+(Number(t.tiempoMinutos)||0),0)/6)/10}),{}),
  }
}

function IndicadoresEquipo() {
  const [items, setItems] = useState([])
  const [cargando, setCargando] = useState(true)
  const [mes, setMes] = useState(claveMes(new Date()))

  const cargar = async () => {
    setCargando(true)
    try {
      const d = await cargarDesdeSheets('distribucion')
      if(!d) return
      const lista = [
        ...(d.tareasAsignadas||[]).map(t=>({...t,__tipo:'asignada'})),
        ...(d.misTareas||[]).map(t=>({...t,__tipo:'personal'})),
        ...subtareasDeData(d).map(t=>({...t,__tipo:'subtarea'})),
      ]
      const vistos = new Set()
      setItems(lista.filter(t=>{ const k=t.__tipo+'|'+(t.id||t.nombre); if(vistos.has(k)) return false; vistos.add(k); return true }))
    } finally { setCargando(false) }
  }
  useEffect(()=>{ cargar() },[])

  // Solo cuentan las tareas finalizadas con fecha de cierre.
  const finalizadas = items.filter(t=>(t.estado==='Finalizada'||t.estado==='Listo')).map(t=>{
    const fin = soloFecha(parseFechaFlexible(t.fechaFinalizacion))
    const ini = soloFecha(parseFechaFlexible(t.fechaCreacion))
    const lim = soloFecha(parseFechaFlexible(fechaLimiteItem(t)))
    return {...t,__fin:fin,__lim:lim,__dias:(fin&&ini)?Math.max(0,Math.round((fin-ini)/86400000)):null,__mes:fin?claveMes(fin):null}
  }).filter(t=>t.__fin)

  const mesesDisponibles = [...new Set([claveMes(new Date()),...finalizadas.map(t=>t.__mes)])].sort().reverse()
  const delMes = k => finalizadas.filter(t=>t.__mes===k)
  const actual = medirGrupo(delMes(mes))
  const previo = medirGrupo(delMes(mesAnterior(mes)))

  const ultimos6 = (()=>{ const r=[]; let k=mes; for(let i=0;i<6;i++){ r.unshift(k); k=mesAnterior(k) } return r })()
  const serie = ultimos6.map(k=>({k,...medirGrupo(delMes(k))}))

  const porPersona = RESPONSABLES.map(nombre=>({nombre,...medirGrupo(delMes(mes).filter(t=>normalizarNombreResponsable(t.responsable)===normalizarNombreResponsable(nombre)))}))
  const maxHorasPersona = Math.max(1,...porPersona.map(p=>p.horas))

  const delta = (a,b,sufijo='',menosEsMejor=false) => {
    if(a===null||b===null||a===undefined||b===undefined) return <span style={{fontSize:11,color:'var(--text3)'}}>sin dato del mes anterior</span>
    const d = Math.round((a-b)*10)/10
    if(d===0) return <span style={{fontSize:11,color:'var(--text3)'}}>= igual que {nombreMes(mesAnterior(mes))}</span>
    const bueno = menosEsMejor ? d<0 : d>0
    return <span style={{fontSize:11,fontWeight:700,color:bueno?'#16a25a':'#e03c3c'}}>{d>0?'▲':'▼'} {Math.abs(d)}{sufijo} vs {nombreMes(mesAnterior(mes))}</span>
  }

  const kpi = (titulo,valor,detalle,color,ayuda) => (
    <div title={ayuda} style={{...S.card,padding:'14px 16px',borderTop:'3px solid '+color,display:'flex',flexDirection:'column',gap:4}}>
      <div style={{fontSize:11,color:'var(--text3)',fontWeight:700,textTransform:'uppercase',letterSpacing:'.04em'}}>{titulo}</div>
      <div style={{fontSize:26,fontWeight:800,color:'var(--text)',fontFamily:'var(--mono)'}}>{valor}</div>
      {detalle}
    </div>
  )

  // Mini gráfico de barras (una sola medida, un solo eje)
  const MiniBarras = ({titulo,campo,color,formato}) => {
    const vals = serie.map(x=>x[campo]??0)
    const max = Math.max(1,...vals)
    const actualVal = serie[serie.length-1][campo]
    return (
      <div style={{...S.card,padding:'14px 16px'}}>
        <div style={{display:'flex',justifyContent:'space-between',alignItems:'baseline',marginBottom:10}}>
          <span style={{fontSize:12,fontWeight:700,color:'var(--text2)'}}>{titulo}</span>
          <span style={{fontSize:15,fontWeight:800,color:'var(--text)',fontFamily:'var(--mono)'}}>{actualVal===null?'—':formato(actualVal)}</span>
        </div>
        <div style={{display:'flex',alignItems:'flex-end',gap:6,height:90,borderBottom:'1px solid var(--border2)'}}>
          {serie.map((x,i)=>{
            const v = x[campo]
            const h = v ? Math.max(3,Math.round(v/max*86)) : 0
            const sel = i===serie.length-1
            return (
              <div key={x.k} title={`${nombreMes(x.k)}: ${v===null?'sin dato':formato(v)}`} style={{flex:1,height:'100%',display:'flex',alignItems:'flex-end',cursor:'default'}}>
                <div style={{width:'100%',height:h,background:color,opacity:sel?1:.35,borderRadius:'4px 4px 0 0'}}/>
              </div>
            )
          })}
        </div>
        <div style={{display:'flex',gap:6,marginTop:5}}>
          {serie.map((x,i)=><span key={x.k} style={{flex:1,textAlign:'center',fontSize:10,color:i===serie.length-1?'var(--text)':'var(--text3)',fontWeight:i===serie.length-1?700:400}}>{MESES_CORTOS[Number(x.k.split('-')[1])-1]}</span>)}
        </div>
      </div>
    )
  }

  const descargarExcel = () => {
    const wb = XLSX.utils.book_new()
    const resumen = serie.map(x=>({Mes:nombreMes(x.k),'Tareas finalizadas':x.n,'% cerradas a tiempo':x.pctATiempo??'','Días promedio de cierre':x.diasProm??'','Horas registradas':x.horas,'Horas asignadas':x.horasTipo.asignada,'Horas personales':x.horasTipo.personal,'Horas proyectos':x.horasTipo.subtarea}))
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(resumen), 'Mes a mes')
    const personas = porPersona.map(p=>({Persona:p.nombre,'Tareas finalizadas':p.n,'% a tiempo':p.pctATiempo??'','Días promedio de cierre':p.diasProm??'','Horas':p.horas,'Horas asignadas':p.horasTipo.asignada,'Horas personales':p.horasTipo.personal,'Horas proyectos':p.horasTipo.subtarea}))
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(personas), 'Por persona '+nombreMes(mes))
    const detalle = finalizadas.map(t=>({Mes:nombreMes(t.__mes),Persona:t.responsable||'',Tipo:NOMBRE_TIPO[t.__tipo],Tarea:t.nombre||'',Proyecto:t.proyecto||'','Creada':t.fechaCreacion?String(t.fechaCreacion).slice(0,10):'','Fecha límite':fechaLimiteItem(t)?String(fechaLimiteItem(t)).slice(0,10):'','Finalizada':t.__fin.toLocaleDateString('es-CO'),'A tiempo':t.__lim?(t.__fin<=t.__lim?'Sí':'No'):'Sin fecha','Días de cierre':t.__dias??'','Horas':Math.round((Number(t.tiempoMinutos)||0)/6)/10}))
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(detalle), 'Detalle')
    XLSX.writeFile(wb, `Indicadores_Marketing_${mes}.xlsx`)
  }

  const fmtH = v => `${v} h`
  const fmtPct = v => `${v}%`
  const fmtD = v => `${v} d`

  return (
    <div style={{display:'flex',flexDirection:'column',gap:18}}>
      <div style={{display:'flex',justifyContent:'space-between',alignItems:'center',gap:10,flexWrap:'wrap'}}>
        <div>
          <h2 style={{fontSize:20,margin:0}}>Indicadores del equipo</h2>
          <div style={{fontSize:12,color:'var(--text3)',marginTop:4}}>Productividad del equipo de Marketing según las tareas finalizadas en el mes{mes===claveMes(new Date())?' · mes en curso (cuenta hasta hoy)':''}</div>
        </div>
        <div style={{display:'flex',gap:8,alignItems:'center'}}>
          <select value={mes} onChange={e=>setMes(e.target.value)} style={{width:'auto',fontSize:12.5,padding:'7px 10px'}}>
            {mesesDisponibles.map(k=><option key={k} value={k}>{nombreMes(k)}</option>)}
          </select>
          <button onClick={cargar} style={S.btn('var(--bg3)','var(--text2)')}>{cargando?'Cargando…':'↻'}</button>
          <button onClick={descargarExcel} style={S.btn('#16a25a','#fff')}><Download size={14}/> Excel</button>
        </div>
      </div>

      <div style={{display:'grid',gridTemplateColumns:'repeat(auto-fit,minmax(200px,1fr))',gap:12}}>
        {kpi('Tareas finalizadas',actual.n,delta(actual.n,previo.n),'#2457d6','Tareas asignadas, personales y de proyectos cerradas en el mes')}
        {kpi('Cerradas a tiempo',actual.pctATiempo===null?'—':actual.pctATiempo+'%',delta(actual.pctATiempo,previo.pctATiempo,' pts'),'#16a25a','De las tareas con fecha límite, cuántas se cerraron ese día o antes')}
        {kpi('Días promedio de cierre',actual.diasProm===null?'—':actual.diasProm,delta(actual.diasProm,previo.diasProm,' d',true),'#f15a22','Días entre la creación y el cierre de cada tarea')}
        {kpi('Horas registradas',actual.horas+' h',delta(actual.horas,previo.horas,' h'),'#0d9488','Tiempo que cada persona reportó al finalizar')}
      </div>

      <div style={{...S.card,padding:'16px 18px'}}>
        <div style={{display:'flex',justifyContent:'space-between',alignItems:'center',flexWrap:'wrap',gap:10,marginBottom:12}}>
          <div style={{fontWeight:800,fontSize:15}}>Por persona · {nombreMes(mes)}</div>
          <div style={{display:'flex',gap:14,fontSize:11.5,color:'var(--text2)'}}>
            {Object.keys(COLOR_TIPO).map(k=><span key={k} style={{display:'flex',alignItems:'center',gap:5}}><span style={{width:10,height:10,borderRadius:3,background:COLOR_TIPO[k]}}/>{NOMBRE_TIPO[k]}</span>)}
          </div>
        </div>
        <div style={{overflowX:'auto'}}>
          <table style={{width:'100%',borderCollapse:'collapse',minWidth:720}}>
            <thead><tr>{['Persona','Finalizadas','A tiempo','Días de cierre','Horas por tipo'].map(h=><th key={h} style={{...S.th,textAlign:h==='Horas por tipo'?'left':'left'}}>{h}</th>)}</tr></thead>
            <tbody>
              {porPersona.map(p=>(
                <tr key={p.nombre}>
                  <td style={S.td}><span style={{display:'inline-flex',alignItems:'center',gap:8,fontWeight:700}}><span style={{width:24,height:24,borderRadius:'50%',background:colorPersona(p.nombre).c,color:'#fff',display:'inline-grid',placeItems:'center',fontSize:11}}>{p.nombre.charAt(0)}</span>{p.nombre}</span></td>
                  <td style={{...S.td,fontFamily:'var(--mono)'}}>{p.n}</td>
                  <td style={{...S.td,fontFamily:'var(--mono)',color:p.pctATiempo===null?'var(--text3)':p.pctATiempo>=80?'#16a25a':p.pctATiempo>=60?'#d97706':'#e03c3c',fontWeight:700}}>{p.pctATiempo===null?'—':p.pctATiempo+'%'}</td>
                  <td style={{...S.td,fontFamily:'var(--mono)'}}>{p.diasProm===null?'—':p.diasProm+' d'}</td>
                  <td style={{...S.td,minWidth:280}}>
                    <div style={{display:'flex',alignItems:'center',gap:8}}>
                      <div style={{flex:1,display:'flex',gap:2,height:14}}>
                        {['asignada','personal','subtarea'].map(k=>p.horasTipo[k]>0&&(
                          <div key={k} title={`${NOMBRE_TIPO[k]}: ${p.horasTipo[k]} h`} style={{width:`${p.horasTipo[k]/maxHorasPersona*100}%`,background:COLOR_TIPO[k],borderRadius:4,minWidth:4}}/>
                        ))}
                      </div>
                      <span style={{fontSize:12,fontWeight:700,fontFamily:'var(--mono)',minWidth:48,textAlign:'right'}}>{p.horas} h</span>
                    </div>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </div>

      <div>
        <div style={{fontWeight:800,fontSize:15,marginBottom:10}}>Mes a mes · últimos 6 meses</div>
        <div style={{display:'grid',gridTemplateColumns:'repeat(auto-fit,minmax(230px,1fr))',gap:12}}>
          <MiniBarras titulo="Tareas finalizadas" campo="n" color="#2457d6" formato={v=>v}/>
          <MiniBarras titulo="% cerradas a tiempo" campo="pctATiempo" color="#16a25a" formato={fmtPct}/>
          <MiniBarras titulo="Días promedio de cierre" campo="diasProm" color="#f15a22" formato={fmtD}/>
          <MiniBarras titulo="Horas registradas" campo="horas" color="#0d9488" formato={fmtH}/>
        </div>
      </div>

      <div style={{...S.card,padding:'16px 18px'}}>
        <div style={{fontWeight:800,fontSize:15,marginBottom:10}}>Tabla mes a mes</div>
        <div style={{overflowX:'auto'}}>
          <table style={{width:'100%',borderCollapse:'collapse',minWidth:640}}>
            <thead><tr>{['Mes','Finalizadas','% a tiempo','Días de cierre','Horas','Asignadas','Personales','Proyectos'].map(h=><th key={h} style={S.th}>{h}</th>)}</tr></thead>
            <tbody>{serie.slice().reverse().map(x=>(
              <tr key={x.k} style={{background:x.k===mes?'var(--accent-soft)':'transparent'}}>
                <td style={{...S.td,fontWeight:700}}>{nombreMes(x.k)}</td>
                <td style={{...S.td,fontFamily:'var(--mono)'}}>{x.n}</td>
                <td style={{...S.td,fontFamily:'var(--mono)'}}>{x.pctATiempo===null?'—':x.pctATiempo+'%'}</td>
                <td style={{...S.td,fontFamily:'var(--mono)'}}>{x.diasProm===null?'—':x.diasProm+' d'}</td>
                <td style={{...S.td,fontFamily:'var(--mono)'}}>{x.horas} h</td>
                <td style={{...S.td,fontFamily:'var(--mono)'}}>{x.horasTipo.asignada} h</td>
                <td style={{...S.td,fontFamily:'var(--mono)'}}>{x.horasTipo.personal} h</td>
                <td style={{...S.td,fontFamily:'var(--mono)'}}>{x.horasTipo.subtarea} h</td>
              </tr>
            ))}</tbody>
          </table>
        </div>
        <div style={{fontSize:11,color:'var(--text3)',marginTop:10}}>"A tiempo" solo considera tareas con fecha límite. Las horas son las que cada persona reporta al finalizar.</div>
      </div>
    </div>
  )
}

function TareasAsignadas({ data, setData, usuario }) {
  const responsableActual = nombrePersonaPorUsuario(usuario)
  const tareas = (data.tareasAsignadas || []).filter(
    t => normalizarNombreResponsable(t.responsable) === normalizarNombreResponsable(responsableActual)
  )
  const [cerrando,setCerrando] = useState(null)
  const [guardandoCierre,setGuardandoCierre] = useState(false)
  const [editando,setEditando] = useState(null)
  const [guardandoEdicion,setGuardandoEdicion] = useState(false)

  const abiertas = tareas.filter(t=>t.estado!=='Finalizada'&&t.estado!=='Cancelada')
  const cerradas = tareas.filter(t=>t.estado==='Finalizada'||t.estado==='Cancelada')

  const persistir = async (actualizada, anterior=null) => {
    const lista = tareas.map(t=>String(t.id)===String(actualizada.id)?actualizada:t)
    setData({...data,tareasAsignadas:lista})

    const uidAnterior = anterior ? obtenerUidResponsable(anterior.responsable) : uidPersonaPorUsuario(usuario)
    const uidNuevo = obtenerUidResponsable(actualizada.responsable) || uidPersonaPorUsuario(usuario)

    await actualizarFilaSheets('distribucion','tareasAsignadas',actualizada)

    if(uidAnterior && uidAnterior!=='distribucion' && uidAnterior!==uidNuevo) {
      await eliminarFilaSheets(uidAnterior,'tareasAsignadas',actualizada.id)
    }

    if(uidNuevo && uidNuevo!=='distribucion') {
      await actualizarFilaSheets(uidNuevo,'tareasAsignadas',actualizada)
    }
  }

  const cambiarEstado = async (t,estado) => {
    if(estado==='Finalizada'&&t.estado!=='Finalizada') {
      setCerrando(t)
      return
    }
    try { await persistir({...t,estado},t) }
    catch(e){ console.error(e); alert('No se pudo actualizar la tarea.') }
  }

  const confirmarFinalizacion = async tiempo => {
    if(!cerrando||guardandoCierre) return
    setGuardandoCierre(true)
    const actualizada = {...cerrando,estado:'Finalizada',fechaFinalizacion:new Date().toLocaleString('es-CO'),...tiempo}
    try {
      await persistir(actualizada,cerrando)
      await enviarCorreoFinalizacion({
        tipo:'tarea_finalizada',
        proyecto:{nombre:'Tarea asignada'},
        subtarea:{nombre:actualizada.nombre,responsable:actualizada.responsable,descripcion:actualizada.descripcion},
        // Responsable + quien asignó la tarea (el líder ya va siempre en copia).
        destinatarios:[obtenerCorreoResponsable(actualizada.responsable),obtenerCorreoResponsable(actualizada.asignadoPor)],
      })
      setCerrando(null)
    } catch(e) {
      console.error(e)
      alert('No se pudo finalizar la tarea.')
    } finally {
      setGuardandoCierre(false)
    }
  }

  const guardarEdicion = async form => {
    if(!form.nombre) return alert('La tarea debe tener nombre.')
    setGuardandoEdicion(true)
    try {
      const anterior = editando
      const actualizada = {...anterior,...form}
      await persistir(actualizada,anterior)

      if(normalizarNombreResponsable(anterior.responsable)!==normalizarNombreResponsable(actualizada.responsable)) {
        const email = obtenerCorreoResponsable(actualizada.responsable)
        if(email) {
          await enviarViaJsonp(SHEETS_CONFIG.distribucion.url,{
            accion:'enviar_correo_tarea',
            destinatario:email,
            copia:EMAIL_LIDER_PROY,
            asignadoPor:nombrePersonaPorUsuario(usuario),
            prioridad:actualizada.prioridad||'',
            comercial:actualizada.responsable,
            responsable:actualizada.responsable,
            tarea:actualizada.nombre,
            producto:actualizada.nombre,
            notas:actualizada.descripcion||'',
            descripcion:actualizada.descripcion||'',
            fechaLimite:actualizada.fechaLimite||'',
            mes:actualizada.fechaLimite||'',
            fecha:new Date().toLocaleDateString('es-CO'),
          })
        }
      }
      setEditando(null)
    } catch(e) {
      console.error(e)
      alert('No se pudo guardar la edición.')
    } finally {
      setGuardandoEdicion(false)
    }
  }

  const comentar = async (t,texto) => {
    await persistir({...t,comentarios:agregarComentarioA(t,responsableActual,texto)},t)
  }

  return (
    <div style={{display:'flex',flexDirection:'column',gap:16}}>
      <div style={{display:'grid',gridTemplateColumns:'repeat(3,1fr)',gap:12}}>
        <KpiCard icon={ListTodo} label="Asignadas" value={tareas.length} accent="var(--accent2)"/>
        <KpiCard icon={ListTodo} label="Abiertas" value={abiertas.length} accent="var(--yellow)"/>
        <KpiCard icon={Check} label="Finalizadas" value={cerradas.filter(t=>t.estado==='Finalizada').length} accent="var(--green)"/>
      </div>
      <SeccionesPorEstado items={tareas} vacio="Sin tareas asignadas" render={t=>(
        <TarjetaTarea key={t.id} t={t} autor={responsableActual}
          origen={`✍️ Asignada por ${t.asignadoPor||NOMBRE_LIDER}`}
          onEstado={e=>cambiarEstado(t,e)}
          onEditar={()=>setEditando(t)}
          onComentar={x=>comentar(t,x)}/>
      )}/>
      {cerrando&&<ModalTiempoTarea tarea={cerrando} onClose={()=>setCerrando(null)} onConfirm={confirmarFinalizacion} guardando={guardandoCierre}/>}
      {editando&&<ModalEditarTarea tarea={editando} onClose={()=>setEditando(null)} onSave={guardarEdicion} guardando={guardandoEdicion} titulo="Editar tarea asignada"/>}
    </div>
  )
}


// ═══════════════════════════════════════════════════════
// PROYECTOS
// ═══════════════════════════════════════════════════════
const EMAILS_EQUIPO = {
  'Emma':    'epabon@gulfcolombia.com',
  'María P': 'msilva@prolub.com.co',
  'Maria P': 'msilva@prolub.com.co',
  'Juan':    'acomercial@prolub.com.co',
  'Camilo':  'aalvarado@gulfcolombia.com',
  'Brayan':  'buruena@prolub.com.co',
  
}

const EMAIL_LIDER_PROY = 'epabon@gulfcolombia.com'
// Nombre que aparece cuando se asigna desde el perfil "Líder de Mercadeo".
const NOMBRE_LIDER = 'Emma'
const AREAS = ['Compras','Facturación','Logística','Comercial']
const RESPONSABLES = ['Emma','María P','Juan','Camilo','Brayan']

// Archivos personales de seguimiento.
// El Apps Script puede usar estos IDs para copiar tareas y proyectos
// al archivo individual del responsable.
const SHEETS_RESPONSABLES = {
  'Juan':   '1s6fkyyCihzOki9Fan9EKIIvxwlra-QizwI7fy210GUI',
  'Camilo': '1jVKNc8krqeClgfzaXr-i7YIHwuYRmjkoU35NEjz4oDk',
  'Brayan': '1nEdGAcy45hMckYxOC_SRfrYEqW6ifgRv9fFoJA75YlY',
  
}

const SHEETS_URL_PROY = SHEETS_CONFIG.distribucion.url

function normalizarNombreResponsable(nombre='') {
  return String(nombre)
    .trim()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g,'')
    .toLowerCase()
}

function obtenerCorreoResponsable(nombre='') {
  const normalizado = normalizarNombreResponsable(nombre)
  const mapa = {
    'emma': 'epabon@gulfcolombia.com',
    'maria p': 'msilva@prolub.com.co',
    'juan': 'acomercial@prolub.com.co',
    'camilo': 'aalvarado@gulfcolombia.com',
    'brayan': 'buruena@prolub.com.co',
  }
  return mapa[normalizado] || EMAILS_EQUIPO[nombre] || ''
}

function obtenerUidResponsable(nombre='') {
  const normalizado = normalizarNombreResponsable(nombre)
  const mapa = {
    'maria p': 'distribucion',
    'emma': 'industria',
    'juan': 'juan',
    'camilo': 'camilo',
    'brayan': 'julian',
  }
  return mapa[normalizado] || 'distribucion'
}

const ESTADO_PROY = {
  'Pendiente': { color:'var(--yellow)',  bg:'rgba(180,83,9,0.1)' },
  'En proceso':{ color:'var(--accent2)', bg:'var(--accent-soft)' },
  'En revisión':{ color:'#7c3aed', bg:'#ede9fe' },
  'Finalizada':{ color:'var(--green)',   bg:'var(--green-soft)'  },
}


// ── Envío confiable hacia Apps Script ───────────────────────────────
// Apps Script devuelve JSON, pero el navegador puede bloquear la lectura
// por CORS. Usamos GET con mode:'no-cors': la solicitud sí llega y ejecuta
// MailApp, aunque el frontend no pueda leer el cuerpo de la respuesta.
async function enviarViaJsonp(url, payload) {
  if(!url) return { ok:false, error:'No hay URL de Apps Script configurada' }

  const params = new URLSearchParams({
    data: JSON.stringify(payload),
    _ts: String(Date.now()),
  })

  const requestUrl = `${url}?${params.toString()}`

  try {
    await fetch(requestUrl, {
      method: 'GET',
      mode: 'no-cors',
      cache: 'no-store',
      redirect: 'follow',
    })

    // En no-cors la respuesta es opaca; si fetch no lanzó error,
    // la solicitud fue despachada al Apps Script.
    return { ok:true, mensaje:'Solicitud de correo enviada al Apps Script' }
  } catch(fetchError) {
    console.warn('Fetch hacia Apps Script falló; usando respaldo por imagen.', fetchError)

    // Respaldo: fuerza una petición GET aunque la respuesta no sea una imagen.
    return await new Promise(resolve => {
      const img = new Image()
      let terminado = false

      const finalizar = () => {
        if(terminado) return
        terminado = true
        resolve({ ok:true, mensaje:'Solicitud enviada mediante respaldo' })
      }

      img.onload = finalizar
      img.onerror = finalizar
      img.src = requestUrl

      setTimeout(finalizar, 5000)
    })
  }
}

async function enviarCorreoProyecto({ proyecto, subtarea, uid='distribucion', asignadoPor='' }) {
  const resp = subtarea?.responsable || proyecto.responsable
  const email = obtenerCorreoResponsable(resp)
  if(!email) {
    console.error('No se encontró correo para el responsable:', resp)
    return {ok:false, error:'No se encontró correo para '+resp}
  }
  const fechaEntrega = subtarea?.fechaEntrega || proyecto.fechaEntrega || ''
  // Generar enlace Google Calendar
  const titulo = encodeURIComponent(`Entrega: ${subtarea?.nombre || proyecto.nombre}`)
  const detalle = encodeURIComponent(`Proyecto: ${proyecto.nombre} | Responsable: ${resp} | Areas: ${(subtarea?.areas||proyecto.areas||[]).join(', ')}`)
  let calLink = ''
  if(fechaEntrega) {
    const d = new Date(fechaEntrega)
    const fmt = t => t.toISOString().replace(/[-:]/g,'').split('.')[0]+'Z'
    const start = fmt(d)
    const end = fmt(new Date(d.getTime()+3600000))
    calLink = `https://calendar.google.com/calendar/r/eventedit?text=${titulo}&dates=${start}/${end}&details=${detalle}&add=${encodeURIComponent(email)}`
  }
  // Enlace de calendario para el líder
  let calLinkLider = ''
  if(fechaEntrega) {
    const d2 = new Date(fechaEntrega)
    const fmt2 = t => t.toISOString().replace(/[-:]/g,'').split('.')[0]+'Z'
    const start2 = fmt2(d2)
    const end2 = fmt2(new Date(d2.getTime()+3600000))
    const titulo2 = encodeURIComponent(`Entrega: ${subtarea?.nombre || proyecto.nombre}`)
    const detalle2 = encodeURIComponent(`Proyecto: ${proyecto.nombre} | Responsable: ${resp} | Areas: ${(subtarea?.areas||proyecto.areas||[]).join(', ')}`)
    calLinkLider = `https://calendar.google.com/calendar/r/eventedit?text=${titulo2}&dates=${start2}/${end2}&details=${detalle2}&add=${encodeURIComponent(EMAIL_LIDER_PROY)}`
  }
  const urlProyecto = SHEETS_CONFIG[uid]?.url || SHEETS_URL_PROY
  try {
    const respuesta = await enviarViaJsonp(urlProyecto, {
      accion: 'enviar_correo_proyecto',
      destinatario: email,
      copia: EMAIL_LIDER_PROY,
      proyecto: proyecto.nombre,
      subtarea: subtarea?.nombre || '',
      responsable: resp,
      asignadoPor,
      prioridad: subtarea?.prioridad || proyecto.prioridad || '',
      areas: (subtarea?.areas||proyecto.areas||[]).join(', '),
      fechaEntrega,
      calLink,
      calLinkLider,
      descripcion: subtarea?.descripcion || proyecto.descripcion || '',
    })

    console.log('Correo proyecto:', respuesta)

    if(!respuesta?.ok) {
      console.error('Apps Script no confirmó el correo del proyecto:', respuesta)
    }

    return respuesta
  } catch(error) {
    console.error('Error enviando correo del proyecto:', error)
    return {ok:false, error:error?.message || 'Error enviando correo'}
  }
}


async function enviarCorreoFinalizacion({
  tipo,
  proyecto,
  subtarea=null,
  destinatarios=[],
}) {
  const correos = [...new Set(
    [EMAIL_LIDER_PROY, ...destinatarios]
      .map(v => String(v || '').trim())
      .filter(Boolean)
  )]

  if(!correos.length) {
    return {ok:false, error:'No hay destinatarios para la notificación.'}
  }

  try {
    return await enviarViaJsonp(SHEETS_URL_PROY, {
      accion: 'enviar_correo_finalizacion',
      tipo,
      destinatarios: correos.join(','),
      proyecto: proyecto?.nombre || '',
      subtarea: subtarea?.nombre || '',
      responsable: subtarea?.responsable || proyecto?.responsable || '',
      fechaFinalizacion: new Date().toLocaleString('es-CO'),
      descripcion: subtarea?.descripcion || proyecto?.descripcion || '',
    })
  } catch(error) {
    console.error('Error enviando notificación de finalización:', error)
    return {ok:false, error:error?.message || 'Error enviando correo de finalización'}
  }
}



// ═══════════════════════════════════════════════════════
// FORM PROYECTO — componente independiente (evita bug de re-render)
// ═══════════════════════════════════════════════════════
function FormProyecto({ form, setForm, onSave, titulo, onClose, guardando=false, textoGuardando='Guardando...' }) {
  return (
    <Modal title={titulo} onClose={onClose}>
      <div style={{display:'flex',flexDirection:'column',gap:14}}>
        <Field label="Nombre *"><input autoFocus value={form.nombre} onChange={e=>setForm({...form,nombre:e.target.value})} placeholder="Nombre del proyecto o tarea"/></Field>
        <Field label="Descripción"><textarea value={form.descripcion} onChange={e=>setForm({...form,descripcion:e.target.value})} rows={2} placeholder="Descripción breve" style={{resize:'vertical'}}/></Field>
        <div style={{display:'grid',gridTemplateColumns:'1fr 1fr',gap:12}}>
          <Field label="Responsable">
            <select value={form.responsable} onChange={e=>setForm({...form,responsable:e.target.value})}>
              <option value="">Sin asignar</option>
              {RESPONSABLES.map(r=><option key={r}>{r}</option>)}
            </select>
          </Field>
          <Field label="Fecha de entrega"><input type="date" value={form.fechaEntrega} onChange={e=>setForm({...form,fechaEntrega:e.target.value})}/></Field>
        </div>
        <Field label="Fecha de inicio (para el cronograma)"><input type="date" value={form.fechaInicio||''} onChange={e=>setForm({...form,fechaInicio:e.target.value})}/></Field>
        <div style={{display:'grid',gridTemplateColumns:'1fr 1fr',gap:12}}>
          <Field label="Estado">
            <select value={form.estado} onChange={e=>setForm({...form,estado:e.target.value})}>
              {Object.keys(ESTADO_PROY).map(e=><option key={e}>{e}</option>)}
            </select>
          </Field>
          <Field label="Prioridad">
            <select value={form.prioridad||'Media'} onChange={e=>setForm({...form,prioridad:e.target.value})}>
              {PRIORIDADES_TRABAJO.map(p=><option key={p}>{p}</option>)}
            </select>
          </Field>
        </div>
        <Field label="Áreas que intervienen">
          <div style={{display:'flex',gap:8,flexWrap:'wrap',marginTop:4}}>
            {AREAS.map(a=>(
              <label key={a} style={{display:'flex',alignItems:'center',gap:5,cursor:'pointer',fontSize:13,padding:'5px 10px',borderRadius:7,border:'1px solid var(--border2)',background:form.areas.includes(a)?'var(--accent-soft)':'var(--bg3)',color:form.areas.includes(a)?'var(--accent2)':'var(--text2)'}}>
                <input type="checkbox" checked={form.areas.includes(a)} onChange={e=>setForm({...form,areas:e.target.checked?[...form.areas,a]:form.areas.filter(x=>x!==a)})} style={{display:'none'}}/>
                {a}
              </label>
            ))}
          </div>
        </Field>
        <button
          onClick={onSave}
          disabled={guardando}
          style={{
            ...S.btn(guardando ? 'var(--bg3)' : 'var(--accent)', guardando ? 'var(--text3)' : '#fff'),
            marginTop:4,
            cursor:guardando ? 'not-allowed' : 'pointer',
            opacity:guardando ? 0.8 : 1,
            minHeight:38,
          }}
        >
          {guardando ? `⏳ ${textoGuardando}` : 'Guardar'}
        </button>
      </div>
    </Modal>
  )
}

const OPCIONES_TIEMPO = [
  {label:'15 min', minutos:15, valor:15, unidad:'minutos'},
  {label:'30 min', minutos:30, valor:30, unidad:'minutos'},
  {label:'45 min', minutos:45, valor:45, unidad:'minutos'},
  {label:'1 hora', minutos:60, valor:1, unidad:'horas'},
  {label:'1 h 15 min', minutos:75, valor:1.25, unidad:'horas'},
  {label:'1 h 30 min', minutos:90, valor:1.5, unidad:'horas'},
  {label:'1 h 45 min', minutos:105, valor:1.75, unidad:'horas'},
  {label:'2 horas', minutos:120, valor:2, unidad:'horas'},
  {label:'2 h 15 min', minutos:135, valor:2.25, unidad:'horas'},
  {label:'2 h 30 min', minutos:150, valor:2.5, unidad:'horas'},
  {label:'2 h 45 min', minutos:165, valor:2.75, unidad:'horas'},
  {label:'3 horas', minutos:180, valor:3, unidad:'horas'},
  {label:'4 horas', minutos:240, valor:4, unidad:'horas'},
  {label:'5 horas', minutos:300, valor:5, unidad:'horas'},
  {label:'6 horas', minutos:360, valor:6, unidad:'horas'},
  {label:'7 horas', minutos:420, valor:7, unidad:'horas'},
  {label:'8 horas', minutos:480, valor:8, unidad:'horas'},
]

// "Diseño · Camilo" / "Distribución" → "Camilo" / "María P"
function nombreCreador(creadoPor) {
  const u = (typeof USUARIOS!=='undefined'?USUARIOS:[]).find(x=>x.nombre===creadoPor)
  return u ? nombrePersonaPorUsuario(u) : (creadoPor||'—')
}

function nombrePersonaPorUsuario(usuario) {
  const mapa = {
    industria:'Emma',
    distribucion:'María P',
    presupuesto:'Juan',
    diseno:'Camilo',
    julian:'Brayan',
    lider:NOMBRE_LIDER,
  }
  return mapa[usuario?.id] || usuario?.nombre || ''
}

function uidPersonaPorUsuario(usuario) {
  const mapa = {
    industria:'industria',
    distribucion:'distribucion',
    presupuesto:'juan',
    diseno:'camilo',
    julian:'julian',
  }
  return mapa[usuario?.id] || usuario?.id || 'distribucion'
}

function formatoTiempoTarea(t) {
  const minutos = Number(t?.tiempoMinutos || 0)
  if(!minutos) return '—'
  if(minutos < 60) return minutos + ' min'
  if(minutos < 480) {
    const h = Math.floor(minutos/60)
    const m = Math.round(minutos%60)
    return m ? `${h} h ${m} min` : `${h} h`
  }
  const dias = minutos/480
  return Number.isInteger(dias) ? `${dias} día${dias===1?'':'s'}` : `${dias.toFixed(1)} días`
}

function parseFechaFlexible(valor) {
  if(!valor) return null
  if(valor instanceof Date && !isNaN(valor)) return valor
  const s = String(valor).trim()
  let m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/)
  if(m) return new Date(Number(m[1]),Number(m[2])-1,Number(m[3]))
  m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/)
  if(m) return new Date(Number(m[3]),Number(m[2])-1,Number(m[1]))
  const d = new Date(s)
  return isNaN(d)?null:d
}


const PRIORIDADES_TRABAJO = ['Urgente','Alta','Media','Baja']

function prioridadVisual(prioridad='Media') {
  const p = prioridad || 'Media'
  const mapa = {
    Urgente:{color:'#dc2626',bg:'#fee2e2',icon:'⚡'},
    Alta:{color:'#ea580c',bg:'#ffedd5',icon:'↑'},
    Media:{color:'#2457d6',bg:'#dbeafe',icon:'•'},
    Baja:{color:'#0284c7',bg:'#e0f2fe',icon:'↓'},
  }
  return mapa[p] || mapa.Media
}

function estadoVencimiento(item) {
  if(item?.estado==='Finalizada' || item?.estado==='Cancelada') return {tipo:'finalizada',label:'Finalizada',color:'#16a34a',bg:'#dcfce7'}
  const valor = item?.fechaLimite || item?.fechaEntrega
  const fecha = parseFechaFlexible(valor)
  if(!fecha) return {tipo:'sinfecha',label:'Sin fecha',color:'#64748b',bg:'#f1f5f9'}
  const hoy = new Date(); hoy.setHours(0,0,0,0); fecha.setHours(0,0,0,0)
  const dias = Math.ceil((fecha-hoy)/86400000)
  if(dias < 0) return {tipo:'vencida',label:`Vencida hace ${Math.abs(dias)} día${Math.abs(dias)===1?'':'s'}`,color:'#dc2626',bg:'#fee2e2'}
  if(dias === 0) return {tipo:'hoy',label:'Vence hoy',color:'#dc2626',bg:'#fee2e2'}
  if(dias <= 2) return {tipo:'proxima',label:`Vence en ${dias} día${dias===1?'':'s'}`,color:'#d97706',bg:'#fef3c7'}
  return {tipo:'atiempo',label:`${dias} días restantes`,color:'#16a34a',bg:'#dcfce7'}
}

function cumplimientoProyecto(proyecto) {
  const fin = parseFechaFlexible(proyecto?.fechaFinalizacion)
  const limite = parseFechaFlexible(proyecto?.fechaEntrega)
  if(!fin || !limite) return {label:'Sin dato',color:'#64748b',dias:0}
  fin.setHours(0,0,0,0); limite.setHours(0,0,0,0)
  const dif = Math.round((limite-fin)/86400000)
  if(dif>=0) return {label:dif===0?'Cerrado en fecha':`Cerrado ${dif} día${dif===1?'':'s'} antes`,color:'#16a34a',dias:dif}
  return {label:`Cerrado ${Math.abs(dif)} día${Math.abs(dif)===1?'':'s'} tarde`,color:'#dc2626',dias:dif}
}

function BadgePrioridad({prioridad}) {
  const p=prioridadVisual(prioridad)
  return <span style={{fontSize:10,fontWeight:800,padding:'3px 8px',borderRadius:999,background:p.bg,color:p.color,whiteSpace:'nowrap'}}>{p.icon} {prioridad||'Media'}</span>
}

function BadgeVencimiento({item}) {
  const v=estadoVencimiento(item)
  return <span style={{fontSize:10,fontWeight:700,padding:'3px 8px',borderRadius:999,background:v.bg,color:v.color,whiteSpace:'nowrap'}}>{v.label}</span>
}

function resumenProyecto(proyecto) {
  const subs = proyecto?.subtareas || []
  const finalizadas = subs.filter(s=>s.estado==='Finalizada')
  const minutos = finalizadas.reduce((sum,s)=>sum+Number(s.tiempoMinutos||0),0)
  const inicio = parseFechaFlexible(proyecto?.fechaCreacion)
  const fechasCierre = finalizadas.map(s=>parseFechaFlexible(s.fechaFinalizacion)).filter(Boolean)
  const cierre = parseFechaFlexible(proyecto?.fechaFinalizacion) || (fechasCierre.length ? new Date(Math.max(...fechasCierre.map(d=>d.getTime()))) : null)
  let dias = 0
  if(inicio && cierre) dias = Math.max(0,Math.ceil((cierre-inicio)/(24*60*60*1000)))
  const personas = [...new Set([proyecto?.responsable,...subs.map(s=>s.responsable)].filter(Boolean))]
  const cumplimiento = cumplimientoProyecto({...proyecto,fechaFinalizacion:cierre||proyecto?.fechaFinalizacion})
  return {total:subs.length,finalizadas:finalizadas.length,minutos,dias,cierre,personas,cumplimiento}
}

function ModalTiempoTarea({ tarea, onClose, onConfirm, guardando=false }) {
  const [tipo, setTipo] = useState('lista')
  const [opcion, setOpcion] = useState('60')
  const [dias, setDias] = useState('1')

  const confirmar = () => {
    if(tipo==='dias') {
      const n = Math.max(1, Number(dias)||1)
      onConfirm({tiempoValor:n,tiempoUnidad:'dias',tiempoMinutos:n*480})
      return
    }
    const opt = OPCIONES_TIEMPO.find(o=>String(o.minutos)===String(opcion)) || OPCIONES_TIEMPO[3]
    onConfirm({tiempoValor:opt.valor,tiempoUnidad:opt.unidad,tiempoMinutos:opt.minutos})
  }

  return (
    <Modal title="Finalizar tarea" onClose={()=>!guardando&&onClose()}>
      <div style={{display:'flex',flexDirection:'column',gap:16}}>
        <div style={{background:'var(--bg3)',padding:14,borderRadius:10}}>
          <div style={{fontSize:11,color:'var(--text3)',marginBottom:4}}>Tarea</div>
          <div style={{fontWeight:700,fontSize:14}}>{tarea?.nombre}</div>
        </div>
        <div style={{fontSize:13,color:'var(--text2)'}}>¿Cuánto tiempo te tomó completar esta tarea?</div>
        <div style={{display:'flex',gap:8}}>
          <button onClick={()=>setTipo('lista')} disabled={guardando}
            style={{...S.btn(tipo==='lista'?'var(--accent)':'var(--bg3)',tipo==='lista'?'#fff':'var(--text2)'),flex:1,justifyContent:'center'}}>
            Minutos / horas
          </button>
          <button onClick={()=>setTipo('dias')} disabled={guardando}
            style={{...S.btn(tipo==='dias'?'var(--accent)':'var(--bg3)',tipo==='dias'?'#fff':'var(--text2)'),flex:1,justifyContent:'center'}}>
            Días
          </button>
        </div>
        {tipo==='lista' ? (
          <Field label="Tiempo empleado">
            <select value={opcion} onChange={e=>setOpcion(e.target.value)}>
              {OPCIONES_TIEMPO.map(o=><option key={o.minutos} value={o.minutos}>{o.label}</option>)}
            </select>
          </Field>
        ) : (
          <Field label="Cantidad de días">
            <input type="number" min="1" step="1" value={dias} onChange={e=>setDias(e.target.value)}/>
          </Field>
        )}
        <button onClick={confirmar} disabled={guardando}
          style={{...S.btn(guardando?'var(--bg3)':'var(--green)',guardando?'var(--text3)':'#fff'),justifyContent:'center',minHeight:40}}>
          {guardando ? '⏳ Guardando cierre...' : '✅ Finalizar tarea'}
        </button>
      </div>
    </Modal>
  )
}



function ModalEditarTarea({ tarea, onClose, onSave, guardando=false, permiteResponsable=true, titulo='Editar tarea' }) {
  const [form,setForm] = useState({
    ...tarea,
    areas:Array.isArray(tarea?.areas)
      ? tarea.areas
      : String(tarea?.areas||'').split(',').map(x=>x.trim()).filter(Boolean)
  })

  return (
    <Modal title={titulo} onClose={()=>!guardando&&onClose()} wide>
      <div style={{display:'grid',gridTemplateColumns:'1fr 1fr',gap:14}}>
        <Field label="Nombre *" span>
          <input value={form.nombre||''} onChange={e=>setForm({...form,nombre:e.target.value})}/>
        </Field>
        <Field label="Descripción" span>
          <textarea rows={3} value={form.descripcion||''} onChange={e=>setForm({...form,descripcion:e.target.value})}/>
        </Field>

        {permiteResponsable&&(
          <Field label="Responsable">
            <select value={form.responsable||''} onChange={e=>setForm({...form,responsable:e.target.value})}>
              <option value="">Sin asignar</option>
              {RESPONSABLES.map(r=><option key={r}>{r}</option>)}
            </select>
          </Field>
        )}

        <Field label="Fecha límite">
          <input type="date" value={String(form.fechaLimite||'').slice(0,10)} onChange={e=>setForm({...form,fechaLimite:e.target.value})}/>
        </Field>

        <Field label="Estado">
          <select value={form.estado||'Pendiente'} onChange={e=>setForm({...form,estado:e.target.value})}>
            {['Pendiente','En proceso','Finalizada','Cancelada'].map(s=><option key={s}>{s}</option>)}
          </select>
        </Field>
        <Field label="Prioridad">
          <select value={form.prioridad||'Media'} onChange={e=>setForm({...form,prioridad:e.target.value})}>
            {PRIORIDADES_TRABAJO.map(p=><option key={p}>{p}</option>)}
          </select>
        </Field>

        <Field label="Áreas que intervienen" span>
          <div style={{display:'flex',gap:8,flexWrap:'wrap'}}>
            {AREAS.map(a=>(
              <label key={a} style={{
                fontSize:12,padding:'6px 10px',border:'1px solid var(--border2)',
                borderRadius:7,cursor:'pointer',
                background:form.areas.includes(a)?'var(--accent-soft)':'var(--bg3)',
                color:form.areas.includes(a)?'var(--accent2)':'var(--text2)'
              }}>
                <input
                  type="checkbox"
                  style={{display:'none'}}
                  checked={form.areas.includes(a)}
                  onChange={e=>setForm({
                    ...form,
                    areas:e.target.checked?[...form.areas,a]:form.areas.filter(x=>x!==a)
                  })}
                />
                {a}
              </label>
            ))}
          </div>
        </Field>
      </div>

      <div style={{display:'flex',justifyContent:'flex-end',gap:8,marginTop:20}}>
        <button disabled={guardando} onClick={onClose} style={S.btn('var(--bg3)','var(--text2)')}>Cancelar</button>
        <button disabled={guardando} onClick={()=>onSave(form)}
          style={S.btn(guardando?'var(--bg3)':'var(--accent)',guardando?'var(--text3)':'#fff')}>
          {guardando?'⏳ Guardando cambios...':'Guardar cambios'}
        </button>
      </div>
    </Modal>
  )
}

// ═══════════════════════════════════════════════════════
// MIS TAREAS — tareas personales del usuario
// ═══════════════════════════════════════════════════════
function MisTareas({ data, setData, usuario }) {
  const persona = nombrePersonaPorUsuario(usuario)
  const uid = uidPersonaPorUsuario(usuario)

  // Cada usuario ve únicamente sus tareas personales.
  // Distribución también funciona como archivo central, por eso filtramos por responsable.
  const tareas = (data.misTareas || []).filter(t=>
    normalizarNombreResponsable(t.responsable || t.asignadoPor) === normalizarNombreResponsable(persona)
  )

  const [modal,setModal] = useState(false)
  const [guardando,setGuardando] = useState(false)
  const [cerrando,setCerrando] = useState(null)
  const [guardandoCierre,setGuardandoCierre] = useState(false)
  const [editando,setEditando] = useState(null)
  const [guardandoEdicion,setGuardandoEdicion] = useState(false)
  const [eliminandoId,setEliminandoId] = useState(null)
  const [filtroVista,setFiltroVista] = useState('abiertas')
  const [form,setForm] = useState({nombre:'',descripcion:'',areas:[],fechaLimite:'',estado:'Pendiente'})

  const crear = async () => {
    if(guardando) return
    if(!form.nombre) return alert('Escribe el nombre de la tarea.')
    setGuardando(true)
    const nueva = {
      id:Date.now(),...form,responsable:persona,asignadoPor:persona,
      fechaCreacion:new Date().toLocaleString('es-CO'),
      fechaFinalizacion:'',tiempoValor:'',tiempoUnidad:'',tiempoMinutos:0
    }
    try {
      setData({...data,misTareas:[...(data.misTareas||[]),nueva]})
      await insertarFilaSheets(uid,'misTareas',nueva)
      if(uid!=='distribucion') await insertarFilaSheets('distribucion','misTareas',nueva)
      setModal(false)
      setForm({nombre:'',descripcion:'',areas:[],fechaLimite:'',estado:'Pendiente'})
    } catch(e) {
      console.error(e)
      alert('No se pudo guardar la tarea.')
    } finally { setGuardando(false) }
  }

  const persistir = async actualizada => {
    const lista = (data.misTareas||[]).map(t=>String(t.id)===String(actualizada.id)?actualizada:t)
    setData({...data,misTareas:lista})
    await actualizarFilaSheets(uid,'misTareas',actualizada)
    if(uid!=='distribucion') {
      await actualizarFilaSheets('distribucion','misTareas',actualizada)
    }
  }

  const cambiarEstado = async (t,estado) => {
    if(estado==='Finalizada'&&t.estado!=='Finalizada') return setCerrando(t)
    try { await persistir({...t,estado}) } catch(e){console.error(e)}
  }

  const confirmarFinalizacion = async tiempo => {
    if(!cerrando||guardandoCierre) return
    setGuardandoCierre(true)
    const actualizada = {
      ...cerrando,
      estado:'Finalizada',
      fechaFinalizacion:new Date().toLocaleString('es-CO'),
      ...tiempo
    }
    try {
      await persistir(actualizada)
      await enviarCorreoFinalizacion({
        tipo:'tarea_finalizada',
        proyecto:{nombre:'Tarea personal'},
        subtarea:{nombre:actualizada.nombre,responsable:persona,descripcion:actualizada.descripcion},
        destinatarios:[obtenerCorreoResponsable(persona)],
      })
      setCerrando(null)
    } finally { setGuardandoCierre(false) }
  }

  const guardarEdicion = async formEdit => {
    if(!formEdit.nombre) return alert('La tarea debe tener nombre.')
    setGuardandoEdicion(true)
    try {
      await persistir({...editando,...formEdit,responsable:persona,asignadoPor:persona})
      setEditando(null)
    } catch(e) {
      console.error(e)
      alert('No se pudo guardar la edición.')
    } finally {
      setGuardandoEdicion(false)
    }
  }

  const eliminar = async id => {
    if(!confirm('¿Eliminar esta tarea personal?')) return
    setEliminandoId(id)
    try {
      setData({...data,misTareas:(data.misTareas||[]).filter(t=>String(t.id)!==String(id))})
      await eliminarFilaSheets(uid,'misTareas',id)
      if(uid!=='distribucion') await eliminarFilaSheets('distribucion','misTareas',id)
    } catch(e) {
      console.error(e)
    } finally {
      setEliminandoId(null)
    }
  }

  const ahora = new Date()
  const abiertas = tareas.filter(t=>!['Finalizada','Cancelada','Listo'].includes(t.estado))
  const finalizadas = tareas.filter(t=>t.estado==='Finalizada'||t.estado==='Listo')
  const vencidas = abiertas.filter(t=>{
    const f=parseFechaFlexible(t.fechaLimite)
    return f && f < ahora
  })
  const minutosTotales = finalizadas.reduce((s,t)=>s+(Number(t.tiempoMinutos)||0),0)
  const promedioMin = finalizadas.length>0 ? Math.round(minutosTotales/finalizadas.length) : 0

  const diasCierre = finalizadas.map(t=>{
    const ini=parseFechaFlexible(t.fechaCreacion)
    const fin=parseFechaFlexible(t.fechaFinalizacion)
    if(!ini||!fin) return null
    return Math.max(0,Math.ceil((fin-ini)/(1000*60*60*24)))
  }).filter(v=>v!==null)
  const promedioDias = diasCierre.length ? (diasCierre.reduce((s,v)=>s+v,0)/diasCierre.length).toFixed(1) : '—'

  const tareasVista = filtroVista==='todas'
    ? tareas
    : filtroVista==='finalizadas'
      ? finalizadas
      : abiertas

  const comentar = async (t,texto) => {
    await persistir({...t,comentarios:agregarComentarioA(t,persona,texto)})
  }
  const kpi = (label,valor,color) => (
    <div style={{...S.card,padding:'12px 14px',borderTop:'3px solid '+color,background:`linear-gradient(180deg, color-mix(in srgb, ${color} 9%, white) 0%, #fff 70%)`}}>
      <div style={{fontSize:10,color:'var(--text3)',textTransform:'uppercase',letterSpacing:'.05em',fontWeight:700}}>{label}</div>
      <div style={{fontSize:21,fontWeight:800,color,marginTop:4}}>{valor}</div>
    </div>
  )

  return (
    <div style={{display:'flex',flexDirection:'column',gap:16}}>
      <div style={{display:'flex',justifyContent:'space-between',alignItems:'center',gap:12,flexWrap:'wrap'}}>
        <div style={{fontSize:12,color:'var(--text3)'}}>Tus tareas personales · solo las ves tú (y el líder en el resumen del equipo)</div>
        <button onClick={()=>setModal(true)} style={S.btn('var(--accent)','#fff')}><PlusCircle size={15}/> Nueva tarea</button>
      </div>

      <div style={{display:'grid',gridTemplateColumns:'repeat(auto-fit,minmax(140px,1fr))',gap:10}}>
        {kpi('Abiertas',abiertas.length,'#f15a22')}
        {kpi('Vencidas',vencidas.length,vencidas.length?'#e03c3c':'#16a25a')}
        {kpi('Finalizadas',finalizadas.length,'#0d9488')}
        {kpi('Tiempo trabajado',formatoTiempoTarea({tiempoMinutos:minutosTotales}),'#2457d6')}
      </div>

      <SeccionesPorEstado items={tareas} vacio="Aún no tienes tareas personales. Crea una con Nueva tarea." render={t=>(
        <TarjetaTarea key={t.id} t={t} autor={persona}
          origen="🙋 Personal"
          onEstado={e=>cambiarEstado(t,e)}
          onEditar={()=>setEditando(t)}
          onEliminar={()=>eliminar(t.id)}
          onComentar={x=>comentar(t,x)}/>
      )}/>

      {modal&&(
        <Modal title="Nueva tarea personal" onClose={()=>!guardando&&setModal(false)}>
          <div style={{display:'flex',flexDirection:'column',gap:14}}>
            <Field label="Nombre *"><input value={form.nombre} onChange={e=>setForm({...form,nombre:e.target.value})}/></Field>
            <Field label="Descripción"><textarea rows={2} value={form.descripcion} onChange={e=>setForm({...form,descripcion:e.target.value})}/></Field>
            <Field label="Fecha límite"><input type="date" value={form.fechaLimite} onChange={e=>setForm({...form,fechaLimite:e.target.value})}/></Field>
            <Field label="Áreas que intervienen">
              <div style={{display:'flex',gap:7,flexWrap:'wrap'}}>
                {AREAS.map(a=>(
                  <label key={a} style={{fontSize:12,padding:'5px 9px',border:'1px solid var(--border2)',borderRadius:6,cursor:'pointer',background:form.areas.includes(a)?'var(--accent-soft)':'var(--bg3)'}}>
                    <input type="checkbox" style={{display:'none'}} checked={form.areas.includes(a)}
                      onChange={e=>setForm({...form,areas:e.target.checked?[...form.areas,a]:form.areas.filter(x=>x!==a)})}/>
                    {a}
                  </label>
                ))}
              </div>
            </Field>
            <button onClick={crear} disabled={guardando}
              style={{...S.btn(guardando?'var(--bg3)':'var(--accent)',guardando?'var(--text3)':'#fff'),justifyContent:'center'}}>
              {guardando?'⏳ Guardando tarea...':'Crear tarea'}
            </button>
          </div>
        </Modal>
      )}

      {cerrando&&<ModalTiempoTarea tarea={cerrando} onClose={()=>setCerrando(null)} onConfirm={confirmarFinalizacion} guardando={guardandoCierre}/>}
      {editando&&<ModalEditarTarea tarea={editando} onClose={()=>setEditando(null)} onSave={guardarEdicion} guardando={guardandoEdicion} permiteResponsable={false} titulo="Editar mi tarea"/>}
    </div>
  )
}

// ═══════════════════════════════════════════════════════
// CRONOGRAMA (GANTT) DE PROYECTOS — lo ve todo el equipo
// ═══════════════════════════════════════════════════════
const DIA_MS = 86400000
const aDia = d => { const x = new Date(d); x.setHours(0,0,0,0); return x }
function rangoActividad(s, proyecto) {
  const fin = parseFechaFlexible(s.fechaEntrega) || parseFechaFlexible(proyecto?.fechaEntrega)
  let ini = parseFechaFlexible(s.fechaInicio) || parseFechaFlexible(s.fechaCreacion) || parseFechaFlexible(proyecto?.fechaInicio) || parseFechaFlexible(proyecto?.fechaCreacion)
  if(!fin && !ini) return null
  const f = aDia(fin || new Date(ini.getTime()+3*DIA_MS))
  let i = aDia(ini || new Date(f.getTime()-3*DIA_MS))
  if(i>f) i = new Date(f)
  return { ini:i, fin:f }
}

function CronogramaProyectos({ proyectos, personaActual }) {
  const [alcance, setAlcance] = useState('equipo')      // equipo | mios
  const [verFinalizados, setVerFinalizados] = useState(false)
  const [escala, setEscala] = useState('semanas')       // semanas | meses
  const [cerrados, setCerrados] = useState({})
  const hoy = aDia(new Date())
  const pxDia = escala==='semanas' ? 22 : 7
  const yo = normalizarNombreResponsable(personaActual)

  const filas = proyectos
    .filter(p => verFinalizados || p.estado!=='Finalizada')
    .filter(p => alcance==='equipo' || normalizarNombreResponsable(p.responsable)===yo || (p.subtareas||[]).some(s=>normalizarNombreResponsable(s.responsable)===yo))
    .map(p => {
      const subs = (p.subtareas||[])
        .filter(s => verFinalizados || s.estado!=='Finalizada' || p.estado==='Finalizada')
        .map(s => ({...s, __r: rangoActividad(s,p)}))
        .filter(s => s.__r)
        .sort((a,b)=>a.__r.ini-b.__r.ini)
      const propio = rangoActividad({fechaInicio:p.fechaInicio,fechaCreacion:p.fechaCreacion,fechaEntrega:p.fechaEntrega}, null)
      const rangos = [propio, ...subs.map(s=>s.__r)].filter(Boolean)
      if(!rangos.length) return null
      const ini = new Date(Math.min(...rangos.map(r=>r.ini)))
      const fin = new Date(Math.max(...rangos.map(r=>r.fin)))
      const todas = p.subtareas||[]
      const pct = todas.length ? Math.round(todas.filter(s=>s.estado==='Finalizada').length/todas.length*100) : (p.estado==='Finalizada'?100:0)
      const personas = [...new Set([p.responsable, ...todas.map(s=>s.responsable)].filter(Boolean))]
      return { p, subs, ini, fin, pct, personas }
    })
    .filter(Boolean)
    .sort((a,b)=>a.ini-b.ini)

  if(!filas.length) return (
    <div style={{...S.card,padding:44,textAlign:'center',color:'var(--text3)'}}>
      <div style={{fontSize:30,marginBottom:8}}>📅</div>
      <div style={{fontWeight:700,color:'var(--text)'}}>No hay proyectos con fechas para mostrar</div>
      <div style={{fontSize:13,marginTop:4}}>Ponle fecha de entrega (y si quieres, de inicio) a los proyectos y actividades.</div>
    </div>
  )

  // Rango visible: desde el inicio más temprano (máx. 2 semanas antes de hoy) hasta el último fin
  let desde = new Date(Math.min(...filas.map(f=>f.ini)))
  let hasta = new Date(Math.max(...filas.map(f=>f.fin), hoy.getTime()+14*DIA_MS))
  desde = aDia(new Date(Math.max(desde.getTime(), hoy.getTime()-60*DIA_MS)))
  desde = new Date(desde.getTime() - ((desde.getDay()+6)%7)*DIA_MS)   // arranca en lunes
  hasta = new Date(hasta.getTime()+7*DIA_MS)
  const totalDias = Math.round((hasta-desde)/DIA_MS)
  const ancho = totalDias*pxDia
  const xDe = d => Math.round((aDia(d)-desde)/DIA_MS)*pxDia
  const anchoDe = r => Math.max(pxDia, (Math.round((r.fin-r.ini)/DIA_MS)+1)*pxDia)

  // Encabezado: meses y semanas
  const meses = []; const semanas = []
  for(let d=new Date(desde); d<hasta; d=new Date(d.getTime()+DIA_MS)) {
    if(d.getDate()===1 || d.getTime()===desde.getTime()) meses.push(new Date(d))
    if(d.getDay()===1) semanas.push(new Date(d))
  }
  const COL_IZQ = 270
  const xHoy = xDe(hoy) + Math.round(pxDia/2)
  const LineaHoy = ({etiqueta}) => (
    <div style={{position:'absolute',top:0,bottom:0,left:xHoy,width:2,background:'#f37021',zIndex:1,pointerEvents:'none'}}>
      {etiqueta&&<span style={{position:'absolute',top:2,left:4,fontSize:9.5,fontWeight:800,color:'#f37021',whiteSpace:'nowrap'}}>HOY</span>}
    </div>
  )
  const ALTO = 34

  const BarraActividad = ({ s, p }) => {
    const c = colorPersona(s.responsable)
    const fin = s.estado==='Finalizada'
    const vencida = !fin && s.__r.fin < hoy
    const mia = normalizarNombreResponsable(s.responsable)===yo
    return (
      <div title={`${s.nombre}\n${s.responsable||'Sin responsable'} · ${s.estado||'Pendiente'}\n${s.__r.ini.toLocaleDateString('es-CO')} → ${s.__r.fin.toLocaleDateString('es-CO')}`}
        style={{position:'absolute',zIndex:2,top:7,left:xDe(s.__r.ini),width:anchoDe(s.__r),height:ALTO-14,borderRadius:6,
          background:fin?c.bg:c.c,opacity:fin?.75:1,border:vencida?'2px solid #e03c3c':mia?'2px solid #0f172a':'none',
          color:fin?c.c:'#fff',fontSize:10.5,fontWeight:700,display:'flex',alignItems:'center',padding:'0 6px',overflow:'hidden',whiteSpace:'nowrap',boxSizing:'border-box'}}>
        {fin?'✓ ':''}{s.responsable||'—'}
      </div>
    )
  }

  return (
    <div style={{display:'flex',flexDirection:'column',gap:12}}>
      <div style={{display:'flex',gap:10,alignItems:'center',flexWrap:'wrap'}}>
        <div style={{display:'flex',background:'var(--bg3)',borderRadius:10,padding:3}}>
          {[['equipo','Todo el equipo'],['mios','Donde participo']].map(([id,l])=>(
            <button key={id} onClick={()=>setAlcance(id)} style={{border:'none',cursor:'pointer',fontFamily:'var(--font)',fontSize:12.5,fontWeight:alcance===id?700:500,padding:'7px 12px',borderRadius:8,background:alcance===id?'#fff':'transparent',color:alcance===id?'var(--accent2)':'var(--text2)'}}>{l}</button>
          ))}
        </div>
        <div style={{display:'flex',background:'var(--bg3)',borderRadius:10,padding:3}}>
          {[['semanas','Semanas'],['meses','Meses']].map(([id,l])=>(
            <button key={id} onClick={()=>setEscala(id)} style={{border:'none',cursor:'pointer',fontFamily:'var(--font)',fontSize:12.5,fontWeight:escala===id?700:500,padding:'7px 12px',borderRadius:8,background:escala===id?'#fff':'transparent',color:escala===id?'var(--accent2)':'var(--text2)'}}>{l}</button>
          ))}
        </div>
        <label style={{display:'flex',alignItems:'center',gap:6,fontSize:12.5,color:'var(--text2)',cursor:'pointer'}}>
          <input type="checkbox" checked={verFinalizados} onChange={e=>setVerFinalizados(e.target.checked)} style={{width:'auto'}}/> Mostrar finalizados
        </label>
        <div style={{marginLeft:'auto',display:'flex',gap:10,flexWrap:'wrap',fontSize:11,color:'var(--text2)'}}>
          {RESPONSABLES.map(r=><span key={r} style={{display:'flex',alignItems:'center',gap:4}}><span style={{width:10,height:10,borderRadius:3,background:colorPersona(r).c}}/>{r}</span>)}
          <span style={{display:'flex',alignItems:'center',gap:4}}><span style={{width:10,height:10,borderRadius:3,border:'2px solid #e03c3c'}}/>Vencida</span>
        </div>
      </div>

      <div style={{...S.card,padding:0,overflow:'auto',maxHeight:'calc(100vh - 260px)'}}>
        <div style={{display:'grid',gridTemplateColumns:`${COL_IZQ}px ${ancho}px`,minWidth:COL_IZQ+ancho}}>
          {/* Encabezado */}
          <div style={{position:'sticky',top:0,left:0,zIndex:4,background:'var(--bg3)',borderBottom:'1px solid var(--border2)',borderRight:'1px solid var(--border2)',padding:'8px 12px',fontSize:11,fontWeight:800,color:'var(--text3)',textTransform:'uppercase',display:'flex',alignItems:'flex-end'}}>Proyecto / actividad</div>
          <div style={{position:'sticky',top:0,zIndex:3,background:'var(--bg3)',borderBottom:'1px solid var(--border2)',height:46}}>
            <div style={{position:'relative',height:22}}>
              {meses.map(m=><div key={'m'+m.getTime()} style={{position:'absolute',left:xDe(m),top:4,fontSize:11,fontWeight:800,color:'var(--text)',whiteSpace:'nowrap',paddingLeft:4,borderLeft:'1px solid var(--border2)'}}>{m.toLocaleDateString('es-CO',{month:'long',year:'numeric'})}</div>)}
            </div>
            <LineaHoy etiqueta/>
            <div style={{position:'relative',height:24}}>
              {semanas.map(w=><div key={'w'+w.getTime()} style={{position:'absolute',left:xDe(w),top:4,fontSize:10,color:'var(--text3)',whiteSpace:'nowrap',paddingLeft:3,borderLeft:'1px solid var(--border)'}}>{escala==='semanas'?w.toLocaleDateString('es-CO',{day:'numeric',month:'short'}):w.getDate()}</div>)}
            </div>
          </div>

          {filas.map(({p,subs,ini,fin,pct,personas})=>{
            const abierto = !cerrados[p.id]
            const est = ESTADO_PROY[p.estado]||ESTADO_PROY['Pendiente']
            const filasProyecto = [
              <Fragment key={'p'+p.id}>
                <div onClick={()=>setCerrados(c=>({...c,[p.id]:!c[p.id]}))} style={{position:'sticky',left:0,zIndex:2,background:'#f8fafc',borderRight:'1px solid var(--border2)',borderTop:'1px solid var(--border2)',padding:'0 12px',height:ALTO,display:'flex',alignItems:'center',gap:8,cursor:'pointer'}}>
                  <span style={{fontSize:10,color:'var(--text3)',width:10}}>{subs.length?(abierto?'▾':'▸'):''}</span>
                  <span style={{fontWeight:800,fontSize:12.5,color:'var(--text)',overflow:'hidden',textOverflow:'ellipsis',whiteSpace:'nowrap',flex:1}}>{p.nombre}</span>
                  <span style={{display:'flex',gap:2}}>{personas.slice(0,4).map(n=><span key={n} title={n} style={{width:16,height:16,borderRadius:'50%',background:colorPersona(n).c,color:'#fff',fontSize:9,fontWeight:800,display:'grid',placeItems:'center'}}>{n.charAt(0)}</span>)}</span>
                </div>
                <div style={{position:'relative',height:ALTO,background:'#f8fafc',borderTop:'1px solid var(--border2)'}}>
                  <LineaHoy/>
                  <div title={`${p.nombre} · ${pct}% · ${ini.toLocaleDateString('es-CO')} → ${fin.toLocaleDateString('es-CO')}`} style={{position:'absolute',zIndex:2,top:9,left:xDe(ini),width:anchoDe({ini,fin}),height:ALTO-18,borderRadius:8,background:'#e2e8f0',overflow:'hidden',border:'1px solid '+est.color}}>
                    <div style={{width:pct+'%',height:'100%',background:est.color,opacity:.55}}/>
                    <span style={{position:'absolute',left:6,top:1,fontSize:10,fontWeight:800,color:'#0f172a'}}>{pct}%</span>
                  </div>
                </div>
              </Fragment>
            ]
            if(abierto) subs.forEach(s=>filasProyecto.push(
              <Fragment key={'s'+p.id+'_'+s.id}>
                <div style={{position:'sticky',left:0,zIndex:2,background:'#fff',borderRight:'1px solid var(--border2)',borderTop:'1px solid var(--border)',padding:'0 12px 0 30px',height:ALTO,display:'flex',alignItems:'center',gap:6}}>
                  <span style={{width:7,height:7,borderRadius:'50%',background:colorPersona(s.responsable).c,flexShrink:0}}/>
                  <span style={{fontSize:12,color:'var(--text)',overflow:'hidden',textOverflow:'ellipsis',whiteSpace:'nowrap',flex:1,textDecoration:s.estado==='Finalizada'?'line-through':'none',fontWeight:normalizarNombreResponsable(s.responsable)===yo?700:400}}>{s.nombre}</span>
                </div>
                <div style={{position:'relative',height:ALTO,borderTop:'1px solid var(--border)'}}>
                  <LineaHoy/>
                  <BarraActividad s={s} p={p}/>
                </div>
              </Fragment>
            ))
            return filasProyecto
          })}
        </div>
      </div>
      <div style={{fontSize:11,color:'var(--text3)'}}>Cada barra va de la fecha de inicio (o de creación) a la fecha de entrega. Las de borde negro son tuyas; con borde rojo, vencidas. Haz clic en un proyecto para plegar sus actividades.</div>
    </div>
  )
}

// ═══════════════════════════════════════════════════════
// PARRILLAS DE CONTENIDO (HTML subido por el equipo, visible para todos)
// Se guardan en Google Drive a través del Apps Script central.
// ═══════════════════════════════════════════════════════
const urlApiCentral = () => SHEETS_CONFIG.distribucion.url

const apiParrillas = {
  async listar() {
    const r = await fetch(`${urlApiCentral()}?accion=parrillas_listar&t=${Date.now()}`)
    const j = await r.json(); if(!j.ok) throw new Error(j.error||'No se pudo leer'); return j.parrillas||[]
  },
  async obtener(id) {
    const r = await fetch(`${urlApiCentral()}?accion=parrilla_obtener&id=${encodeURIComponent(id)}&t=${Date.now()}`)
    const j = await r.json(); if(!j.ok) throw new Error(j.error||'No se pudo abrir'); return j
  },
  async enviar(body) {
    const r = await fetch(urlApiCentral(), { method:'POST', headers:{'Content-Type':'text/plain;charset=utf-8'}, body:JSON.stringify(body) })
    const j = await r.json(); if(!j.ok) throw new Error(j.error||'No se pudo guardar'); return j
  },
}

// Claves que NO se comparten con el equipo (por ejemplo la API Key de Gemini de cada persona).
const esClavePrivada = k => /api.?key/i.test(String(k))
const CLAVE_PRIVADO_PARRILLA = 'proli_parrilla_privado'

// Prepara el HTML: su "localStorage" pasa a ser un almacén que PROLI sincroniza con Drive.
function prepararParrillaHTML(html, datos, privado) {
  const semilla = JSON.stringify({ ...(datos||{}), ...(privado||{}) }).replace(/</g,'\\u003c')
  const puente = `<script>(function(){
  var d=${semilla};
  function avisar(){var pub={},priv={};Object.keys(d).forEach(function(k){(/api.?key/i.test(k)?priv:pub)[k]=d[k]});parent.postMessage({proliParrilla:true,datos:pub,privado:priv},'*')}
  window.__PROLI_STORE__={getItem:function(k){return Object.prototype.hasOwnProperty.call(d,k)?d[k]:null},setItem:function(k,v){d[k]=String(v);avisar()},removeItem:function(k){delete d[k];avisar()},clear:function(){d={};avisar()},key:function(i){return Object.keys(d)[i]||null},get length(){return Object.keys(d).length}};
})();<\/script>`
  // Solo dentro de los <script> de la parrilla: localStorage → almacén de PROLI
  const conPuente = String(html).replace(/<script(\b[^>]*)>([\s\S]*?)<\/script>/gi, (m,attrs,code)=>`<script${attrs}>${code.replace(/\blocalStorage\b/g,'__PROLI_STORE__')}</script>`)
  if(/<head[^>]*>/i.test(conPuente)) return conPuente.replace(/<head[^>]*>/i, m=>m+puente)
  return puente + conPuente
}

function ParrillasContenido({ usuario }) {
  const persona = nombrePersonaPorUsuario(usuario)
  const puedeSubir = usuario?.rol==='colaborador' || usuario?.rol==='lider'
  const [lista, setLista] = useState([])
  const [cargandoLista, setCargandoLista] = useState(true)
  const [activa, setActiva] = useState(null)        // {id,titulo,...}
  const [contenido, setContenido] = useState(null)  // {html, datos}
  const [cargando, setCargando] = useState(false)
  const [estadoGuardado, setEstadoGuardado] = useState('')
  const [modal, setModal] = useState(null)          // {modo:'nueva'|'reemplazar'}
  const [form, setForm] = useState({ titulo:'', persona:'', html:'', archivo:'' })
  const [subiendo, setSubiendo] = useState(false)
  const [error, setError] = useState('')
  const iframeRef = useRef(null)
  const pendiente = useRef(null)
  const temporizador = useRef(null)

  const leerPrivado = () => { try { return JSON.parse(localStorage.getItem(CLAVE_PRIVADO_PARRILLA)||'{}') } catch { return {} } }

  const cargarLista = async (seleccionarId) => {
    setCargandoLista(true); setError('')
    try {
      const l = await apiParrillas.listar()
      setLista(l)
      const elegir = l.find(x=>x.id===seleccionarId) || l.find(x=>activa&&x.id===activa.id) || l[0] || null
      if(elegir && (!activa || elegir.id!==activa.id || seleccionarId)) abrir(elegir)
      if(!elegir) { setActiva(null); setContenido(null) }
    } catch(e) { setError('No se pudo cargar la lista de parrillas. Revisa que el Apps Script esté actualizado.') }
    finally { setCargandoLista(false) }
  }
  useEffect(()=>{ cargarLista() },[])

  const abrir = async (p) => {
    await guardarAhora()
    setActiva(p); setCargando(true); setContenido(null); setEstadoGuardado('')
    try { const r = await apiParrillas.obtener(p.id); setContenido({html:r.html, datos:r.datos||{}}) }
    catch(e) { setError('No se pudo abrir la parrilla.') }
    finally { setCargando(false) }
  }

  const guardarAhora = async () => {
    clearTimeout(temporizador.current)
    const p = pendiente.current
    if(!p) return
    pendiente.current = null
    setEstadoGuardado('Guardando…')
    try { await apiParrillas.enviar({accion:'parrilla_datos', id:p.id, datos:p.datos, autor:persona}); setEstadoGuardado('Cambios guardados ✓') }
    catch { setEstadoGuardado('No se pudo guardar. Intenta de nuevo.'); pendiente.current = p }
  }

  // Cambios hechos dentro de la parrilla → se guardan para todo el equipo
  useEffect(()=>{
    const onMsg = ev => {
      if(!iframeRef.current || ev.source!==iframeRef.current.contentWindow) return
      const m = ev.data
      if(!m || !m.proliParrilla || !activa) return
      try { localStorage.setItem(CLAVE_PRIVADO_PARRILLA, JSON.stringify({...leerPrivado(), ...(m.privado||{})})) } catch {}
      pendiente.current = { id:activa.id, datos:m.datos }
      setEstadoGuardado('Cambios sin guardar…')
      clearTimeout(temporizador.current)
      temporizador.current = setTimeout(guardarAhora, 1500)
    }
    window.addEventListener('message', onMsg)
    return ()=>window.removeEventListener('message', onMsg)
  },[activa?.id])
  useEffect(()=>()=>{ guardarAhora() },[])

  const srcDoc = useMemo(()=> contenido ? prepararParrillaHTML(contenido.html, contenido.datos, leerPrivado()) : '', [contenido])

  const elegirArchivo = e => {
    const f = e.target.files?.[0]; if(!f) return
    const lector = new FileReader()
    lector.onload = () => setForm(x=>({...x, html:String(lector.result||''), archivo:f.name, titulo:x.titulo || f.name.replace(/\.html?$/i,'').replace(/[_-]+/g,' ')}))
    lector.readAsText(f)
  }

  const subir = async () => {
    if(!form.html || !/<html|<body|<script|<div/i.test(form.html)) { alert('Selecciona un archivo .html válido.'); return }
    if(!form.titulo.trim()) { alert('Ponle un nombre a la parrilla.'); return }
    setSubiendo(true)
    try {
      const r = await apiParrillas.enviar({
        accion:'parrilla_guardar',
        id: modal?.modo==='reemplazar' ? activa?.id : undefined,
        titulo: form.titulo.trim(), persona: form.persona || persona, html: form.html, autor: persona,
      })
      setModal(null); setForm({titulo:'',persona:'',html:'',archivo:''})
      await cargarLista(r.id)
    } catch(e) { alert('No se pudo subir la parrilla: '+e.message) }
    finally { setSubiendo(false) }
  }

  const eliminar = async () => {
    if(!activa || !window.confirm(`¿Eliminar la parrilla "${activa.titulo}" para todo el equipo?`)) return
    try { await apiParrillas.enviar({accion:'parrilla_eliminar', id:activa.id, autor:persona}); setActiva(null); setContenido(null); cargarLista() }
    catch(e) { alert('No se pudo eliminar: '+e.message) }
  }

  const fmt = f => f ? new Date(f).toLocaleString('es-CO',{day:'numeric',month:'short',hour:'2-digit',minute:'2-digit'}) : ''

  return (
    <div style={{display:'flex',flexDirection:'column',gap:14}}>
      <div style={{display:'flex',justifyContent:'space-between',alignItems:'center',gap:10,flexWrap:'wrap'}}>
        <div>
          <h2 style={{fontSize:20,margin:0}}>Parrillas de contenido</h2>
          <div style={{fontSize:12,color:'var(--text3)',marginTop:4}}>Las ve todo el equipo. Lo que se edite dentro de la parrilla se guarda para todos.</div>
        </div>
        <div style={{display:'flex',gap:8,alignItems:'center',flexWrap:'wrap'}}>
          {estadoGuardado&&<span style={{fontSize:12,fontWeight:700,color:estadoGuardado.includes('✓')?'#16a25a':estadoGuardado.startsWith('No')?'#e03c3c':'var(--text3)'}}>{estadoGuardado}</span>}
          <button onClick={()=>cargarLista()} style={S.btn('var(--bg3)','var(--text2)')}>{cargandoLista?'Cargando…':'↻ Actualizar'}</button>
          {puedeSubir&&<button onClick={()=>{setForm({titulo:'',persona,html:'',archivo:''});setModal({modo:'nueva'})}} style={S.btn('var(--accent)','#fff')}><PlusCircle size={15}/> Subir parrilla (HTML)</button>}
        </div>
      </div>

      {error&&<div style={{...S.card,padding:12,color:'#b91c1c',fontSize:13}}>{error}</div>}

      {lista.length>0&&(
        <div style={{display:'flex',gap:8,flexWrap:'wrap'}}>
          {lista.map(p=>{
            const sel = activa?.id===p.id
            const c = colorPersona(p.persona)
            return (
              <button key={p.id} onClick={()=>abrir(p)} style={{border:'1px solid '+(sel?c.c:'var(--border)'),background:sel?c.bg:'var(--bg2, #fff)',borderRadius:12,padding:'9px 14px',cursor:'pointer',textAlign:'left',fontFamily:'var(--font)'}}>
                <div style={{fontSize:13,fontWeight:800,color:'var(--text)'}}>{p.titulo}</div>
                <div style={{fontSize:11,color:'var(--text3)',marginTop:2}}><span style={{color:c.c,fontWeight:700}}>{p.persona||'—'}</span> · actualizada {fmt(p.actualizado)}{p.actualizadoPor?` por ${p.actualizadoPor}`:''}</div>
              </button>
            )
          })}
        </div>
      )}

      {!cargandoLista&&lista.length===0&&!error&&(
        <div style={{...S.card,padding:44,textAlign:'center',color:'var(--text3)'}}>
          <div style={{fontSize:32,marginBottom:8}}>🗓️</div>
          <div style={{fontWeight:700,color:'var(--text)',marginBottom:4}}>Todavía no hay parrillas</div>
          <div style={{fontSize:13}}>{puedeSubir?'Sube la primera con "Subir parrilla (HTML)".':'Cuando Camilo o Brayan suban una, aparecerá aquí.'}</div>
        </div>
      )}

      {activa&&(
        <div style={{...S.card,padding:0,overflow:'hidden'}}>
          <div style={{display:'flex',justifyContent:'space-between',alignItems:'center',gap:10,padding:'10px 14px',borderBottom:'1px solid var(--border)',flexWrap:'wrap'}}>
            <div style={{fontSize:13,fontWeight:800}}>{activa.titulo} <span style={{fontWeight:500,color:'var(--text3)'}}>· {activa.persona}</span></div>
            <div style={{display:'flex',gap:6}}>
              <button onClick={guardarAhora} style={{...S.btn('var(--bg3)','var(--text2)'),fontSize:12,padding:'6px 10px'}}>💾 Guardar ahora</button>
              {puedeSubir&&<button onClick={()=>{setForm({titulo:activa.titulo,persona:activa.persona,html:'',archivo:''});setModal({modo:'reemplazar'})}} style={{...S.btn('var(--bg3)','var(--text2)'),fontSize:12,padding:'6px 10px'}}>⤴ Cambiar diseño (HTML)</button>}
              {puedeSubir&&<button onClick={eliminar} style={{...S.btn('var(--bg3)','#b91c1c'),fontSize:12,padding:'6px 10px'}}><Trash2 size={13}/></button>}
            </div>
          </div>
          {cargando||!contenido
            ? <div style={{padding:60,textAlign:'center',color:'var(--text3)'}}>Cargando parrilla…</div>
            : <iframe ref={iframeRef} title={activa.titulo} srcDoc={srcDoc}
                sandbox="allow-scripts allow-modals allow-downloads allow-popups allow-popups-to-escape-sandbox allow-forms"
                style={{width:'100%',height:'calc(100vh - 240px)',minHeight:620,border:'none',display:'block',background:'#fff'}}/>}
        </div>
      )}

      {modal&&(
        <Modal title={modal.modo==='reemplazar'?'Cambiar el diseño de la parrilla':'Subir parrilla de contenido'} onClose={()=>!subiendo&&setModal(null)}>
          <div style={{display:'flex',flexDirection:'column',gap:14}}>
            <Field label="Archivo HTML *">
              <input type="file" accept=".html,.htm,text/html" onChange={elegirArchivo}/>
            </Field>
            {form.archivo&&<div style={{fontSize:12,color:'#16a25a',fontWeight:700}}>✓ {form.archivo} ({Math.round(form.html.length/1024)} KB)</div>}
            <Field label="Nombre de la parrilla *"><input value={form.titulo} onChange={e=>setForm({...form,titulo:e.target.value})} placeholder="Ej. Parrilla Gulf 2027"/></Field>
            <Field label="Responsable">
              <select value={form.persona} onChange={e=>setForm({...form,persona:e.target.value})}>
                {RESPONSABLES.map(r=><option key={r}>{r}</option>)}
              </select>
            </Field>
            {modal.modo==='reemplazar'&&<div style={{fontSize:12,color:'var(--text3)'}}>Se cambia el diseño (HTML). Las piezas e ideas que ya están guardadas se conservan.</div>}
            <div style={{display:'flex',justifyContent:'flex-end',gap:8}}>
              <button onClick={()=>setModal(null)} disabled={subiendo} style={S.btn('var(--bg3)','var(--text2)')}>Cancelar</button>
              <button onClick={subir} disabled={subiendo} style={S.btn('var(--accent)','#fff')}>{subiendo?'Subiendo…':'Subir'}</button>
            </div>
          </div>
        </Modal>
      )}
    </div>
  )
}

// ═══════════════════════════════════════════════════════
// RESUMEN DEL MES (PDF) — inversión, ventas, presupuesto y actividades
// Pensado para enviar al equipo comercial o pasárselo a Claude.
// ═══════════════════════════════════════════════════════
const UNIDADES_RESUMEN = [
  {id:'industria', nombre:'Industria'},
  {id:'distribucion', nombre:'Distribución'},
  {id:'zonas', nombre:'Zonas Directas'},
  {id:'mercadeoGeneral', nombre:'Mercadeo General'},
]
const escHTML = v => String(v??'').replace(/[&<>"]/g, c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]))

function agruparSuma(lista, clave, valor) {
  const m = new Map()
  lista.forEach(x=>{ const k = (typeof clave==='function'?clave(x):x[clave]) || 'Sin dato'; m.set(k,(m.get(k)||0)+valor(x)) })
  return [...m.entries()].sort((a,b)=>b[1]-a[1])
}

function calcularResumenMes({ unidades, central, mes, anio, persona }) {
  const delMes = x => normMes(x.mes)===normMes(mes) && Number(x.anio)===Number(anio)
  const inversiones = unidades.flatMap(u=>(u.inversiones||[]).filter(delMes).map(x=>({...x,__unidad:u._unidad})))
  const ventas = unidades.flatMap(u=>(u.ventas||[]).filter(delMes).map(x=>({...x,__unidad:u._unidad})))
  const presupuesto = unidades.reduce((a,u)=>a+(u.presupuestos||[]).filter(delMes).reduce((b,p)=>b+parseN(p.monto),0),0)
  const gastos = unidades.flatMap(u=>(u.gastosPresupuesto||[]).filter(delMes).map(x=>({...x,__unidad:u._unidad})))

  const iMes = MESES.findIndex(m=>normMes(m)===normMes(mes))
  const finEnMes = x => { const d = parseFechaFlexible(x.fechaFinalizacion); return d && d.getMonth()===iMes && d.getFullYear()===Number(anio) }
  const hecha = t => ['Finalizada','Listo'].includes(t?.estado)
  const esDe = x => !persona || normalizarNombreResponsable(x.responsable)===normalizarNombreResponsable(persona)
  const actividades = [
    ...(central.tareasAsignadas||[]).filter(t=>hecha(t)&&finEnMes(t)&&esDe(t)).map(t=>({tipo:'Tarea asignada',nombre:recuperarNombre(t.nombre),responsable:t.responsable,fecha:t.fechaFinalizacion})),
    ...(central.misTareas||[]).filter(t=>hecha(t)&&finEnMes(t)&&esDe(t)).map(t=>({tipo:'Tarea personal',nombre:recuperarNombre(t.nombre),responsable:t.responsable,fecha:t.fechaFinalizacion})),
    ...subtareasDeData(central).filter(t=>hecha(t)&&finEnMes(t)&&esDe(t)).map(t=>({tipo:'Actividad de proyecto',nombre:t.nombre,proyecto:t.proyecto,responsable:t.responsable,fecha:t.fechaFinalizacion})),
    ...(central.proyectos||[]).filter(p=>p.estado==='Finalizada'&&finEnMes(p)&&esDe(p)).map(p=>({tipo:'Proyecto cerrado',nombre:recuperarNombre(p.nombre),responsable:p.responsable,fecha:p.fechaFinalizacion})),
  ]
  const vistos = new Set()
  const actividadesUnicas = actividades.filter(a=>{ const k=a.tipo+'|'+a.nombre+'|'+a.responsable; if(vistos.has(k)) return false; vistos.add(k); return true })

  const totalInv = inversiones.reduce((a,x)=>a+parseN(x.inversion),0)
  const totalGastos = gastos.reduce((a,x)=>a+parseN(x.valorFactura),0)
  const totalVenta = ventas.reduce((a,x)=>a+parseN(x.ventaNeta),0)
  const totalGal = ventas.reduce((a,x)=>a+parseN(x.galones),0)
  return {
    mes, anio, inversiones, ventas, gastos, presupuesto, actividades:actividadesUnicas,
    totalInv, totalGastos, totalVenta, totalGal,
    invPorUnidad: agruparSuma(inversiones,'__unidad',x=>parseN(x.inversion)),
    invPorCliente: agruparSuma(inversiones,'distribuidor',x=>parseN(x.inversion)),
    invPorTipo: agruparSuma(inversiones,x=>x.tipoPlan||x.concepto,x=>parseN(x.inversion)),
    ventaPorCliente: agruparSuma(ventas,'distribuidor',x=>parseN(x.ventaNeta)),
    actPorPersona: agruparSuma(actividadesUnicas,'responsable',()=>1),
    actPorTipo: agruparSuma(actividadesUnicas,'tipo',()=>1),
  }
}

function htmlResumenMes(r, titulo) {
  const pct = (a,b) => b>0 ? Math.round(a/b*100)+'%' : '—'
  const kpi = (t,v,sub) => `<div class="kpi"><div class="kt">${t}</div><div class="kv">${v}</div>${sub?`<div class="ks">${sub}</div>`:''}</div>`
  const tabla = (cab, filas, vacio) => filas.length
    ? `<table><thead><tr>${cab.map(c=>`<th>${c}</th>`).join('')}</tr></thead><tbody>${filas.map(f=>`<tr>${f.map((c,i)=>`<td${i>0&&typeof c==='string'&&/^\$|^\d/.test(c)?' class="n"':''}>${c}</td>`).join('')}</tr>`).join('')}</tbody></table>`
    : `<div class="vacio">${vacio}</div>`
  const barras = (lista, fmt) => { const max = Math.max(1,...lista.map(x=>x[1])); return lista.slice(0,8).map(([k,v])=>`<div class="bar"><span class="bl">${escHTML(k)}</span><span class="bt"><span style="width:${Math.max(2,v/max*100)}%"></span></span><span class="bv">${fmt(v)}</span></div>`).join('') || '<div class="vacio">Sin datos</div>' }
  const roi = r.totalInv>0 && r.totalVenta>0 ? (r.totalVenta/r.totalInv).toFixed(1)+'x' : '—'
  return `<!DOCTYPE html><html lang="es"><head><meta charset="utf-8"><title>${escHTML(titulo)}</title>
<style>
*{box-sizing:border-box}body{font-family:Segoe UI,Arial,sans-serif;color:#10234f;margin:0;background:#fff;font-size:12px}
.pag{max-width:900px;margin:0 auto;padding:28px 32px}
.top{display:flex;justify-content:space-between;align-items:flex-end;border-bottom:4px solid #f37021;padding-bottom:12px;margin-bottom:18px}
h1{font-size:22px;margin:0}.sub{color:#64748b;font-size:12px;margin-top:4px}.marca{font-weight:800;color:#2457d6;font-size:13px;text-align:right}
.kpis{display:grid;grid-template-columns:repeat(4,1fr);gap:10px;margin-bottom:18px}
.kpi{border:1px solid #e2e8f0;border-radius:10px;padding:12px;border-top:4px solid #2457d6}.kpi:nth-child(2){border-top-color:#f37021}.kpi:nth-child(3){border-top-color:#0d9488}.kpi:nth-child(4){border-top-color:#10234f}
.kt{font-size:10px;text-transform:uppercase;color:#64748b;font-weight:700;letter-spacing:.04em}.kv{font-size:19px;font-weight:800;margin-top:4px}.ks{font-size:10.5px;color:#64748b;margin-top:2px}
h2{font-size:14px;margin:20px 0 8px;padding-left:8px;border-left:4px solid #f37021}
.dos{display:grid;grid-template-columns:1fr 1fr;gap:18px}
table{width:100%;border-collapse:collapse;font-size:11px}th{background:#10234f;color:#fff;text-align:left;padding:6px 8px;font-weight:600}td{padding:5px 8px;border-bottom:1px solid #eef2f7}td.n{text-align:right;white-space:nowrap}tr:nth-child(even) td{background:#f8fafc}
.bar{display:grid;grid-template-columns:150px 1fr 110px;gap:8px;align-items:center;margin:5px 0}.bl{overflow:hidden;text-overflow:ellipsis;white-space:nowrap}.bt{background:#eef2f7;border-radius:4px;height:10px;display:block}.bt span{display:block;height:100%;background:#2457d6;border-radius:4px}.bv{text-align:right;font-weight:700}
.vacio{color:#94a3b8;font-style:italic;padding:8px 0}
.nota{margin-top:22px;font-size:10px;color:#94a3b8;border-top:1px solid #e2e8f0;padding-top:8px}
@media print{.pag{padding:0}@page{margin:14mm}h2{break-after:avoid}table,.bar{break-inside:avoid}}
</style></head><body><div class="pag">
<div class="top"><div><h1>${escHTML(titulo)}</h1><div class="sub">Resumen de ${escHTML(r.mes)} ${escHTML(r.anio)} · generado el ${new Date().toLocaleDateString('es-CO',{day:'numeric',month:'long',year:'numeric'})}</div></div><div class="marca">PROLI · Marketing<br><span style="color:#f37021">Gulf Colombia</span></div></div>
<div class="kpis">
${kpi('Inversión del mes',cop(r.totalInv),`${r.inversiones.length} registros`)}
${kpi('Gasto de presupuesto',cop(r.totalGastos),r.presupuesto?`${pct(r.totalGastos,r.presupuesto)} de ${cop(r.presupuesto)}`:'Sin presupuesto cargado')}
${kpi('Venta neta',cop(r.totalVenta),`${num(r.totalGal)} galones · venta/inversión ${roi}`)}
${kpi('Actividades realizadas',num(r.actividades.length),r.actPorTipo.map(([k,v])=>`${v} ${k.toLowerCase()}`).join(' · ')||'—')}
</div>
<div class="dos">
<div><h2>Inversión por unidad</h2>${barras(r.invPorUnidad,cop)}</div>
<div><h2>Inversión por tipo de plan</h2>${barras(r.invPorTipo,cop)}</div>
</div>
<h2>Inversión por cliente / distribuidor</h2>
${tabla(['Cliente','Inversión','% del total'], r.invPorCliente.map(([k,v])=>[escHTML(k),cop(v),pct(v,r.totalInv)]), 'No hay inversiones registradas en este mes.')}
<h2>Detalle de inversiones</h2>
${tabla(['Unidad','Cliente','Tipo de plan','Concepto','Inversión'], r.inversiones.map(x=>[escHTML(x.__unidad),escHTML(x.distribuidor),escHTML(x.tipoPlan),escHTML(x.concepto),cop(parseN(x.inversion))]), 'Sin detalle.')}
<h2>Ventas por cliente</h2>
${tabla(['Cliente','Galones','Venta neta'], agruparSuma(r.ventas,'distribuidor',x=>parseN(x.ventaNeta)).map(([k,v])=>[escHTML(k),num(r.ventas.filter(x=>(x.distribuidor||'Sin dato')===k).reduce((a,x)=>a+parseN(x.galones),0)),cop(v)]), 'No hay ventas registradas en este mes.')}
<h2>Actividades realizadas por persona</h2>
${barras(r.actPorPersona,v=>v+' act.')}
<h2>Lista de actividades realizadas</h2>
${tabla(['Actividad','Tipo','Responsable','Finalizada'], r.actividades.map(a=>[escHTML(a.nombre)+(a.proyecto?`<div style="color:#64748b;font-size:10px">${escHTML(a.proyecto)}</div>`:''),escHTML(a.tipo),escHTML(a.responsable),escHTML(String(a.fecha||'').split(',')[0])]), 'No hay actividades finalizadas en este mes.')}
<div class="nota">Datos tomados de PROLI Marketing 360 (Google Sheets) al momento de generar este resumen.</div>
</div></body></html>`
}

function textoResumenMes(r, titulo) {
  const l = []
  l.push(`${titulo} — ${r.mes} ${r.anio}`)
  l.push(`Inversión total: ${cop(r.totalInv)} (${r.inversiones.length} registros)`)
  l.push(`Gasto de presupuesto: ${cop(r.totalGastos)}${r.presupuesto?` de ${cop(r.presupuesto)} presupuestados`:''}`)
  l.push(`Venta neta: ${cop(r.totalVenta)} · ${num(r.totalGal)} galones`)
  l.push(`Actividades realizadas: ${r.actividades.length}`)
  l.push('', 'Inversión por unidad:', ...r.invPorUnidad.map(([k,v])=>`- ${k}: ${cop(v)}`))
  l.push('', 'Inversión por cliente:', ...r.invPorCliente.map(([k,v])=>`- ${k}: ${cop(v)}`))
  l.push('', 'Inversión por tipo de plan:', ...r.invPorTipo.map(([k,v])=>`- ${k}: ${cop(v)}`))
  l.push('', 'Actividades por persona:', ...r.actPorPersona.map(([k,v])=>`- ${k}: ${v}`))
  l.push('', 'Actividades realizadas:', ...r.actividades.map(a=>`- ${a.nombre}${a.proyecto?` (${a.proyecto})`:''} · ${a.responsable||''} · ${a.tipo}`))
  return l.join('\n')
}

function ResumenMensual({ usuario }) {
  const verTodo = usuario?.rol==='lider' || usuario?.rol==='mercadeo'
  const hoy = new Date()
  const [mes, setMes] = useState(MESES[hoy.getMonth()])
  const [anio, setAnio] = useState(hoy.getFullYear())
  const [datos, setDatos] = useState(null)
  const [cargando, setCargando] = useState(true)
  const [copiado, setCopiado] = useState(false)

  const cargar = async () => {
    setCargando(true)
    const unidades = verTodo ? UNIDADES_RESUMEN : UNIDADES_RESUMEN.filter(u=>u.id===usuario?.id)
    const [central, ...res] = await Promise.all([
      cargarDesdeSheets('distribucion').catch(()=>null),
      ...unidades.map(u=>cargarDesdeSheets(u.id).catch(()=>null)),
    ])
    setDatos({ central: central||{}, unidades: res.map((d,i)=>({...(d||{}),_unidad:unidades[i].nombre})) })
    setCargando(false)
  }
  useEffect(()=>{ cargar() },[])

  const titulo = verTodo ? 'Resumen del mes · Equipo de Marketing' : `Resumen del mes · ${usuario?.nombre||''}`
  const r = datos ? calcularResumenMes({ ...datos, mes, anio, persona: verTodo ? '' : nombrePersonaPorUsuario(usuario) }) : null
  const html = r ? htmlResumenMes(r, titulo) : ''

  const descargarPDF = () => {
    const w = window.open('', '_blank')
    if(!w) { alert('Permite las ventanas emergentes para descargar el PDF.'); return }
    w.document.open()
    w.document.write(html.replace('</body>','<script>setTimeout(function(){window.print()},400)<\/script></body>'))
    w.document.close()
  }
  const copiarTexto = async () => {
    try { await navigator.clipboard.writeText(textoResumenMes(r, titulo)); setCopiado(true); setTimeout(()=>setCopiado(false),2500) }
    catch { alert('No se pudo copiar. Usa el PDF.') }
  }

  return (
    <div style={{display:'flex',flexDirection:'column',gap:14}}>
      <div>
        <h2 style={{fontSize:20,margin:0}}>Resumen del mes</h2>
        <div style={{fontSize:12,color:'var(--text3)',marginTop:4}}>Inversión, presupuesto, ventas y actividades del mes. Descárgalo en PDF para enviarlo al equipo comercial.</div>
      </div>
      <div style={{...S.card,display:'flex',gap:10,alignItems:'center',flexWrap:'wrap',padding:14}}>
        <select value={mes} onChange={e=>setMes(e.target.value)} style={{width:'auto'}}>{MESES.map(m=><option key={m}>{m}</option>)}</select>
        <select value={anio} onChange={e=>setAnio(Number(e.target.value))} style={{width:'auto'}}>{[hoy.getFullYear()-1,hoy.getFullYear(),hoy.getFullYear()+1].map(a=><option key={a} value={a}>{a}</option>)}</select>
        <button onClick={cargar} style={S.btn('var(--bg3)','var(--text2)')}>{cargando?'Cargando…':'↻ Actualizar datos'}</button>
        <div style={{marginLeft:'auto',display:'flex',gap:8,flexWrap:'wrap'}}>
          <button disabled={!r} onClick={copiarTexto} style={S.btn('var(--bg3)','var(--text2)')}>{copiado?'✓ Copiado':'📋 Copiar en texto'}</button>
          <button disabled={!r} onClick={descargarPDF} style={S.btn('#f37021','#fff')}><Download size={15}/> Descargar PDF</button>
        </div>
      </div>
      {r&&(
        <div style={{display:'grid',gridTemplateColumns:'repeat(auto-fit,minmax(180px,1fr))',gap:10}}>
          {[['Inversión',cop(r.totalInv),'#2457d6'],['Gasto presupuesto',cop(r.totalGastos),'#f37021'],['Venta neta',cop(r.totalVenta),'#0d9488'],['Actividades realizadas',num(r.actividades.length),'#10234f']].map(([t,v,c])=>(
            <div key={t} style={{...S.card,padding:14,borderTop:'4px solid '+c}}>
              <div style={{fontSize:11,color:'var(--text3)',fontWeight:700,textTransform:'uppercase'}}>{t}</div>
              <div style={{fontSize:22,fontWeight:800,marginTop:4}}>{v}</div>
            </div>
          ))}
        </div>
      )}
      <div style={{...S.card,padding:0,overflow:'hidden'}}>
        {cargando&&!r
          ? <div style={{padding:50,textAlign:'center',color:'var(--text3)'}}>Cargando información del mes…</div>
          : <iframe title="Vista previa del resumen" srcDoc={html} style={{width:'100%',height:'calc(100vh - 330px)',minHeight:560,border:'none',display:'block'}}/>}
      </div>
    </div>
  )
}

// ═══════════════════════════════════════════════════════
// SCRUM DE PROYECTOS: sprints de 2 semanas y tablero por estado
// ═══════════════════════════════════════════════════════
const SPRINT_DIAS = 14
function primerLunesDelAnio(anio) { const d = new Date(anio,0,1); while(d.getDay()!==1) d.setDate(d.getDate()+1); return d }
function sprintDeFecha(fecha) {
  const f = new Date(fecha); f.setHours(0,0,0,0)
  let anio = f.getFullYear()
  let base = primerLunesDelAnio(anio)
  if(f < base) { anio -= 1; base = primerLunesDelAnio(anio) }
  const n = Math.floor((f-base)/86400000/SPRINT_DIAS)
  const ini = new Date(base); ini.setDate(ini.getDate()+n*SPRINT_DIAS)
  const fin = new Date(ini); fin.setDate(fin.getDate()+SPRINT_DIAS-1)
  return { anio, numero:n+1, ini, fin, clave:`${anio}-${n+1}` }
}
const moverSprint = (sp, k) => { const d = new Date(sp.ini); d.setDate(d.getDate()+k*SPRINT_DIAS); return sprintDeFecha(d) }
const isoDia = d => `${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}-${String(d.getDate()).padStart(2,'0')}`

const COLUMNAS_SCRUM = [
  { estado:'Pendiente',   titulo:'Por hacer',   emoji:'📋', color:'#b45309', bg:'#fffbeb' },
  { estado:'En proceso',  titulo:'En proceso',  emoji:'⚙️', color:'#2457d6', bg:'#eff6ff' },
  { estado:'En revisión', titulo:'En revisión', emoji:'👀', color:'#7c3aed', bg:'#f5f3ff' },
  { estado:'Finalizada',  titulo:'Hecho',       emoji:'✅', color:'#16a25a', bg:'#f0fdf4' },
]

function ScrumProyectos({ proyectos, editables, personaActual, esLider, onEstado, onCambiar }) {
  const hoy = new Date(); hoy.setHours(0,0,0,0)
  const [sprint, setSprint] = useState(()=>sprintDeFecha(hoy))
  const [filtroProyecto, setFiltroProyecto] = useState('')
  const [filtroPersona, setFiltroPersona] = useState('')
  const [arrastrando, setArrastrando] = useState(null)
  const [sobre, setSobre] = useState(null)
  const [verBacklog, setVerBacklog] = useState(true)
  const yo = normalizarNombreResponsable(personaActual)
  const actual = sprintDeFecha(hoy)
  const esActual = sprint.clave===actual.clave

  const todas = proyectos.filter(p=>!filtroProyecto || p.id===filtroProyecto).flatMap(p=>(p.subtareas||[]).map(s=>({...s,__pid:p.id,__proy:p.nombre})))
    .filter(s=>s.estado!=='Cancelada')
    .filter(s=>!filtroPersona || normalizarNombreResponsable(s.responsable)===normalizarNombreResponsable(filtroPersona))
  const fechaDe = s => { const f = parseFechaFlexible(s.fechaEntrega); if(!f) return null; f.setHours(0,0,0,0); return f }
  const hecha = s => s.estado==='Finalizada' || s.estado==='Listo'
  const estadoCol = s => hecha(s) ? 'Finalizada' : (COLUMNAS_SCRUM.some(c=>c.estado===s.estado) ? s.estado : 'Pendiente')

  // En el sprint: las que vencen dentro de él. En el sprint actual también entran las atrasadas sin terminar.
  const enSprint = todas.filter(s=>{
    const f = fechaDe(s)
    if(!f) return false
    if(f>=sprint.ini && f<=sprint.fin) {
      if(hecha(s)) { const ff = parseFechaFlexible(s.fechaFinalizacion); return !ff || ff >= new Date(sprint.ini.getTime()-SPRINT_DIAS*86400000) }
      return true
    }
    return esActual && f<sprint.ini && !hecha(s)
  })
  const backlog = todas.filter(s=>!hecha(s) && (!fechaDe(s) || fechaDe(s)>sprint.fin))
    .sort((a,b)=>(fechaDe(a)||new Date(9e15))-(fechaDe(b)||new Date(9e15)))

  const total = enSprint.length
  const listas = enSprint.filter(hecha).length
  const pct = total ? Math.round(listas/total*100) : 0
  const diasRestantes = Math.max(0, Math.round((sprint.fin-hoy)/86400000)+1)
  const diasTotales = SPRINT_DIAS
  const pctTiempo = esActual ? Math.round((diasTotales-diasRestantes)/diasTotales*100) : (sprint.fin<hoy?100:0)
  const ritmo = !esActual ? null : pct >= pctTiempo ? {t:'Vamos al día 👍',c:'#16a25a'} : pct >= pctTiempo-20 ? {t:'Un poco atrasados',c:'#d97706'} : {t:'Hay que acelerar',c:'#dc2626'}
  const fmt = d => d.toLocaleDateString('es-CO',{day:'numeric',month:'short'})
  const puedeMover = s => editables.has(s.__pid)

  const soltar = col => {
    const s = arrastrando; setArrastrando(null); setSobre(null)
    if(!s || estadoCol(s)===col) return
    onEstado(s.__pid, s.id, col)
  }

  const Tarjeta = ({ s }) => {
    const f = fechaDe(s)
    const atrasada = !hecha(s) && f && f<hoy
    const arrastrada = esActual && f && f<sprint.ini && !hecha(s)
    const c = colorPersona(s.responsable)
    const mia = normalizarNombreResponsable(s.responsable)===yo
    const movible = puedeMover(s)
    const i = COLUMNAS_SCRUM.findIndex(x=>x.estado===estadoCol(s))
    return (
      <div draggable={movible} onDragStart={()=>setArrastrando(s)} onDragEnd={()=>{setArrastrando(null);setSobre(null)}}
        style={{background:'#fff',borderRadius:10,padding:'9px 10px',border:'1px solid var(--border)',borderLeft:`4px solid ${c.c}`,boxShadow:'0 1px 3px rgba(15,23,42,.06)',
          cursor:movible?'grab':'default',opacity:arrastrando&&arrastrando.id===s.id?.4:1,outline:mia?'1.5px solid #10234f22':'none'}}>
        <div style={{fontSize:12.5,fontWeight:700,color:hecha(s)?'#64748b':'var(--text)',textDecoration:hecha(s)?'line-through':'none',lineHeight:1.3}}>{s.nombre}</div>
        <div style={{fontSize:10.5,color:'var(--text3)',marginTop:3,overflow:'hidden',textOverflow:'ellipsis',whiteSpace:'nowrap'}}>🗂️ {s.__proy}</div>
        <div style={{display:'flex',alignItems:'center',gap:6,marginTop:7}}>
          <span title={s.responsable} style={{width:20,height:20,borderRadius:'50%',background:c.c,color:'#fff',fontSize:10,fontWeight:800,display:'grid',placeItems:'center'}}>{(s.responsable||'?').charAt(0)}</span>
          <span style={{fontSize:11,color:'var(--text2)',fontWeight:600}}>{s.responsable||'Sin responsable'}</span>
          {f&&<span style={{marginLeft:'auto',fontSize:10.5,fontWeight:700,color:atrasada?'#dc2626':'var(--text3)'}}>{atrasada?'⏰ ':''}{fmt(f)}</span>}
        </div>
        {arrastrada&&<div style={{fontSize:10,fontWeight:700,color:'#b45309',background:'#fef3c7',borderRadius:6,padding:'2px 6px',marginTop:6,display:'inline-block'}}>Viene de un sprint anterior</div>}
        {movible&&(
          <div style={{display:'flex',gap:4,marginTop:7}}>
            {i>0&&<button onClick={()=>onEstado(s.__pid,s.id,COLUMNAS_SCRUM[i-1].estado)} style={{flex:1,border:'1px solid var(--border)',background:'var(--bg3)',borderRadius:6,fontSize:10.5,cursor:'pointer',padding:'3px 0',fontFamily:'var(--font)',color:'var(--text2)'}}>← {COLUMNAS_SCRUM[i-1].titulo}</button>}
            {i<COLUMNAS_SCRUM.length-1&&<button onClick={()=>onEstado(s.__pid,s.id,COLUMNAS_SCRUM[i+1].estado)} style={{flex:1,border:'none',background:COLUMNAS_SCRUM[i+1].color,color:'#fff',borderRadius:6,fontSize:10.5,fontWeight:700,cursor:'pointer',padding:'3px 0',fontFamily:'var(--font)'}}>{COLUMNAS_SCRUM[i+1].titulo} →</button>}
          </div>
        )}
      </div>
    )
  }

  const btnNav = {border:'1px solid var(--border)',background:'#fff',borderRadius:8,cursor:'pointer',padding:'6px 11px',fontSize:13,fontWeight:700,color:'var(--text2)',fontFamily:'var(--font)'}

  return (
    <div style={{display:'flex',flexDirection:'column',gap:14}}>
      {/* Encabezado del sprint */}
      <div style={{...S.card,padding:16,display:'flex',flexDirection:'column',gap:12,background:'linear-gradient(120deg,#10234f 0%,#1e3a8a 100%)',color:'#fff',border:'none'}}>
        <div style={{display:'flex',alignItems:'center',gap:8,flexWrap:'wrap'}}>
          <button onClick={()=>setSprint(sp=>moverSprint(sp,-1))} style={btnNav}>‹</button>
          <button onClick={()=>setSprint(actual)} style={{...btnNav,fontSize:12}}>Sprint actual</button>
          <button onClick={()=>setSprint(sp=>moverSprint(sp,1))} style={btnNav}>›</button>
          <div style={{marginLeft:8}}>
            <div style={{fontSize:20,fontWeight:800}}>🏃 Sprint {sprint.numero} · {sprint.anio} {esActual&&<span style={{fontSize:11,background:'#f37021',borderRadius:999,padding:'2px 9px',marginLeft:6,verticalAlign:'middle'}}>EN CURSO</span>}</div>
            <div style={{fontSize:12,opacity:.8,marginTop:2}}>{fmt(sprint.ini)} – {fmt(sprint.fin)} · 2 semanas{esActual?` · quedan ${diasRestantes} ${diasRestantes===1?'día':'días'}`:''}</div>
          </div>
          <div style={{marginLeft:'auto',display:'flex',gap:18,alignItems:'center'}}>
            {[['Actividades',total],['Hechas',listas],['Pendientes',total-listas]].map(([l,n])=>(
              <div key={l} style={{textAlign:'center'}}><div style={{fontSize:22,fontWeight:800}}>{n}</div><div style={{fontSize:10.5,opacity:.75,textTransform:'uppercase',fontWeight:700}}>{l}</div></div>
            ))}
          </div>
        </div>
        <div>
          <div style={{display:'flex',justifyContent:'space-between',fontSize:11.5,marginBottom:5,opacity:.9}}>
            <span>Avance del sprint: <strong>{pct}%</strong>{esActual?` · tiempo transcurrido ${pctTiempo}%`:''}</span>
            {ritmo&&total>0&&<span style={{fontWeight:800,color:'#fff',background:ritmo.c,borderRadius:999,padding:'1px 10px'}}>{ritmo.t}</span>}
          </div>
          <div style={{position:'relative',height:10,background:'rgba(255,255,255,.18)',borderRadius:999,overflow:'hidden'}}>
            <div style={{width:pct+'%',height:'100%',background:'#f37021',borderRadius:999}}/>
            {esActual&&<div style={{position:'absolute',top:0,bottom:0,left:pctTiempo+'%',width:2,background:'#fff'}}/>}
          </div>
        </div>
      </div>

      {/* Filtros */}
      <div style={{display:'flex',gap:8,alignItems:'center',flexWrap:'wrap'}}>
        <select value={filtroProyecto} onChange={e=>setFiltroProyecto(e.target.value)} style={{width:'auto',fontSize:12.5}}>
          <option value="">Todos los proyectos</option>
          {proyectos.filter(p=>p.estado!=='Finalizada').map(p=><option key={p.id} value={p.id}>{p.nombre}</option>)}
        </select>
        <div style={{display:'flex',gap:6,flexWrap:'wrap'}}>
          {['',...RESPONSABLES].map(r=>{
            const sel = filtroPersona===r
            const c = r?colorPersona(r):{c:'#10234f',bg:'#e2e8f0'}
            return <button key={r||'todos'} onClick={()=>setFiltroPersona(r)} style={{border:`1.5px solid ${sel?c.c:'var(--border)'}`,background:sel?c.bg:'#fff',color:sel?c.c:'var(--text2)',borderRadius:999,padding:'5px 12px',fontSize:12,fontWeight:700,cursor:'pointer',fontFamily:'var(--font)'}}>{r||'Todo el equipo'}</button>
          })}
        </div>
        <span style={{marginLeft:'auto',fontSize:11,color:'var(--text3)'}}>Arrastra las tarjetas o usa los botones para moverlas</span>
      </div>

      {/* Tablero */}
      <div style={{overflowX:'auto'}}>
        <div style={{display:'grid',gridTemplateColumns:'repeat(4,minmax(220px,1fr))',gap:10,minWidth:920}}>
          {COLUMNAS_SCRUM.map(col=>{
            const items = enSprint.filter(s=>estadoCol(s)===col.estado).sort((a,b)=>(fechaDe(a)||0)-(fechaDe(b)||0))
            const activa = sobre===col.estado && arrastrando
            return (
              <div key={col.estado} onDragOver={e=>{e.preventDefault();setSobre(col.estado)}} onDragLeave={()=>setSobre(null)} onDrop={e=>{e.preventDefault();soltar(col.estado)}}
                style={{background:activa?`color-mix(in srgb, ${col.color} 14%, white)`:col.bg,borderRadius:14,padding:10,minHeight:360,border:activa?`2px dashed ${col.color}`:'2px solid transparent',transition:'background .15s'}}>
                <div style={{display:'flex',alignItems:'center',gap:7,marginBottom:10,padding:'2px 4px'}}>
                  <span>{col.emoji}</span>
                  <span style={{fontSize:13,fontWeight:800,color:col.color}}>{col.titulo}</span>
                  <span style={{fontSize:11,fontWeight:800,color:'#fff',background:col.color,borderRadius:999,padding:'1px 8px',marginLeft:'auto'}}>{items.length}</span>
                </div>
                <div style={{display:'flex',flexDirection:'column',gap:8}}>
                  {items.map(s=><Tarjeta key={s.__pid+'_'+s.id} s={s}/>)}
                  {!items.length&&<div style={{fontSize:11.5,color:'#94a3b8',textAlign:'center',padding:'24px 6px',border:'1.5px dashed #cbd5e1',borderRadius:10}}>{arrastrando?'Suelta aquí':'Sin actividades'}</div>}
                </div>
              </div>
            )
          })}
        </div>
      </div>

      {/* Backlog */}
      <div style={{...S.card,padding:'12px 14px'}}>
        <div onClick={()=>setVerBacklog(v=>!v)} style={{display:'flex',alignItems:'center',gap:8,cursor:'pointer'}}>
          <span>📦</span><span style={{fontSize:14,fontWeight:800}}>Backlog</span>
          <span style={{fontSize:12,color:'var(--text3)'}}>{backlog.length} · actividades sin fecha o para sprints siguientes</span>
          <span style={{fontSize:12,color:'var(--accent2)',marginLeft:'auto',fontWeight:600}}>{verBacklog?'Ocultar ▴':'Ver ▾'}</span>
        </div>
        {verBacklog&&(
          backlog.length ? (
            <div style={{display:'flex',flexDirection:'column',gap:6,marginTop:10}}>
              {backlog.map(s=>{
                const f = fechaDe(s); const c = colorPersona(s.responsable)
                return (
                  <div key={s.__pid+'_'+s.id} style={{display:'flex',alignItems:'center',gap:10,padding:'8px 10px',borderRadius:10,background:'var(--bg3)'}}>
                    <span style={{width:8,height:8,borderRadius:'50%',background:c.c,flexShrink:0}}/>
                    <div style={{flex:1,minWidth:0}}>
                      <div style={{fontSize:12.5,fontWeight:700,overflow:'hidden',textOverflow:'ellipsis',whiteSpace:'nowrap'}}>{s.nombre}</div>
                      <div style={{fontSize:10.5,color:'var(--text3)'}}>🗂️ {s.__proy} · {s.responsable||'Sin responsable'} · {f?`Sprint ${sprintDeFecha(f).numero} (${fmt(f)})`:'Sin fecha'}</div>
                    </div>
                    {puedeMover(s)&&<button onClick={()=>onCambiar(s.__pid,s.id,{fechaEntrega:isoDia(sprint.fin)})} style={{...S.btn('#10234f','#fff'),fontSize:11.5,padding:'5px 10px',whiteSpace:'nowrap'}}>＋ Al Sprint {sprint.numero}</button>}
                  </div>
                )
              })}
            </div>
          ) : <div style={{fontSize:12,color:'var(--text3)',marginTop:8}}>El backlog está vacío.</div>
        )}
      </div>
      <div style={{fontSize:11,color:'var(--text3)'}}>Los sprints son de 2 semanas (de lunes a domingo de la semana siguiente). Cada actividad cae en el sprint de su fecha de entrega; "＋ Al Sprint" le pone como entrega el último día del sprint.</div>
    </div>
  )
}

// ═══════════════════════════════════════════════════════
// GANTT DE UN PROYECTO (vista operativa por actividad)
// ═══════════════════════════════════════════════════════
const ESTADO_GANTT = {
  'Pendiente':   { label:'Por hacer',   c:'#d97706', bg:'#fef3c7', avance:0 },
  'En proceso':  { label:'En proceso',  c:'#2457d6', bg:'#dbeafe', avance:50 },
  'En revisión': { label:'En revisión', c:'#7c3aed', bg:'#ede9fe', avance:80 },
  'Finalizada':  { label:'Finalizada',  c:'#16a25a', bg:'#dcfce7', avance:100 },
  'Cancelada':   { label:'Cancelada',   c:'#94a3b8', bg:'#f1f5f9', avance:0 },
}
const estadoGantt = e => ESTADO_GANTT[e==='Listo'?'Finalizada':e] || ESTADO_GANTT['Pendiente']

function GanttProyecto({ proy, personaActual, onEditar, onEstado, onNueva }) {
  const [filtroResp, setFiltroResp] = useState('')
  const [filtroEstado, setFiltroEstado] = useState('')
  const [agrupar, setAgrupar] = useState('responsable')   // responsable | estado | ninguno
  const hoy = aDia(new Date())
  const PX = 18
  const yo = normalizarNombreResponsable(personaActual)

  const subs = (proy.subtareas||[]).map((s,i)=>({...s, __n:i+1, __r:rangoActividad(s,proy)}))
  const visibles = subs
    .filter(s=>!filtroResp || normalizarNombreResponsable(s.responsable)===normalizarNombreResponsable(filtroResp))
    .filter(s=>!filtroEstado || (s.estado||'Pendiente')===filtroEstado)
  const total = subs.length
  const hechas = subs.filter(s=>s.estado==='Finalizada'||s.estado==='Listo').length
  const avance = total ? Math.round(subs.reduce((a,s)=>a+estadoGantt(s.estado).avance,0)/total) : 0
  const vencidas = subs.filter(s=>s.__r && s.__r.fin<hoy && !(s.estado==='Finalizada'||s.estado==='Listo')).length
  const entrega = parseFechaFlexible(proy.fechaEntrega)
  const diasEntrega = entrega ? Math.round((aDia(entrega)-hoy)/DIA_MS) : null
  const personas = [...new Set(subs.map(s=>s.responsable).filter(Boolean))]

  // Escala de tiempo
  const rangos = subs.map(s=>s.__r).filter(Boolean)
  let desde = rangos.length ? new Date(Math.min(...rangos.map(r=>r.ini), hoy.getTime())) : new Date(hoy)
  let hasta = rangos.length ? new Date(Math.max(...rangos.map(r=>r.fin), entrega?aDia(entrega).getTime():0, hoy.getTime())) : new Date(hoy.getTime()+28*DIA_MS)
  desde = new Date(desde.getTime() - ((desde.getDay()+6)%7)*DIA_MS)
  hasta = new Date(hasta.getTime() + (7 - ((hasta.getDay()+6)%7))*DIA_MS + 7*DIA_MS)
  const dias = Math.round((hasta-desde)/DIA_MS)
  const W = dias*PX
  const xDe = d => Math.round((aDia(d)-desde)/DIA_MS)*PX
  const semanas = Array.from({length:Math.ceil(dias/7)},(_,i)=>new Date(desde.getTime()+i*7*DIA_MS))
  const xHoy = xDe(hoy)+PX/2
  const fmt = d => d.toLocaleDateString('es-CO',{day:'numeric',month:'short'})

  const grupos = agrupar==='ninguno' ? [['Todas las actividades', visibles, '#10234f']]
    : agrupar==='estado' ? Object.keys(ESTADO_GANTT).map(e=>[estadoGantt(e).label, visibles.filter(s=>(s.estado||'Pendiente')===e), estadoGantt(e).c]).filter(g=>g[1].length)
    : [...new Set(visibles.map(s=>s.responsable||'Sin responsable'))].map(r=>[r, visibles.filter(s=>(s.responsable||'Sin responsable')===r), colorPersona(r).c])
  grupos.forEach(g=>g[1].sort((a,b)=>(a.__r?.ini||9e15)-(b.__r?.ini||9e15)))

  const IZQ = 520
  const ALTO = 58
  const kpi = (titulo, valor, sub, color, emoji) => (
    <div style={{...S.card,padding:'14px 16px',borderTop:'4px solid '+color,display:'flex',gap:12,alignItems:'center'}}>
      <div style={{width:42,height:42,borderRadius:12,background:`color-mix(in srgb, ${color} 14%, white)`,display:'grid',placeItems:'center',fontSize:20}}>{emoji}</div>
      <div>
        <div style={{fontSize:10.5,fontWeight:800,color:'var(--text3)',textTransform:'uppercase',letterSpacing:'.04em'}}>{titulo}</div>
        <div style={{fontSize:26,fontWeight:900,color:'#10234f',lineHeight:1.1}}>{valor}</div>
        {sub&&<div style={{fontSize:11,color:'var(--text3)'}}>{sub}</div>}
      </div>
    </div>
  )

  return (
    <div style={{display:'flex',flexDirection:'column',gap:14}}>
      {/* KPIs */}
      <div style={{display:'grid',gridTemplateColumns:'repeat(auto-fit,minmax(200px,1fr))',gap:10}}>
        {kpi('Actividades del plan', total, `${personas.length} ${personas.length===1?'persona':'personas'}`, '#2457d6', '📋')}
        {kpi('Finalizadas', `${hechas}/${total}`, vencidas?`${vencidas} vencidas`:'Ninguna vencida', '#16a25a', '✅')}
        <div style={{...S.card,padding:'14px 16px',borderTop:'4px solid #f37021',display:'flex',gap:14,alignItems:'center'}}>
          <div style={{width:54,height:54,borderRadius:'50%',background:`conic-gradient(#f37021 ${avance*3.6}deg, #fde7d9 0deg)`,display:'grid',placeItems:'center'}}>
            <div style={{width:40,height:40,borderRadius:'50%',background:'#fff',display:'grid',placeItems:'center',fontSize:12,fontWeight:900,color:'#10234f'}}>{avance}%</div>
          </div>
          <div>
            <div style={{fontSize:10.5,fontWeight:800,color:'var(--text3)',textTransform:'uppercase',letterSpacing:'.04em'}}>Avance promedio</div>
            <div style={{fontSize:11,color:'var(--text3)',marginTop:2}}>Por hacer 0% · En proceso 50%<br/>En revisión 80% · Finalizada 100%</div>
          </div>
        </div>
        {kpi('Entrega del proyecto', diasEntrega===null?'—':diasEntrega<0?`${-diasEntrega} d`:diasEntrega===0?'Hoy':`${diasEntrega} d`, entrega?(diasEntrega<0?`Vencida · ${fmt(entrega)}`:`Faltan · ${fmt(entrega)}`):'Sin fecha de entrega', diasEntrega!==null&&diasEntrega<0?'#dc2626':'#10234f', '🏁')}
      </div>

      {/* Filtros */}
      <div style={{...S.card,padding:'12px 14px',display:'flex',gap:12,alignItems:'flex-end',flexWrap:'wrap'}}>
        <label style={{display:'flex',flexDirection:'column',gap:4,fontSize:11.5,fontWeight:700,color:'var(--text2)'}}>Responsable
          <select value={filtroResp} onChange={e=>setFiltroResp(e.target.value)} style={{width:180}}><option value="">Todos</option>{personas.map(p=><option key={p}>{p}</option>)}</select>
        </label>
        <label style={{display:'flex',flexDirection:'column',gap:4,fontSize:11.5,fontWeight:700,color:'var(--text2)'}}>Estado
          <select value={filtroEstado} onChange={e=>setFiltroEstado(e.target.value)} style={{width:160}}><option value="">Todos</option>{['Pendiente','En proceso','En revisión','Finalizada'].map(e=><option key={e} value={e}>{estadoGantt(e).label}</option>)}</select>
        </label>
        <label style={{display:'flex',flexDirection:'column',gap:4,fontSize:11.5,fontWeight:700,color:'var(--text2)'}}>Agrupar por
          <select value={agrupar} onChange={e=>setAgrupar(e.target.value)} style={{width:160}}><option value="responsable">Responsable</option><option value="estado">Estado</option><option value="ninguno">Sin agrupar</option></select>
        </label>
        <button onClick={onNueva} style={{...S.btn('#f37021','#fff'),marginLeft:'auto',padding:'10px 18px',fontSize:13.5,fontWeight:800}}>＋ Actividad</button>
      </div>

      <div style={{display:'flex',gap:14,flexWrap:'wrap',fontSize:11.5,color:'var(--text2)'}}>
        {['Pendiente','En proceso','En revisión','Finalizada'].map(e=><span key={e} style={{display:'flex',alignItems:'center',gap:5}}><span style={{width:12,height:12,borderRadius:4,background:estadoGantt(e).c}}/>{estadoGantt(e).label}</span>)}
        <span style={{display:'flex',alignItems:'center',gap:5}}><span style={{width:12,height:12,borderRadius:4,border:'2px solid #dc2626'}}/>Vencida</span>
        <span style={{display:'flex',alignItems:'center',gap:5}}><span style={{width:2,height:12,background:'#f37021'}}/>Hoy</span>
      </div>

      {/* Tabla + cronograma */}
      <div style={{...S.card,padding:0,overflow:'auto',maxHeight:'calc(100vh - 200px)'}}>
        <div style={{minWidth:IZQ+W}}>
          {/* Encabezado */}
          <div style={{display:'flex',position:'sticky',top:0,zIndex:5,background:'#eef3fb',borderBottom:'1px solid var(--border2)'}}>
            <div style={{position:'sticky',left:0,zIndex:6,background:'#eef3fb',width:IZQ,flexShrink:0,display:'grid',gridTemplateColumns:'1fr 110px 90px 120px',alignItems:'center',padding:'0 12px',height:46,fontSize:10.5,fontWeight:800,color:'#10234f',textTransform:'uppercase',letterSpacing:'.03em',borderRight:'1px solid var(--border2)'}}>
              <span>Actividad</span><span>Responsable</span><span>Inicio / Fin</span><span>Estado / avance</span>
            </div>
            <div style={{position:'relative',width:W,height:46}}>
              {semanas.map(w=><div key={w.getTime()} style={{position:'absolute',left:xDe(w),width:7*PX,top:0,bottom:0,borderLeft:'1px solid #d7e0ee',display:'flex',flexDirection:'column',justifyContent:'center',paddingLeft:6}}>
                <span style={{fontSize:10.5,fontWeight:800,color:'#10234f',textTransform:'uppercase'}}>{fmt(w)}</span>
                <span style={{fontSize:9.5,color:'var(--text3)'}}>Semana</span>
              </div>)}
              <div style={{position:'absolute',zIndex:2,left:xHoy-14,bottom:2,fontSize:9,fontWeight:900,color:'#fff',background:'#f37021',borderRadius:999,padding:'1px 6px'}}>HOY</div>
            </div>
          </div>

          {!visibles.length&&<div style={{padding:40,textAlign:'center',color:'var(--text3)',position:'sticky',left:0,width:'min(100%, 900px)'}}>Sin actividades. Usa <strong>＋ Actividad</strong>.</div>}

          {grupos.map(([nombre,lista,color])=>(
            <div key={nombre}>
              <div style={{display:'flex',background:`color-mix(in srgb, ${color} 10%, white)`,borderTop:'1px solid var(--border2)'}}>
                <div style={{position:'sticky',left:0,zIndex:3,width:IZQ,flexShrink:0,background:`color-mix(in srgb, ${color} 10%, white)`,padding:'9px 12px',display:'flex',alignItems:'center',gap:8,borderRight:'1px solid var(--border2)'}}>
                  {agrupar==='responsable'&&<span style={{width:22,height:22,borderRadius:'50%',background:color,color:'#fff',fontSize:11,fontWeight:800,display:'grid',placeItems:'center'}}>{nombre.charAt(0)}</span>}
                  {agrupar==='estado'&&<span style={{width:10,height:10,borderRadius:3,background:color}}/>}
                  <span style={{fontSize:13,fontWeight:800,color:'#10234f'}}>{nombre}</span>
                  <span style={{fontSize:12,color:'var(--text3)'}}>· {lista.length} {lista.length===1?'actividad':'actividades'}</span>
                </div>
                <div style={{width:W,position:'relative'}}><div style={{position:'absolute',top:0,bottom:0,left:xHoy,width:2,background:'#f37021',opacity:.5}}/></div>
              </div>
              {lista.map(s=>{
                const e = estadoGantt(s.estado)
                const ok = s.estado==='Finalizada'||s.estado==='Listo'
                const venc = s.__r && s.__r.fin<hoy && !ok
                const pc = colorPersona(s.responsable)
                const mia = normalizarNombreResponsable(s.responsable)===yo
                const x = s.__r ? xDe(s.__r.ini) : 0
                const w = s.__r ? Math.max(PX, (Math.round((s.__r.fin-s.__r.ini)/DIA_MS)+1)*PX) : 0
                const cod = 'T'+String(s.__n).padStart(2,'0')
                return (
                  <div key={s.id} style={{display:'flex',borderTop:'1px solid var(--border)',background:'#fff'}}>
                    <div style={{position:'sticky',left:0,zIndex:2,width:IZQ,flexShrink:0,background:mia?'#fffaf5':'#fff',display:'grid',gridTemplateColumns:'1fr 110px 90px 120px',alignItems:'center',padding:'0 12px',minHeight:ALTO,borderRight:'1px solid var(--border2)',gap:6}}>
                      <div style={{minWidth:0,cursor:'pointer'}} onClick={()=>onEditar(s)} title="Editar">
                        <div style={{fontSize:12.5,fontWeight:800,color:'#10234f',overflow:'hidden',textOverflow:'ellipsis',whiteSpace:'nowrap',textDecoration:ok?'line-through':'none'}}><span style={{color:'var(--text3)',fontWeight:700}}>{cod} · </span>{s.nombre}</div>
                        {s.descripcion&&<div style={{fontSize:11,color:'var(--text3)',overflow:'hidden',textOverflow:'ellipsis',whiteSpace:'nowrap'}}>{s.descripcion}</div>}
                      </div>
                      <span style={{display:'flex',alignItems:'center',gap:5,fontSize:11.5,fontWeight:700,color:pc.c}}><span style={{width:8,height:8,borderRadius:'50%',background:pc.c}}/>{s.responsable||'—'}</span>
                      <span style={{fontSize:11,color:venc?'#dc2626':'#2457d6',lineHeight:1.35,fontWeight:600}}>{s.__r?<>{fmt(s.__r.ini)}<br/>{fmt(s.__r.fin)}</>:'Sin fechas'}</span>
                      <div>
                        <select value={s.estado||'Pendiente'} onChange={ev=>onEstado(s,ev.target.value)} style={{fontSize:11,fontWeight:700,padding:'3px 6px',borderRadius:999,border:'none',background:e.bg,color:e.c,width:'auto',cursor:'pointer'}}>
                          {['Pendiente','En proceso','En revisión','Finalizada'].map(x=><option key={x} value={x}>{estadoGantt(x).label}</option>)}
                        </select>
                        <div style={{display:'flex',alignItems:'center',gap:5,marginTop:5}}>
                          <div style={{flex:1,height:5,background:'#e2e8f0',borderRadius:9}}><div style={{width:e.avance+'%',height:'100%',background:e.c,borderRadius:9}}/></div>
                          <span style={{fontSize:10,fontWeight:700,color:'var(--text3)'}}>{e.avance}%</span>
                        </div>
                      </div>
                    </div>
                    <div style={{position:'relative',width:W,minHeight:ALTO,background:`repeating-linear-gradient(90deg, transparent 0 ${7*PX-1}px, #eef2f7 ${7*PX-1}px ${7*PX}px)`,backgroundPosition:`${xDe(semanas[0])}px 0`}}>
                      <div style={{position:'absolute',top:0,bottom:0,left:xHoy,width:2,background:'#f37021',zIndex:1}}/>
                      {s.__r&&(
                        <div onClick={()=>onEditar(s)} title={`${s.nombre}\n${s.responsable||''} · ${e.label}\n${fmt(s.__r.ini)} → ${fmt(s.__r.fin)}`}
                          style={{position:'absolute',zIndex:2,left:x,width:w,top:ALTO/2-13,height:26,borderRadius:8,cursor:'pointer',overflow:'hidden',
                            background:ok?e.c:`linear-gradient(90deg, ${e.c} ${e.avance}%, color-mix(in srgb, ${e.c} 55%, white) ${e.avance}%)`,
                            boxShadow:`0 2px 6px color-mix(in srgb, ${e.c} 35%, transparent)`,border:venc?'2px solid #dc2626':'none',
                            display:'flex',alignItems:'center',gap:5,padding:'0 8px',color:'#fff',fontSize:10.5,fontWeight:800,whiteSpace:'nowrap'}}>
                          <span>{ok?'✓ ':''}{cod}</span>{w>110&&<span style={{fontWeight:600,opacity:.95,overflow:'hidden',textOverflow:'ellipsis'}}>· {s.responsable}</span>}
                        </div>
                      )}
                      {entrega&&<div title="Entrega del proyecto" style={{position:'absolute',left:xDe(entrega)+PX/2-6,top:4,fontSize:12}}>🏁</div>}
                    </div>
                  </div>
                )
              })}
            </div>
          ))}
        </div>
      </div>
      <div style={{fontSize:11,color:'var(--text3)'}}>Cada barra va de la fecha de inicio a la de entrega de la actividad. La parte oscura de la barra es el avance. Haz clic en una barra o en el nombre para editar fechas, responsable o descripción.</div>
    </div>
  )
}

function TareasYProyectos({ data, setData, usuario }) {
  const [seccion, setSeccion] = useState('proyectos') // proyectos | cronograma | tareas
  const [vistaDetalle, setVistaDetalle] = useState('gantt') // gantt | tarjetas

  const personaActual = nombrePersonaPorUsuario(usuario)
  const esLiderProyecto = usuario?.rol==='lider'

  // ── PROYECTOS VISIBLES POR USUARIO ─────────────────────────────
  // IMPORTANTE:
  // Las subtareas también existen como filas independientes en
  // SUBTAREAS_PROYECTOS. Antes solo mirábamos p.subtareas dentro de PROYECTOS,
  // por eso un proyecto como Colfecar podía no aparecer aunque Emma sí tuviera
  // subtareas asignadas en su archivo.
  const subtareasPlanas = (data.subtareasProyectos || []).map(x=>({...limpiarFechasObj(x),nombre:recuperarNombre(x.nombre),proyecto:recuperarNombre(x.proyecto)}))

  // Unimos las subtareas planas con el proyecto padre cuando existe.
  // Quitar proyectos duplicados (misma id, o mismo nombre + creador + fecha de creación).
  const proyectosUnicos = (()=>{
    const porClave = new Map()
    const puntaje = p => (Array.isArray(p.subtareas)?p.subtareas.length:0) + (p.estado==='Finalizada'?2:p.estado==='En proceso'?1:0) + (p.fechaFinalizacion?1:0)
    ;(data.proyectos||[]).map(x=>({...limpiarFechasObj(x),nombre:recuperarNombre(x.nombre)})).forEach(p=>{
      const claves = [
        p.id ? 'id:'+String(p.id) : null,
        'nom:'+normalizarNombreResponsable(p.nombre)+'|'+normalizarNombreResponsable(p.creadoPor)+'|'+String(p.fechaCreacion||''),
      ].filter(Boolean)
      const existente = claves.map(k=>porClave.get(k)).find(Boolean)
      const ganador = !existente || puntaje(p) >= puntaje(existente) ? p : existente
      claves.forEach(k=>porClave.set(k,ganador))
      if(existente && existente!==ganador) porClave.forEach((v,k)=>{ if(v===existente) porClave.set(k,ganador) })
    })
    return [...new Set(porClave.values())]
  })()
  // Cada subtarea pertenece a UN solo proyecto: el que dice su fila en SUBTAREAS_PROYECTOS.
  // (Evita que una misma subtarea aparezca repetida en varios proyectos.)
  const proyectoDeSubtarea = new Map(
    subtareasPlanas.filter(x=>x.id&&x.proyecto).map(x=>[String(x.id),normalizarNombreResponsable(x.proyecto)])
  )
  const proyectosBase = proyectosUnicos.map(p=>{
    const nombreProyecto = String(p.nombre||'').trim()
    const planasDelProyecto = subtareasPlanas.filter(s=>
      normalizarNombreResponsable(s.proyecto) === normalizarNombreResponsable(nombreProyecto)
    )

    const mapa = new Map()
    ;[...(Array.isArray(p.subtareas)?p.subtareas:[]), ...planasDelProyecto].filter(s=>{
      const dueño = proyectoDeSubtarea.get(String(s.id))
      return !dueño || dueño===normalizarNombreResponsable(nombreProyecto)
    }).forEach(s=>{
      const key = String(s.id || `${s.proyecto||nombreProyecto}_${s.nombre||''}_${s.responsable||''}`)
      if(!mapa.has(key)) mapa.set(key,s)
      else {
        const anterior = mapa.get(key)
        const score = x =>
          (x.fechaFinalizacion?2:0) +
          (Number(x.tiempoMinutos||0)>0?2:0) +
          (x.estado==='Finalizada'?1:0)
        if(score(s)>=score(anterior)) mapa.set(key,s)
      }
    })

    return {...p, subtareas:[...mapa.values()].map(limpiarFechasObj)}
  })

  // Si existe una subtarea cuyo proyecto padre todavía no fue copiado a
  // PROYECTOS en este archivo personal, construimos una tarjeta temporal
  // para que el usuario NO pierda visibilidad de su trabajo.
  const nombresProyectoExistentes = new Set(
    proyectosBase.map(p=>normalizarNombreResponsable(p.nombre))
  )

  const proyectosReconstruidos = []
  const gruposFaltantes = new Map()

  subtareasPlanas.forEach(s=>{
    const nombreProyecto = String(s.proyecto||'').trim()
    if(!nombreProyecto) return
    const key = normalizarNombreResponsable(nombreProyecto)
    if(nombresProyectoExistentes.has(key)) return

    if(!gruposFaltantes.has(key)) gruposFaltantes.set(key,[])
    gruposFaltantes.get(key).push(s)
  })

  gruposFaltantes.forEach((subs,key)=>{
    const primera = subs[0]
    proyectosReconstruidos.push({
      id:`reconstruido_${key}`,
      nombre:recuperarNombre(String(primera.proyecto)),
      descripcion:'Proyecto reconstruido desde subtareas asignadas',
      responsable:'',
      areas:[...new Set(subs.flatMap(s=>Array.isArray(s.areas)?s.areas:String(s.areas||'').split(',').map(x=>x.trim())).filter(Boolean))],
      fechaEntrega:subs.map(s=>limpiarFechaISO(s.fechaEntrega)).filter(Boolean).sort()[0]||'',
      estado:subs.every(s=>s.estado==='Finalizada')?'Finalizada':'Pendiente',
      prioridad:primera.prioridad||'Media',
      creadoPor:primera.creadoPor||'',
      fechaCreacion:primera.fechaCreacion||'',
      subtareas:subs.map(limpiarFechasObj),
      _reconstruido:true,
    })
  })

  const todosLosProyectos = [...proyectosBase, ...proyectosReconstruidos]

  // el líder ve el consolidado completo.
  // Cada usuario operativo ve:
  // 1) proyectos creados por él/ella;
  // 2) proyectos donde tiene al menos una subtarea asignada.
  const proyectos = todosLosProyectos.filter(p=>{
    if(esLiderProyecto) return true

    const fueCreadoPorMi =
      normalizarNombreResponsable(p.creadoPor) === normalizarNombreResponsable(usuario?.nombre) ||
      normalizarNombreResponsable(p.creadoPor) === normalizarNombreResponsable(personaActual)

    const participaEnSubtarea = (p.subtareas||[]).some(s=>
      normalizarNombreResponsable(s.responsable) === normalizarNombreResponsable(personaActual)
    )

    const soyResponsable = normalizarNombreResponsable(p.responsable) === normalizarNombreResponsable(personaActual)

    return fueCreadoPorMi || participaEnSubtarea || soyResponsable
  })
  const [vista, setVista] = useState('lista') // lista | detalle
  const [proyectoActivo, setProyectoActivo] = useState(null)
  const [modalProyecto, setModalProyecto] = useState(false)
  const [modalSubtarea, setModalSubtarea] = useState(false)
  const [guardandoProyecto, setGuardandoProyecto] = useState(false)
  const [guardandoSubtarea, setGuardandoSubtarea] = useState(false)
  const [cerrandoSubtarea, setCerrandoSubtarea] = useState(null)
  const [guardandoCierreSubtarea, setGuardandoCierreSubtarea] = useState(false)
  const [editProyecto, setEditProyecto] = useState(null)
  const [editSubtarea, setEditSubtarea] = useState(null)
  const [guardandoEdicionProyecto, setGuardandoEdicionProyecto] = useState(false)
  const [guardandoEdicionSubtarea, setGuardandoEdicionSubtarea] = useState(false)
  const [eliminandoProyId, setEliminandoProyId] = useState(null)
  const [eliminandoSubId, setEliminandoSubId] = useState(null)
  const [proyPadre, setProyPadre] = useState(null)
  const [filtroEstado, setFiltroEstado] = useState('')
  const [tipoVista, setTipoVista] = useState('mios') // mios | grupales
  const [verFinalizados, setVerFinalizados] = useState(false)
  const [formP, setFormP] = useState({ nombre:'', descripcion:'', responsable:'', areas:[], fechaEntrega:'', estado:'Pendiente', prioridad:'Media' })
  const [formS, setFormS] = useState({ nombre:'', descripcion:'', responsable:'', areas:[], fechaEntrega:'', estado:'Pendiente', prioridad:'Media' })

  const sheetUid = SHEETS_CONFIG[usuario.id]?.enabled ? usuario.id : 'distribucion'

  const crearProyecto = async () => {
    if(guardandoProyecto) return
    if(!formP.nombre) {
      alert('Escribe el nombre del proyecto.')
      return
    }

    setGuardandoProyecto(true)

    const nuevo = { id:Date.now(), ...formP, creadoPor:usuario.nombre, subtareas:[], fechaCreacion:new Date().toLocaleDateString('es-CO'), correoFinalEnviado:'NO' }
    const nd = {...data, proyectos:[...(data.proyectos||[]), nuevo]}
    setData(nd)
    // Todos los proyectos se guardan en el archivo central de Distribución.
    // Así el líder siempre ve el historial completo, sin importar el responsable.
    const uidCentral = 'distribucion'
    const uidResponsable = obtenerUidResponsable(nuevo.responsable)

    try {
      // 1. Siempre conservar una copia maestra en el archivo de María P / Distribución.
      await insertarFilaSheets(uidCentral, 'proyectos', nuevo)

      // 2. Guardar también el proyecto en el archivo personal del responsable.
      // María P usa el mismo archivo central, por eso evitamos duplicarlo.
      if(uidResponsable && uidResponsable !== uidCentral) {
        await insertarFilaSheets(uidResponsable, 'proyectos', nuevo)
      }
    } catch(e) {
      console.error('Error guardando proyecto central o en el archivo del responsable:', e)
      alert('El proyecto se creó en pantalla, pero hubo un error al copiarlo a Google Sheets.')
    }

    // El correo se dirige al responsable seleccionado.
    const resultadoCorreo = await enviarCorreoProyecto({asignadoPor:nombrePersonaPorUsuario(usuario),
      proyecto:nuevo,
      subtarea:null,
      uid:uidResponsable,
    })
    console.log('Resultado correo nuevo proyecto:', resultadoCorreo)
    setModalProyecto(false)
    setFormP({ nombre:'', descripcion:'', responsable:'', areas:[], fechaEntrega:'', estado:'Pendiente' })
    setGuardandoProyecto(false)
  }

  const crearSubtarea = async () => {
    if(guardandoSubtarea) return
    if(!formS.nombre || !proyPadre) {
      alert('Escribe el nombre de la subtarea.')
      return
    }

    if(!formS.responsable) {
      alert('Selecciona un responsable para la subtarea.')
      return
    }

    setGuardandoSubtarea(true)

    const ahora = Date.now()
    const subtarea = {
      id: ahora,
      ...formS,
      creadoPor: usuario.nombre,
      fechaCreacion: new Date().toLocaleDateString('es-CO'),
    }

    // 1. Mantener la subtarea dentro del proyecto padre.
    const proyectosActualizados = proyectos.map(p =>
      p.id === proyPadre.id
        ? {...p, subtareas:[...(p.subtareas || []), subtarea]}
        : p
    )
    const proyectoActualizado = proyectosActualizados.find(p => p.id === proyPadre.id)

    // 2. La subtarea se guarda en una hoja separada.
    const filaSubtarea = {
      id: subtarea.id,
      proyecto: proyPadre.nombre,
      nombre: subtarea.nombre,
      descripcion: subtarea.descripcion || '',
      responsable: subtarea.responsable,
      fechaEntrega: subtarea.fechaEntrega || '',
      fechaInicio: subtarea.fechaInicio || '',
      estado: subtarea.estado || 'Pendiente',
      areas: (subtarea.areas || []).join(', '),
      creadoPor: subtarea.creadoPor,
      fechaCreacion: subtarea.fechaCreacion,
      fechaFinalizacion:'',
      tiempoValor:'',
      tiempoUnidad:'',
      tiempoMinutos:0,
    }

    const nd = {
      ...data,
      proyectos: proyectosActualizados,
    }
    setData(nd)

    // El proyecto y todas sus subtareas se conservan en el archivo central.
    const uidCentral = 'distribucion'
    const uidResponsable = obtenerUidResponsable(subtarea.responsable)

    try {
      if(proyectoActualizado && !proyPadre._reconstruido) {
        await actualizarFilaSheets(uidCentral, 'proyectos', proyectoActualizado)
      }

      // Registro central para que el líder siempre vea todas las subtareas.
      await insertarFilaSheets(uidCentral, 'subtareasProyectos', filaSubtarea)

      // Copia adicional en el archivo personal/área del responsable.
      if(uidResponsable !== uidCentral) {
        await insertarFilaSheets(uidResponsable, 'subtareasProyectos', filaSubtarea)
      }

      console.log(
        'Subtarea guardada centralmente y asignada a',
        subtarea.responsable
      )
    } catch(e) {
      console.error('Error guardando la subtarea:', e)
      alert('La subtarea se creó en pantalla, pero hubo un error guardándola en Sheets.')
    }

    const resultadoCorreo = await enviarCorreoProyecto({asignadoPor:nombrePersonaPorUsuario(usuario),
      proyecto: proyPadre,
      subtarea,
      uid: uidResponsable,
    })

    console.log('Resultado correo nueva subtarea:', resultadoCorreo)

    setModalSubtarea(false)
    setFormS({
      nombre:'',
      descripcion:'',
      responsable:'',
      areas:[],
      fechaEntrega:'',
      estado:'Pendiente'
    })
    setGuardandoSubtarea(false)
  }

  const guardarEdicionProyecto = async formEdit => {
    if(!formEdit.nombre) return alert('El proyecto debe tener nombre.')
    setGuardandoEdicionProyecto(true)
    const anterior = proyectos.find(p=>String(p.id)===String(editProyecto.id))
    const actualizado = {...anterior,...formEdit}
    const uidAnterior = obtenerUidResponsable(anterior?.responsable)
    const uidNuevo = obtenerUidResponsable(actualizado.responsable)

    try {
      const lista = proyectos.map(p=>String(p.id)===String(actualizado.id)?actualizado:p)
      setData({...data,proyectos:lista})
      if(proyectoActivo?.id===actualizado.id) setProyectoActivo(actualizado)

      await actualizarFilaSheets('distribucion','proyectos',actualizado)

      if(uidAnterior && uidAnterior!=='distribucion' && uidAnterior!==uidNuevo) {
        await eliminarFilaSheets(uidAnterior,'proyectos',actualizado.id)
      }
      if(uidNuevo && uidNuevo!=='distribucion') {
        await actualizarFilaSheets(uidNuevo,'proyectos',actualizado)
      }

      if(normalizarNombreResponsable(anterior?.responsable)!==normalizarNombreResponsable(actualizado.responsable)) {
        await enviarCorreoProyecto({asignadoPor:nombrePersonaPorUsuario(usuario),proyecto:actualizado,subtarea:null,uid:uidNuevo})
      }
      setEditProyecto(null)
    } catch(e) {
      console.error(e)
      alert('No se pudo editar el proyecto.')
    } finally {
      setGuardandoEdicionProyecto(false)
    }
  }

  const guardarEdicionSubtarea = async formEdit => {
    if(!formEdit.nombre) return alert('La subtarea debe tener nombre.')
    setGuardandoEdicionSubtarea(true)
    const proyecto = proyectos.find(p=>String(p.id)===String(editSubtarea.pid))
    const anterior = proyecto?.subtareas?.find(s=>String(s.id)===String(editSubtarea.subtarea.id))
    if(!proyecto||!anterior) {
      setGuardandoEdicionSubtarea(false)
      return
    }

    const actualizada = {...anterior,...formEdit}
    const proyectoActualizado = {
      ...proyecto,
      subtareas:(proyecto.subtareas||[]).map(s=>String(s.id)===String(actualizada.id)?actualizada:s)
    }
    const uidAnterior = obtenerUidResponsable(anterior.responsable)
    const uidNuevo = obtenerUidResponsable(actualizada.responsable)
    const fila = {
      id:actualizada.id,proyecto:proyecto.nombre,nombre:actualizada.nombre,
      descripcion:actualizada.descripcion||'',responsable:actualizada.responsable||'',
      fechaEntrega:actualizada.fechaEntrega||'',fechaInicio:actualizada.fechaInicio||'',estado:actualizada.estado||'Pendiente',
      areas:Array.isArray(actualizada.areas)?actualizada.areas.join(', '):(actualizada.areas||''),
      creadoPor:actualizada.creadoPor||'',fechaCreacion:actualizada.fechaCreacion||'',
      fechaFinalizacion:actualizada.fechaFinalizacion||'',tiempoValor:actualizada.tiempoValor||'',
      tiempoUnidad:actualizada.tiempoUnidad||'',tiempoMinutos:Number(actualizada.tiempoMinutos||0),
      comentarios:actualizada.comentarios||''
    }

    try {
      const lista = proyectos.map(p=>String(p.id)===String(proyecto.id)?proyectoActualizado:p)
      setData({...data,proyectos:lista})
      if(proyectoActivo?.id===proyecto.id) setProyectoActivo(proyectoActualizado)

      await actualizarFilaSheets('distribucion','proyectos',proyectoActualizado)
      await actualizarFilaSheets('distribucion','subtareasProyectos',fila)

      if(uidAnterior && uidAnterior!=='distribucion' && uidAnterior!==uidNuevo) {
        await eliminarFilaSheets(uidAnterior,'subtareasProyectos',actualizada.id)
      }
      if(uidNuevo && uidNuevo!=='distribucion') {
        await actualizarFilaSheets(uidNuevo,'subtareasProyectos',fila)
      }

      if(normalizarNombreResponsable(anterior.responsable)!==normalizarNombreResponsable(actualizada.responsable)) {
        await enviarCorreoProyecto({asignadoPor:nombrePersonaPorUsuario(usuario),proyecto,subtarea:actualizada,uid:uidNuevo})
      }
      setEditSubtarea(null)
    } catch(e) {
      console.error(e)
      alert('No se pudo editar la subtarea.')
    } finally {
      setGuardandoEdicionSubtarea(false)
    }
  }

  const cambiarEstadoProy = async (pid, estado) => {
    const original = proyectos.find(p=>p.id===pid)
    if(!original) return
    const res = resumenProyecto(original)
    const actualizado = {
      ...original,
      estado,
      ...(estado==='Finalizada' ? {
        fechaFinalizacion: original.fechaFinalizacion || new Date().toLocaleString('es-CO'),
        tiempoTotalMinutos: res.minutos,
        totalSubtareas: res.total,
      } : {})
    }
    const proyectosActualizados = proyectos.map(p=>p.id===pid?actualizado:p)
    setData({...data,proyectos:proyectosActualizados})
    if(proyectoActivo?.id===pid) setProyectoActivo(actualizado)

    const uidCentral='distribucion'
    const uidResponsable=obtenerUidResponsable(actualizado.responsable)
    try {
      await actualizarFilaSheets(uidCentral,'proyectos',actualizado)
      if(uidResponsable!==uidCentral){
        await actualizarFilaSheets(uidResponsable,'proyectos',actualizado)
      }
    } catch(e){ console.error('Error actualizando proyecto:',e) }
  }

  const aplicarEstadoSub = async (pid, sid, estado, tiempo=null, cambios={}) => {
    const proyectoOriginal = proyectos.find(p => p.id === pid)
    const subtareaOriginal = proyectoOriginal?.subtareas?.find(s => String(s.id) === String(sid))
    if(!proyectoOriginal || !subtareaOriginal) return

    const tareaSeAcabaDeFinalizar = estado === 'Finalizada' && subtareaOriginal.estado !== 'Finalizada'
    const fechaFinalizacion = tareaSeAcabaDeFinalizar ? new Date().toLocaleString('es-CO') : subtareaOriginal.fechaFinalizacion

    let proyectoActualizado = {
      ...proyectoOriginal,
      subtareas:(proyectoOriginal.subtareas || []).map(s =>
        String(s.id) === String(sid)
          ? {...s, ...cambios, estado, ...(tareaSeAcabaDeFinalizar?{fechaFinalizacion,...(tiempo||{})}:{})}
          : s
      ),
    }

    const subtareasProyecto = proyectoActualizado.subtareas || []
    const proyectoLlegoAl100 = subtareasProyecto.length > 0 && subtareasProyecto.every(s => s.estado === 'Finalizada')
    const debeNotificarProyecto = proyectoLlegoAl100 && String(proyectoOriginal.correoFinalEnviado || 'NO').toUpperCase() !== 'SI'

    if(proyectoLlegoAl100) {
      const resumen = resumenProyecto({...proyectoActualizado,fechaFinalizacion:new Date().toLocaleString('es-CO')})
      proyectoActualizado = {
        ...proyectoActualizado,
        estado:'Finalizada',
        fechaFinalizacion:proyectoOriginal.fechaFinalizacion || new Date().toLocaleString('es-CO'),
        tiempoTotalMinutos:resumen.minutos,
        totalSubtareas:resumen.total,
        correoFinalEnviado: debeNotificarProyecto ? 'SI' : (proyectoOriginal.correoFinalEnviado || 'SI'),
      }
    }

    const proyectosActualizados = proyectos.map(p => p.id === pid ? proyectoActualizado : p)
    const nd = {...data, proyectos: proyectosActualizados}
    const subtareaActualizada = proyectoActualizado.subtareas.find(s => String(s.id) === String(sid))

    setData(nd)
    if(proyectoActivo?.id === pid) setProyectoActivo(proyectoActualizado)

    const uidCentral = 'distribucion'
    const uidResponsable = obtenerUidResponsable(subtareaActualizada?.responsable)

    try {
      // Un proyecto "reconstruido" solo existe en pantalla: no se guarda como fila nueva.
      if(!proyectoOriginal._reconstruido) {
        await actualizarFilaSheets(uidCentral,'proyectos',proyectoActualizado)
      }

      if(subtareaActualizada) {
        const filaSubtarea = {
          id: subtareaActualizada.id,
          proyecto: proyectoOriginal.nombre || '',
          nombre: subtareaActualizada.nombre || '',
          descripcion: subtareaActualizada.descripcion || '',
          responsable: subtareaActualizada.responsable || '',
          fechaEntrega: subtareaActualizada.fechaEntrega || '',
          fechaInicio: subtareaActualizada.fechaInicio || '',
          estado: subtareaActualizada.estado || 'Pendiente',
          areas: Array.isArray(subtareaActualizada.areas) ? subtareaActualizada.areas.join(', ') : (subtareaActualizada.areas||''),
          creadoPor: subtareaActualizada.creadoPor || '',
          fechaCreacion: subtareaActualizada.fechaCreacion || '',
          fechaFinalizacion: subtareaActualizada.fechaFinalizacion || '',
          tiempoValor: subtareaActualizada.tiempoValor || '',
          tiempoUnidad: subtareaActualizada.tiempoUnidad || '',
          tiempoMinutos: Number(subtareaActualizada.tiempoMinutos || 0),
          comentarios: subtareaActualizada.comentarios || '',
        }

        await actualizarFilaSheets(uidCentral,'subtareasProyectos',filaSubtarea)

        if(uidResponsable !== uidCentral) {
          await actualizarFilaSheets(uidResponsable,'subtareasProyectos',filaSubtarea)
        }
      }

      if(tareaSeAcabaDeFinalizar) {
        await enviarCorreoFinalizacion({
          tipo:'tarea_finalizada',
          proyecto:proyectoActualizado,
          subtarea:subtareaActualizada,
          // Responsable + quien creó la subtarea y el proyecto.
          destinatarios:[
            obtenerCorreoResponsable(subtareaActualizada?.responsable),
            obtenerCorreoResponsable(nombreCreador(subtareaActualizada?.creadoPor)),
            obtenerCorreoResponsable(nombreCreador(proyectoActualizado?.creadoPor)),
            obtenerCorreoResponsable(proyectoActualizado?.responsable),
          ],
        })
      }

      if(debeNotificarProyecto) {
        const correosInvolucrados = [
          obtenerCorreoResponsable(proyectoActualizado.responsable),
          ...subtareasProyecto.map(s => obtenerCorreoResponsable(s.responsable)),
        ]
        await enviarCorreoFinalizacion({tipo:'proyecto_finalizado',proyecto:proyectoActualizado,destinatarios:correosInvolucrados})
      }
    } catch(e) {
      console.error('Error actualizando o notificando la subtarea:', e)
      alert('El estado cambió en pantalla, pero hubo un error al guardar o enviar la notificación.')
    }
  }

  const comentarSub = async (pid, s, texto) => {
    await aplicarEstadoSub(pid, s.id, s.estado||'Pendiente', null, {comentarios:agregarComentarioA(s,personaActual,texto)})
  }

  const cambiarEstadoSub = async (pid, sid, estado) => {
    const proyecto = proyectos.find(p=>p.id===pid)
    const subtarea = proyecto?.subtareas?.find(s=>String(s.id)===String(sid))
    if(!subtarea) return
    if(estado==='Finalizada' && subtarea.estado!=='Finalizada') {
      setCerrandoSubtarea({pid,sid,subtarea})
      return
    }
    await aplicarEstadoSub(pid,sid,estado)
  }

  const confirmarFinalizacionSubtarea = async tiempo => {
    if(!cerrandoSubtarea || guardandoCierreSubtarea) return
    setGuardandoCierreSubtarea(true)
    try {
      await aplicarEstadoSub(cerrandoSubtarea.pid,cerrandoSubtarea.sid,'Finalizada',tiempo)
      setCerrandoSubtarea(null)
    } finally {
      setGuardandoCierreSubtarea(false)
    }
  }

  const eliminarProy = (pid) => {
    if(!window.confirm('¿Eliminar este proyecto y todas sus subtareas?')) return
    const nd = {...data, proyectos: proyectos.filter(p=>p.id!==pid)}
    setData(nd)
    eliminarFilaSheets('distribucion','proyectos',pid)
      .catch(e=>console.error('Error eliminando proyecto:',e))
    setVista('lista'); setProyectoActivo(null)
  }

  const eliminarSub = (pid, sid) => {
    const proyectosActualizados = proyectos.map(p=> p.id===pid ? {...p, subtareas:(p.subtareas||[]).filter(s=>s.id!==sid)} : p)
    const nd = {...data, proyectos: proyectosActualizados}
    const proyectoActualizado = proyectosActualizados.find(p=>p.id===pid)
    setData(nd)
    const proyectoOriginal = proyectos.find(p=>p.id===pid)
    eliminarFilaSheets('distribucion','subtareasProyectos',sid)
      .then(()=>proyectoActualizado&&!proyectoOriginal?._reconstruido&&actualizarFilaSheets('distribucion','proyectos',proyectoActualizado))
      .catch(e=>console.error('Error eliminando subtarea:',e))
    if(proyectoActivo?.id===pid) setProyectoActivo(nd.proyectos.find(p=>p.id===pid))
  }

  // Mis proyectos: soy responsable o lo creé. Grupales: de otros, donde tengo subtareas.
  const esMio = p =>
    normalizarNombreResponsable(p.responsable) === normalizarNombreResponsable(personaActual) ||
    normalizarNombreResponsable(p.creadoPor) === normalizarNombreResponsable(personaActual) ||
    normalizarNombreResponsable(p.creadoPor) === normalizarNombreResponsable(usuario?.nombre)
  const misProyectos = proyectos.filter(esMio)
  const proyectosGrupales = proyectos.filter(p=>!esMio(p))
  const baseVista = esLiderProyecto ? proyectos : (tipoVista==='grupales' ? proyectosGrupales : misProyectos)

  // Orden: En proceso → Pendiente → Finalizada (al final); luego por fecha de entrega.
  const ORDEN_ESTADO = {'En proceso':0,'Pendiente':1,'Finalizada':3,'Cancelada':4}
  const ordenarProyectos = lista => lista.slice().sort((a,b)=>{
    const ea = ORDEN_ESTADO[a.estado] ?? 2, eb = ORDEN_ESTADO[b.estado] ?? 2
    if(ea!==eb) return ea-eb
    const fa = String(a.fechaEntrega||'9999'), fb = String(b.fechaEntrega||'9999')
    return fa.localeCompare(fb)
  })
  const proyFiltrados = ordenarProyectos(filtroEstado ? baseVista.filter(p=>p.estado===filtroEstado) : baseVista)
  const misSubtareasDe = p => (p.subtareas||[]).filter(s=>normalizarNombreResponsable(s.responsable)===normalizarNombreResponsable(personaActual))

  // FormProyecto movido afuera como componente global

  // ── DETALLE DE PROYECTO ──
  if(vista==='detalle'&&proyectoActivo) {
    const proy = proyectos.find(p=>p.id===proyectoActivo.id)||proyectoActivo
    // Subtareas ordenadas: En proceso → Pendiente → Finalizada; luego por fecha de entrega.
    const ORDEN_SUB = {'En proceso':0,'Pendiente':1,'Finalizada':3,'Cancelada':4}
    const subtareas = (proy.subtareas||[]).slice().sort((a,b)=>{
      const ea = ORDEN_SUB[a.estado] ?? 2, eb = ORDEN_SUB[b.estado] ?? 2
      if(ea!==eb) return ea-eb
      return String(a.fechaEntrega||'9999').localeCompare(String(b.fechaEntrega||'9999'))
    })
    const total = subtareas.length
    const finalizadas = subtareas.filter(s=>s.estado==='Finalizada').length
    const pct = total>0?Math.round(finalizadas/total*100):0
    const est = ESTADO_PROY[proy.estado]||ESTADO_PROY['Pendiente']
    return (
      <div style={{display:'flex',flexDirection:'column',gap:16}}>
        <div style={{display:'flex',alignItems:'center',gap:10}}>
          <button onClick={()=>setVista('lista')} style={{...S.btn('var(--bg3)','var(--text2)'),padding:'6px 12px',fontSize:12}}>← Volver</button>
          <span style={{fontWeight:700,fontSize:17,color:'var(--text)',flex:1}}>{proy.nombre}</span>
          <button onClick={()=>{setProyPadre(proy);setModalSubtarea(true)}} style={{...S.btn('var(--accent)','#fff'),fontSize:12}}>+ Subtarea</button>
          <button onClick={()=>setEditProyecto(proy)} style={{...S.btn('var(--accent-soft)','var(--accent2)'),padding:'6px 10px'}}><Edit2 size={14}/> Editar</button>
          <button onClick={()=>eliminarProy(proy.id)} style={{...S.btn('var(--red-soft)','var(--red)'),padding:'6px 10px'}}><Trash2 size={14}/></button>
        </div>
        <div style={{...S.card,padding:'18px 20px',display:'flex',flexDirection:'column',gap:12}}>
          <div style={{display:'flex',gap:10,flexWrap:'wrap',alignItems:'center'}}>
            <select value={proy.estado} onChange={e=>cambiarEstadoProy(proy.id,e.target.value)} style={{fontSize:12,padding:'4px 10px',borderRadius:7,border:'1px solid '+est.color,color:est.color,background:est.bg,fontWeight:600,cursor:'pointer',width:'auto'}}>
              {Object.keys(ESTADO_PROY).map(e=><option key={e}>{e}</option>)}
            </select>
            {proy.responsable&&<span style={{fontSize:12,background:'var(--bg3)',padding:'3px 10px',borderRadius:6,color:'var(--text2)'}}>👤 {proy.responsable}</span>}
            {proy.fechaEntrega&&<span style={{fontSize:12,color:'var(--text3)'}}>📅 Entrega: {proy.fechaEntrega}</span>}
            {(proy.areas||[]).map(a=><span key={a} style={{fontSize:11,background:'var(--accent-soft)',color:'var(--accent2)',padding:'2px 8px',borderRadius:5}}>{a}</span>)}
          </div>
          {proy.descripcion&&<p style={{fontSize:13,color:'var(--text2)',margin:0}}>{proy.descripcion}</p>}
          {proy.estado==='Finalizada'&&(()=>{const r=resumenProyecto(proy);return (
            <div style={{display:'grid',gridTemplateColumns:'repeat(3,minmax(0,1fr))',gap:8}}>
              <div style={{background:'var(--green-soft)',padding:'10px 12px',borderRadius:8,fontSize:12}}><strong>{r.dias}</strong><br/><span style={{color:'var(--text3)'}}>días para cerrar</span></div>
              <div style={{background:'var(--accent-soft)',padding:'10px 12px',borderRadius:8,fontSize:12}}><strong>{formatoTiempoTarea({tiempoMinutos:r.minutos})}</strong><br/><span style={{color:'var(--text3)'}}>tiempo trabajado</span></div>
              <div style={{background:'var(--bg3)',padding:'10px 12px',borderRadius:8,fontSize:12}}><strong>{r.total}</strong><br/><span style={{color:'var(--text3)'}}>subtareas realizadas</span></div>
            </div>
          )})()}
          {total>0&&(
            <div>
              <div style={{display:'flex',justifyContent:'space-between',fontSize:11,color:'var(--text3)',marginBottom:4}}>
                <span>Progreso</span><span>{finalizadas}/{total} subtareas · {pct}%</span>
              </div>
              <div style={{height:6,background:'var(--bg4)',borderRadius:3}}>
                <div style={{width:pct+'%',height:'100%',background:pct===100?'var(--green)':'var(--accent)',borderRadius:3,transition:'width 0.3s'}}/>
              </div>
            </div>
          )}
        </div>
        <div style={{display:'flex',background:'var(--bg3)',borderRadius:10,padding:3,alignSelf:'flex-start'}}>
          {[['gantt','📊 Gantt del proyecto'],['tarjetas','🗂️ Tarjetas y comentarios']].map(([id,l])=>(
            <button key={id} onClick={()=>setVistaDetalle(id)} style={{border:'none',cursor:'pointer',fontFamily:'var(--font)',fontSize:13,fontWeight:vistaDetalle===id?800:500,padding:'8px 16px',borderRadius:8,background:vistaDetalle===id?'#fff':'transparent',color:vistaDetalle===id?'var(--accent2)':'var(--text2)',boxShadow:vistaDetalle===id?'0 1px 4px rgba(30,16,64,.12)':'none'}}>{l}</button>
          ))}
        </div>
        {vistaDetalle==='gantt'&&<GanttProyecto proy={proy} personaActual={personaActual}
          onEditar={s=>setEditSubtarea({pid:proy.id,subtarea:proy.subtareas.find(x=>String(x.id)===String(s.id))||s})}
          onEstado={(s,e)=>cambiarEstadoSub(proy.id,s.id,e)}
          onNueva={()=>{setProyPadre(proy);setModalSubtarea(true)}}/>}
        {vistaDetalle==='tarjetas'&&subtareas.length===0&&(
          <div style={{...S.card,padding:36,textAlign:'center',color:'var(--text3)'}}>
            <div style={{fontSize:28,marginBottom:8}}>📋</div>
            <div>Sin subtareas aún — usa <strong>+ Subtarea</strong></div>
          </div>
        )}
        {vistaDetalle==='tarjetas'&&subtareas.length>0&&<SeccionesPorEstado items={subtareas} render={s=>(
          <TarjetaTarea key={s.id} t={s} autor={personaActual}
            origen={`👤 ${normalizarNombreResponsable(s.responsable)===normalizarNombreResponsable(personaActual)?'Yo':(s.responsable||'Sin responsable')}`}
            onEstado={e=>cambiarEstadoSub(proy.id,s.id,e)}
            onEditar={()=>setEditSubtarea({pid:proy.id,subtarea:s})}
            onEliminar={()=>{ if(window.confirm('¿Eliminar esta subtarea?')) eliminarSub(proy.id,s.id) }}
            onComentar={x=>comentarSub(proy.id,s,x)}/>
        )}/>}
        {cerrandoSubtarea&&<ModalTiempoTarea
          tarea={cerrandoSubtarea.subtarea}
          onClose={()=>setCerrandoSubtarea(null)}
          onConfirm={confirmarFinalizacionSubtarea}
          guardando={guardandoCierreSubtarea}
        />}
        {editProyecto&&<FormProyecto
          form={editProyecto}
          setForm={setEditProyecto}
          onSave={()=>guardarEdicionProyecto(editProyecto)}
          titulo="Editar proyecto"
          onClose={()=>{if(!guardandoEdicionProyecto)setEditProyecto(null)}}
          guardando={guardandoEdicionProyecto}
          textoGuardando="Guardando cambios..."
        />}
        {editSubtarea&&<FormProyecto
          form={editSubtarea.subtarea}
          setForm={f=>setEditSubtarea(prev=>({...prev,subtarea:typeof f==='function'?f(prev.subtarea):f}))}
          onSave={()=>guardarEdicionSubtarea(editSubtarea.subtarea)}
          titulo="Editar subtarea"
          onClose={()=>{if(!guardandoEdicionSubtarea)setEditSubtarea(null)}}
          guardando={guardandoEdicionSubtarea}
          textoGuardando="Guardando cambios..."
        />}
        {modalSubtarea&&<FormProyecto
          form={formS}
          setForm={setFormS}
          onSave={crearSubtarea}
          titulo="Nueva subtarea"
          onClose={()=>{ if(!guardandoSubtarea) setModalSubtarea(false) }}
          guardando={guardandoSubtarea}
          textoGuardando="Guardando subtarea..."
        />}
      </div>
    )
  }

  // ── LISTA ──
  return (
    <div style={{display:'flex',flexDirection:'column',gap:16}}>
      <div style={{display:'flex',alignItems:'center',justifyContent:'space-between',gap:10,flexWrap:'wrap'}}>
        <div>
          <h2 style={{fontSize:18,margin:0}}>Mi espacio de trabajo</h2>
          <div style={{fontSize:11,color:'var(--text3)',marginTop:3}}>
            {usuario?.rol==='lider'?'Vista consolidada del equipo':`Información visible únicamente para ${personaActual}`}
          </div>
        </div>
      </div>

      {/* Tabs de sección */}
      <div style={{display:'flex',gap:6,borderBottom:'2px solid var(--border)',paddingBottom:0}}>
        {[['proyectos','🗂️ Proyectos'],['scrum','🏃 Scrum'],['cronograma','📅 Cronograma del equipo'],['tareas','✅ Mis Tareas']].map(([id,label])=>(
          <button key={id} onClick={()=>setSeccion(id)} style={{padding:'8px 18px',fontSize:13,fontWeight:seccion===id?700:400,border:'none',background:'none',cursor:'pointer',color:seccion===id?'var(--accent2)':'var(--text2)',borderBottom:seccion===id?'2px solid var(--accent2)':'2px solid transparent',marginBottom:-2,fontFamily:'var(--font)'}}>
            {label}
          </button>
        ))}
      </div>

      {/* TAREAS PERSONALES */}
      {seccion==='tareas'&&<MisTareas data={data} setData={setData} usuario={usuario}/>}

      {/* SCRUM: sprints y tablero (todo el equipo) */}
      {seccion==='scrum'&&<ScrumProyectos proyectos={todosLosProyectos} editables={new Set(proyectos.map(p=>p.id))} personaActual={personaActual} esLider={esLiderProyecto}
        onEstado={cambiarEstadoSub}
        onCambiar={(pid,sid,cambios)=>{ const sub=proyectos.find(p=>p.id===pid)?.subtareas?.find(x=>String(x.id)===String(sid)); if(sub) aplicarEstadoSub(pid,sid,sub.estado||'Pendiente',null,cambios) }}/>}

      {/* CRONOGRAMA (todos ven todos los proyectos del equipo) */}
      {seccion==='cronograma'&&<CronogramaProyectos proyectos={todosLosProyectos} personaActual={personaActual}/>}

      {/* PROYECTOS */}
      {seccion==='proyectos'&&<>
      {/* Barra de herramientas */}
      <div style={{display:'flex',gap:10,alignItems:'center',flexWrap:'wrap'}}>
        {!esLiderProyecto&&(
          <div style={{display:'flex',background:'var(--bg3)',borderRadius:10,padding:3}}>
            {[['mios','Mis proyectos',misProyectos.length],['grupales','Proyectos grupales',proyectosGrupales.length]].map(([id,label,n])=>(
              <button key={id} onClick={()=>setTipoVista(id)} style={{border:'none',cursor:'pointer',fontFamily:'var(--font)',fontSize:12.5,fontWeight:tipoVista===id?700:500,padding:'7px 14px',borderRadius:8,background:tipoVista===id?'var(--bg2, #fff)':'transparent',color:tipoVista===id?'var(--accent2)':'var(--text2)',boxShadow:tipoVista===id?'0 1px 4px rgba(30,16,64,.12)':'none'}}>
                {label} <span style={{opacity:.6,fontWeight:500}}>{n}</span>
              </button>
            ))}
          </div>
        )}
        <select value={filtroEstado} onChange={e=>setFiltroEstado(e.target.value)} style={{fontSize:12,padding:'7px 10px',borderRadius:8,width:'auto',flex:'0 0 auto'}}>
          <option value="">Todos los estados</option>
          <option>En proceso</option>
          <option>Pendiente</option>
          <option>Finalizada</option>
        </select>
        <button onClick={()=>setModalProyecto(true)} style={{...S.btn('var(--accent)','#fff'),marginLeft:'auto'}}><PlusCircle size={15}/> Nuevo proyecto</button>
      </div>
      {!esLiderProyecto&&tipoVista==='grupales'&&(()=>{
        const vistasIds = new Set()
        const mias = proyectosGrupales.flatMap(p=>misSubtareasDe(p).map(s=>({...s,__pid:p.id,__proy:p.nombre})))
          .filter(s=>{ const k=String(s.id||s.nombre); if(vistasIds.has(k)) return false; vistasIds.add(k); return true })
        return (
          <>
            {mias.length>0&&(
              <div style={{background:'linear-gradient(180deg, #e0f2fe 0%, #f0f9ff 100%)',border:'1px solid #bae6fd',borderRadius:16,padding:'16px 16px 18px',display:'flex',flexDirection:'column',gap:12}}>
                <div style={{display:'flex',alignItems:'center',gap:10,flexWrap:'wrap'}}>
                  <span style={{fontSize:20}}>📌</span>
                  <div style={{flex:1}}>
                    <div style={{fontWeight:800,fontSize:15,color:'#0c4a6e'}}>Mis actividades en proyectos grupales</div>
                    <div style={{fontSize:12,color:'#0369a1'}}>Lo que te toca a ti. Cambia el estado o deja un avance aquí mismo.</div>
                  </div>
                  <span style={{fontSize:12,fontWeight:800,background:'#0284c7',color:'#fff',borderRadius:999,padding:'4px 12px'}}>{mias.filter(x=>!estaCerrada(x)).length} abiertas</span>
                </div>
                <SeccionesPorEstado items={mias} render={s=>(
                  <TarjetaTarea key={s.__pid+'_'+s.id} t={s} autor={personaActual}
                    origen={`🗂️ ${s.__proy}`}
                    onEstado={e=>cambiarEstadoSub(s.__pid,s.id,e)}
                    onComentar={x=>comentarSub(s.__pid,s,x)}/>
                )}/>
              </div>
            )}
            <div style={{fontSize:12,color:'var(--text3)',marginTop:mias.length?4:-6}}>{mias.length?'Proyectos completos donde participas:':'Proyectos de otras personas donde tienes actividades. Las tuyas aparecen resaltadas.'}</div>
          </>
        )
      })()}

      {proyFiltrados.length===0&&(
        <div style={{...S.card,padding:48,textAlign:'center',color:'var(--text3)'}}>
          <div style={{fontSize:32,marginBottom:10}}>🗂️</div>
          <div style={{fontWeight:600,fontSize:15,marginBottom:6}}>{tipoVista==='grupales'&&!esLiderProyecto?'No tienes actividades en proyectos de otros':'Sin proyectos aún'}</div>
          {!(tipoVista==='grupales'&&!esLiderProyecto)&&<div style={{fontSize:13}}>Crea tu primer proyecto con <strong>Nuevo proyecto</strong></div>}
        </div>
      )}

      {/* Secciones por estado: En proceso → Pendientes → Finalizados (plegados) */}
      {[
        ['En proceso','En proceso','#2457d6'],
        ['Pendiente','Pendientes','var(--yellow)'],
        ['_otros','Otros','var(--text3)'],
        ['Finalizada','Finalizados','var(--green)'],
      ].map(([clave,titulo,color])=>{
        const lista = proyFiltrados.filter(p=>clave==='_otros'
          ? !['En proceso','Pendiente','Finalizada'].includes(p.estado)
          : p.estado===clave)
        if(!lista.length) return null
        const plegable = clave==='Finalizada' && !filtroEstado
        const abierto = !plegable || verFinalizados
        return (
          <div key={clave} style={{display:'flex',flexDirection:'column',gap:10}}>
            <div onClick={plegable?()=>setVerFinalizados(v=>!v):undefined} style={{display:'flex',alignItems:'center',gap:8,cursor:plegable?'pointer':'default',userSelect:'none',marginTop:4}}>
              <span style={{width:8,height:8,borderRadius:'50%',background:color}}/>
              <span style={{fontSize:13,fontWeight:700,color:'var(--text)'}}>{titulo}</span>
              <span style={{fontSize:12,color:'var(--text3)'}}>{lista.length}</span>
              {plegable&&<span style={{fontSize:12,color:'var(--accent2)',fontWeight:600}}>{abierto?'Ocultar':'Mostrar'}</span>}
              <div style={{flex:1,height:1,background:'var(--border)'}}/>
            </div>
            {abierto&&(
              <div style={{display:'grid',gridTemplateColumns:'repeat(auto-fill,minmax(290px,1fr))',gap:12}}>
                {lista.map(p=>{
                  const est = ESTADO_PROY[p.estado]||ESTADO_PROY['Pendiente']
                  const subs = p.subtareas||[]
                  const fin = subs.filter(s=>s.estado==='Finalizada').length
                  const pct = subs.length>0?Math.round(fin/subs.length*100):(p.estado==='Finalizada'?100:0)
                  const cerrado = p.estado==='Finalizada'
                  const ORD={'En proceso':0,'Pendiente':1,'Finalizada':3,'Cancelada':4}
                  const esMiaAct = x => normalizarNombreResponsable(x.responsable)===normalizarNombreResponsable(personaActual)
                  // Primero las mías, luego por estado y fecha.
                  const actividades = subs.slice().sort((a,b)=>(esMiaAct(b)-esMiaAct(a))||((ORD[a.estado]??2)-(ORD[b.estado]??2))||String(a.fechaEntrega||'9999').localeCompare(String(b.fechaEntrega||'9999')))
                  const nMias = subs.filter(esMiaAct).length
                  const verActividades = !esLiderProyecto&&tipoVista==='grupales'
                  return (
                    <div key={p.id||p.nombre} onClick={()=>{setProyectoActivo(p);setVista('detalle')}}
                      style={{...S.card,padding:'14px 16px',cursor:'pointer',borderLeft:'3px solid '+est.color,display:'flex',flexDirection:'column',gap:9,opacity:cerrado?.85:1}}>
                      {/* Título + editar */}
                      <div style={{display:'flex',alignItems:'flex-start',gap:8}}>
                        <span style={{fontWeight:700,fontSize:14,color:'var(--text)',flex:1,lineHeight:1.3,display:'-webkit-box',WebkitLineClamp:2,WebkitBoxOrient:'vertical',overflow:'hidden'}}>{p.nombre}</span>
                        {!p._reconstruido&&<button title="Editar" onClick={e=>{e.stopPropagation();setEditProyecto(p)}} style={{border:'none',background:'transparent',cursor:'pointer',color:'var(--text3)',padding:2}}><Edit2 size={13}/></button>}
                      </div>
                      {/* Etiquetas: solo lo importante */}
                      <div style={{display:'flex',gap:6,flexWrap:'wrap',alignItems:'center'}}>
                        {!cerrado&&<BadgeVencimiento item={p}/>}
                        {cerrado&&<span style={{fontSize:10,fontWeight:700,padding:'3px 8px',borderRadius:999,background:'var(--green-soft)',color:'var(--green)'}}>✓ Finalizado</span>}
                        {p.prioridad==='Alta'&&<BadgePrioridad prioridad={p.prioridad}/>}
                      </div>
                      {/* Descripción (se oculta la automática) */}
                      {p.descripcion&&!p._reconstruido&&p.descripcion!=='Proyecto reconstruido desde subtareas asignadas'&&<p style={{margin:0,fontSize:12,color:'var(--text2)',lineHeight:1.45,display:'-webkit-box',WebkitLineClamp:2,WebkitBoxOrient:'vertical',overflow:'hidden'}}>{p.descripcion}</p>}
                      {/* Datos */}
                      <div style={{display:'flex',gap:12,flexWrap:'wrap',fontSize:11.5,color:'var(--text2)'}}>
                        {p.responsable&&<span style={{fontWeight:700,padding:'1px 8px',borderRadius:999,background:colorPersona(p.responsable).bg,color:colorPersona(p.responsable).c}}>{p.responsable}</span>}
                        {p.fechaEntrega&&<span>📅 {p.fechaEntrega}</span>}
                      </div>
                      {/* Progreso */}
                      {subs.length>0&&(
                        <div>
                          <div style={{display:'flex',justifyContent:'space-between',fontSize:10.5,color:'var(--text3)',marginBottom:4}}>
                            <span>{fin} de {subs.length} actividades</span><span style={{fontWeight:700}}>{pct}%</span>
                          </div>
                          <div style={{height:5,background:'var(--bg4)',borderRadius:3}}>
                            <div style={{width:pct+'%',height:'100%',background:pct===100?'var(--green)':'var(--accent)',borderRadius:3}}/>
                          </div>
                        </div>
                      )}
                      {/* Proyectos grupales: actividades de todos */}
                      {verActividades&&actividades.length>0&&(
                        <div style={{borderTop:'1px dashed var(--border2)',paddingTop:8,display:'flex',flexDirection:'column',gap:3}}>
                          <div style={{fontSize:10.5,fontWeight:800,color:'#0369a1',marginBottom:2}}>Tienes {nMias} de {actividades.length} actividades en este proyecto</div>
                          {actividades.slice(0,5).map(s=>{
                            const mia = normalizarNombreResponsable(s.responsable)===normalizarNombreResponsable(personaActual)
                            const c = s.estado==='Finalizada'?'var(--green)':s.estado==='En proceso'?'var(--accent2)':'var(--yellow)'
                            return (
                              <div key={s.id||s.nombre} style={{display:'flex',alignItems:'center',gap:7,fontSize:11.5,padding:'3px 6px',margin:'0 -6px',borderRadius:6,background:mia?'var(--accent-soft)':'transparent'}}>
                                <span style={{width:6,height:6,borderRadius:'50%',background:c,flexShrink:0}}/>
                                <span style={{flex:1,minWidth:0,overflow:'hidden',textOverflow:'ellipsis',whiteSpace:'nowrap',fontWeight:mia?700:400,color:'var(--text)',textDecoration:s.estado==='Finalizada'?'line-through':'none'}}>{s.nombre}</span>
                                <span style={{color:colorPersona(s.responsable).c,fontWeight:700,whiteSpace:'nowrap'}}>{mia?'Yo':(s.responsable||'—')}</span>
                              </div>
                            )
                          })}
                          {actividades.length>5&&<span style={{fontSize:11,color:'var(--text3)'}}>+{actividades.length-5} más · abre el proyecto para ver todas</span>}
                        </div>
                      )}
                      {/* Cierre en una línea */}
                      {cerrado&&(()=>{
                        const rp=resumenProyecto(p)
                        const partes=[rp.dias?`${rp.dias} día${rp.dias===1?'':'s'}`:'',rp.minutos?formatoTiempoTarea({tiempoMinutos:rp.minutos}):'',`${rp.personas.length} persona${rp.personas.length===1?'':'s'}`].filter(Boolean)
                        return <div style={{fontSize:11,color:'var(--green)'}}>Cierre: {partes.join(' · ')}</div>
                      })()}
                      {/* Pie */}
                      <div style={{marginTop:'auto',paddingTop:8,borderTop:'1px solid var(--border)',fontSize:10.5,color:'var(--text3)',display:'flex',justifyContent:'space-between',gap:8}}>
                        <span>{p.creadoPor?`Creado por ${nombreCreador(p.creadoPor)}`:'Proyecto de otra área'}</span><span>{p.fechaCreacion}</span>
                      </div>
                    </div>
                  )
                })}
              </div>
            )}
          </div>
        )
      })}
      {editProyecto&&<FormProyecto
        form={editProyecto}
        setForm={setEditProyecto}
        onSave={()=>guardarEdicionProyecto(editProyecto)}
        titulo="Editar proyecto"
        onClose={()=>{if(!guardandoEdicionProyecto)setEditProyecto(null)}}
        guardando={guardandoEdicionProyecto}
        textoGuardando="Guardando cambios..."
      />}
      {modalProyecto&&<FormProyecto
        form={formP}
        setForm={setFormP}
        onSave={crearProyecto}
        titulo="Nuevo proyecto"
        onClose={()=>{ if(!guardandoProyecto) setModalProyecto(false) }}
        guardando={guardandoProyecto}
        textoGuardando="Guardando proyecto..."
      />}
      </>}
    </div>
  )
}

// ═══════════════════════════════════════════════════════
// SISTEMA DE USUARIOS
// ═══════════════════════════════════════════════════════
const USUARIOS = [
  { id:'industria',    nombre:'Industria',          pass:'ind2026',   color:'#06b6d4', rol:'normal' },
  { id:'distribucion', nombre:'Distribución',        pass:'0000',      color:'#ec4899', rol:'normal' },
  { id:'zonas',        nombre:'Zonas Directas',      pass:'zon2026',   color:'#ff9f43', rol:'normal' },
  { id:'presupuesto',  nombre:'Presupuesto (Juan)',  pass:'pres2026',  color:'#a78bfa', rol:'presupuesto' },
  { id:'lider',        nombre:'Líder de Mercadeo',   pass:'lider2026', color:'#f59e0b', rol:'lider' },
  { id:'diseno',       nombre:'Diseño · Camilo',     pass:'dis2026x',  color:'#0d9488', rol:'colaborador' },
  { id:'julian',       nombre:'Comunicaciones · Brayan', pass:'jul2026', color:'#2457d6', rol:'colaborador' },
  { id:'mercadeoGeneral', nombre:'Mercadeo General',   pass:'merc2026',  color:'#a855f7', rol:'mercadeo' },
]
const AUTH_KEY = 'prolub_auth'
const getStorageKey = uid => 'tracker_v3_'+uid

function getSessionUser() {
  try {
    const s=localStorage.getItem(AUTH_KEY)
    if(!s) return null
    const u=JSON.parse(s)
    const actual=(typeof USUARIOS!=='undefined'?USUARIOS:[]).find(x=>x.id===u.id)
    return actual ? {...u,color:actual.color,nombre:actual.nombre} : u
  } catch { return null }
}

function hexToRgb(hex) {
  const r=parseInt(hex.slice(1,3),16), g=parseInt(hex.slice(3,5),16), b=parseInt(hex.slice(5,7),16)
  return r+','+g+','+b
}

function LoginScreen({ onLogin }) {
  const [selUser, setSelUser] = useState(null)
  const [pass, setPass] = useState('')
  const [error, setError] = useState('')

  const intentar = () => {
    if(!selUser) return
    const u = USUARIOS.find(u=>u.id===selUser)
    if(u.pass===pass) { localStorage.setItem(AUTH_KEY,JSON.stringify({id:u.id,nombre:u.nombre,rol:u.rol,color:u.color})); onLogin({id:u.id,nombre:u.nombre,rol:u.rol,color:u.color}) }
    else { setError('Contraseña incorrecta'); setTimeout(()=>setError(''),2000) }
  }

  return (
    <div style={{minHeight:'100vh',display:'flex',alignItems:'center',justifyContent:'center',background:'linear-gradient(135deg,#13203f 0%,#1c3a6e 50%,#13203f 100%)',padding:20}}>
      <div style={{width:'100%',maxWidth:420}}>
        <div style={{textAlign:'center',marginBottom:32}}>
          <div style={{width:74,height:74,borderRadius:20,overflow:'hidden',display:'flex',alignItems:'center',justifyContent:'center',margin:'0 auto 14px',boxShadow:'0 10px 30px rgba(168,85,247,.28)',background:'#fff'}}>
            <img src="/pwa-512x512.png" onError={e=>{e.currentTarget.onerror=null;e.currentTarget.src="/proli-mascota.png"}} alt="PROLI" style={{width:'100%',height:'100%',objectFit:'cover'}}/>
          </div>
          <h1 style={{fontSize:28,fontWeight:900,letterSpacing:'-0.04em',marginBottom:2,color:'#fff'}}>PROLI Marketing 360</h1>
          <div style={{fontSize:12,fontWeight:700,color:'#93c5fd',letterSpacing:'.02em',marginBottom:5}}>Prolub Marketing Intelligence</div>
          <p style={{fontSize:13,color:'rgba(255,255,255,.62)',margin:0}}>Toda la información. Decisiones que impulsan.</p>
        </div>
        <div style={{background:'rgba(255,255,255,0.97)',border:'1px solid rgba(255,255,255,0.2)',borderRadius:20,padding:32,display:'flex',flexDirection:'column',gap:16,boxShadow:'0 24px 64px rgba(0,0,0,0.4)'}}>
          <div>
            <label style={{fontSize:11,color:'var(--text2)',fontWeight:500,textTransform:'uppercase',letterSpacing:'0.05em',display:'block',marginBottom:10}}>Unidad de negocio</label>
            <div style={{display:'grid',gridTemplateColumns:'1fr 1fr',gap:8}}>
              {USUARIOS.map(u=>(
                <button key={u.id} onClick={()=>{setSelUser(u.id);setPass('');setError('')}}
                  style={{padding:'10px 14px',borderRadius:10,border:'2px solid '+(selUser===u.id?u.color:'var(--border2)'),background:selUser===u.id?'rgba('+hexToRgb(u.color)+',0.1)':'var(--bg3)',color:selUser===u.id?u.color:'var(--text2)',cursor:'pointer',fontSize:13,fontWeight:selUser===u.id?600:400,fontFamily:'var(--font)',textAlign:'left',transition:'all 0.15s'}}>
                  <div style={{display:'flex',alignItems:'center',gap:7}}>
                    <div style={{width:8,height:8,borderRadius:'50%',background:u.color,flexShrink:0}}/>
                    {u.nombre}
                  </div>
                </button>
              ))}
            </div>
          </div>
          {selUser&&(
            <div style={{display:'flex',flexDirection:'column',gap:10}}>
              <div>
                <label style={{fontSize:11,color:'var(--text2)',fontWeight:500,textTransform:'uppercase',letterSpacing:'0.05em',display:'block',marginBottom:6}}>Contraseña</label>
                <input type="password" value={pass} onChange={e=>setPass(e.target.value)} onKeyDown={e=>e.key==='Enter'&&intentar()} placeholder="Ingresa tu contraseña" autoFocus style={{width:'100%',padding:'10px 14px',fontSize:14,borderRadius:10}}/>
              </div>
              {error&&<div style={{fontSize:12,color:'var(--red)',textAlign:'center'}}>{error}</div>}
              <button onClick={intentar} style={{background:'var(--accent)',color:'#fff',border:'none',borderRadius:10,padding:'11px',fontSize:14,fontWeight:600,cursor:'pointer',fontFamily:'var(--font)'}}>Entrar →</button>
            </div>
          )}
        </div>
      </div>
    </div>
  )
}

// ═══════════════════════════════════════════════════════
// DASHBOARD CONSOLIDADO — LÍDER
// ═══════════════════════════════════════════════════════

function TareasEquipo({ asignadas, personales, mostrarPersonales=true, onRefresh }) {
  const [tipo,setTipo] = useState('asignadas')
  const [editando,setEditando] = useState(null)
  const [guardando,setGuardando] = useState(false)
  const lista = tipo==='asignadas'?asignadas:personales

  const guardar = async form => {
    if(!editando) return
    setGuardando(true)
    const actualizada = {...editando,...form}
    const tipoSheet = tipo==='asignadas'?'tareasAsignadas':'misTareas'
    try {
      await actualizarFilaSheets('distribucion',tipoSheet,actualizada)

      const uidAnterior = obtenerUidResponsable(editando.responsable)
      const uidNuevo = obtenerUidResponsable(actualizada.responsable)

      if(uidAnterior!=='distribucion' && uidAnterior!==uidNuevo) {
        await eliminarFilaSheets(uidAnterior,tipoSheet,actualizada.id)
      }
      if(uidNuevo!=='distribucion') {
        await actualizarFilaSheets(uidNuevo,tipoSheet,actualizada)
      }

      if(tipo==='asignadas' && normalizarNombreResponsable(editando.responsable)!==normalizarNombreResponsable(actualizada.responsable)) {
        const email = obtenerCorreoResponsable(actualizada.responsable)
        if(email) {
          await enviarViaJsonp(SHEETS_CONFIG.distribucion.url,{
            accion:'enviar_correo_tarea',
            destinatario:email,copia:EMAIL_LIDER_PROY,
            asignadoPor:actualizada.asignadoPor||NOMBRE_LIDER,
            responsable:actualizada.responsable,comercial:actualizada.responsable,
            tarea:actualizada.nombre,producto:actualizada.nombre,
            descripcion:actualizada.descripcion||'',notas:actualizada.descripcion||'',
            fechaLimite:actualizada.fechaLimite||'',mes:actualizada.fechaLimite||'',
            fecha:new Date().toLocaleDateString('es-CO')
          })
        }
      }
      setEditando(null)
      await onRefresh()
    } catch(e) {
      console.error(e)
      alert('No se pudo guardar la edición.')
    } finally {
      setGuardando(false)
    }
  }

  return (
    <div style={{display:'flex',flexDirection:'column',gap:14}}>
      <div style={{display:'flex',gap:8}}>
        <button onClick={()=>setTipo('asignadas')} style={S.btn(tipo==='asignadas'?'var(--accent)':'var(--bg3)',tipo==='asignadas'?'#fff':'var(--text2)')}>
          Asignadas · {asignadas.length}
        </button>
        {mostrarPersonales&&<button onClick={()=>setTipo('personales')} style={S.btn(tipo==='personales'?'var(--accent)':'var(--bg3)',tipo==='personales'?'#fff':'var(--text2)')}>
          Personales del equipo · {personales.length}
        </button>}
      </div>

      <div style={S.card}>
        <div style={{padding:12,display:'flex',flexDirection:'column',gap:8}}>
          {lista.length===0&&<div style={{padding:30,textAlign:'center',color:'var(--text3)'}}>No hay tareas registradas.</div>}
          {lista.map(t=>(
            <div key={t.id} style={{background:'var(--bg3)',border:'1px solid var(--border2)',borderRadius:10,padding:'11px 14px',display:'flex',gap:12,alignItems:'center'}}>
              <div style={{flex:1,minWidth:0}}>
                <div style={{fontWeight:700,fontSize:13}}>{t.nombre}</div>
                <div style={{fontSize:11,color:'var(--text3)',marginTop:4,display:'flex',gap:10,flexWrap:'wrap'}}>
                  <span>👤 {t.responsable||'Sin responsable'}</span>
                  {t.asignadoPor&&tipo==='asignadas'&&<span>✍️ Asignó: {t.asignadoPor}</span>}
                  {t.fechaLimite&&<span>📅 {String(t.fechaLimite).slice(0,10)}</span>}
                  <span>{t.estado||'Pendiente'}</span>
                  {Number(t.tiempoMinutos)>0&&<span>⏱️ {formatoTiempoTarea(t)}</span>}
                </div>
              </div>
              <button onClick={()=>setEditando(t)} style={{...S.btn('var(--accent-soft)','var(--accent2)'),padding:'5px 8px'}}><Edit2 size={12}/> Editar</button>
            </div>
          ))}
        </div>
      </div>

      {editando&&(
        <ModalEditarTarea
          tarea={editando}
          onClose={()=>setEditando(null)}
          onSave={guardar}
          guardando={guardando}
          permiteResponsable={tipo==='asignadas'}
          titulo={tipo==='asignadas'?'Editar tarea asignada':'Editar tarea personal'}
        />
      )}
    </div>
  )
}


function AsignarTareasEquipo({ usuario }) {
  const esLiderVista = usuario?.rol==='lider'
  const yo = nombrePersonaPorUsuario(usuario)
  const soyYo = n => normalizarNombreResponsable(n)===normalizarNombreResponsable(yo)
  const [tareasCentral,setTareasCentral] = useState({asignadas:[],personales:[]})
  const [modal,setModal] = useState(false)
  const [guardando,setGuardando] = useState(false)
  const [form,setForm] = useState({
    nombre:'',
    descripcion:'',
    responsable:'',
    areas:[],
    fechaLimite:'',
    estado:'Pendiente'
  })

  const refrescar = async () => {
    const fuentes = ['distribucion'] // todo está en el archivo central

    const dedupe = lista => {
      const mapa = new Map()
      lista.forEach(x=>{
        const key = String(x.id || `${x.nombre||''}_${x.responsable||''}_${x.fechaCreacion||''}`)
        const anterior = mapa.get(key)
        if(!anterior) mapa.set(key,x)
        else {
          // Preferir la versión que tenga cierre/tiempo actualizado.
          const score = y => (y.fechaFinalizacion?2:0) + (Number(y.tiempoMinutos||0)>0?2:0) + (y.estado==='Finalizada'?1:0)
          if(score(x)>=score(anterior)) mapa.set(key,x)
        }
      })
      return [...mapa.values()]
    }

    try {
      const resultados = await Promise.all(fuentes.map(uid=>cargarDesdeSheets(uid)))
      const validos = resultados.filter(Boolean)

      const asignadas = dedupe(validos.flatMap(d=>d.tareasAsignadas||[]))
      const personales = dedupe(validos.flatMap(d=>d.misTareas||[]))
      // El líder ve todo el equipo; los demás perfiles ven solo lo que ellos asignaron.
      setTareasCentral(esLiderVista
        ? {asignadas,personales}
        : {asignadas:asignadas.filter(t=>soyYo(t.asignadoPor)),personales:[]})
    } catch(e) {
      console.error('Error consolidando tareas del equipo:',e)
    }
  }

  useEffect(()=>{ refrescar() },[])

  const crear = async () => {
    if(guardando) return
    if(!form.nombre || !form.responsable) {
      alert('Completa el nombre y el responsable.')
      return
    }

    setGuardando(true)

    const nueva = {
      id:Date.now(),
      ...form,
      asignadoPor:yo,
      fechaCreacion:new Date().toLocaleString('es-CO'),
      fechaFinalizacion:'',
      tiempoValor:'',
      tiempoUnidad:'',
      tiempoMinutos:0,
    }

    const destinoUid = obtenerUidResponsable(nueva.responsable)

    try {
      // Copia central (archivo de Distribución).
      await insertarFilaSheets('distribucion','tareasAsignadas',nueva)

      // Copia en el archivo del responsable.
      if(destinoUid!=='distribucion') {
        await insertarFilaSheets(destinoUid,'tareasAsignadas',nueva)
      }

      // Correo al responsable.
      const email = obtenerCorreoResponsable(nueva.responsable)
      if(email) {
        await enviarViaJsonp(SHEETS_CONFIG.distribucion.url,{
          accion:'enviar_correo_tarea',
          destinatario:email,
          copia:EMAIL_LIDER_PROY,
          asignadoPor:nueva.asignadoPor,
          comercial:nueva.responsable,
          responsable:nueva.responsable,
          tarea:nueva.nombre,
          producto:nueva.nombre,
          notas:nueva.descripcion||'',
          descripcion:nueva.descripcion||'',
          fechaLimite:nueva.fechaLimite||'',
          mes:nueva.fechaLimite||'',
          fecha:new Date().toLocaleDateString('es-CO'),
          areas:(nueva.areas||[]).join(', '),
        })
      }

      await refrescar()
      setModal(false)
      setForm({nombre:'',descripcion:'',responsable:'',areas:[],fechaLimite:'',estado:'Pendiente'})
    } catch(e) {
      console.error(e)
      alert('No se pudo guardar la tarea.')
    } finally {
      setGuardando(false)
    }
  }

  return (
    <div style={{display:'flex',flexDirection:'column',gap:16}}>
      <div style={{display:'flex',justifyContent:'space-between',alignItems:'center',gap:12,flexWrap:'wrap'}}>
        <div>
          <h2 style={{fontSize:18,margin:0}}>{esLiderVista?'Asignar tareas al equipo':'Asignar tarea a un compañero'}</h2>
          <p style={{fontSize:12,color:'var(--text3)',margin:'4px 0 0'}}>
            {esLiderVista
              ? 'Asigna tareas y consulta el consolidado del equipo. El responsable recibe un correo.'
              : 'El responsable recibe un correo indicando que tú le asignaste la tarea. Aquí ves el avance de lo que asignaste.'}
          </p>
        </div>
        <div style={{display:'flex',gap:8}}>
          <button onClick={refrescar} style={S.btn('var(--bg3)','var(--text2)')}>↻ Actualizar</button>
          <button onClick={()=>setModal(true)} style={S.btn('var(--accent)','#fff')}><PlusCircle size={14}/> Nueva tarea</button>
        </div>
      </div>

      <div style={{display:'grid',gridTemplateColumns:'repeat(4,minmax(0,1fr))',gap:10}}>
        {(()=>{
          const todas=[...tareasCentral.asignadas,...tareasCentral.personales]
          const abiertas=todas.filter(t=>!['Finalizada','Cancelada','Listo'].includes(t.estado))
          const cerradas=todas.filter(t=>t.estado==='Finalizada'||t.estado==='Listo')
          const minutos=cerradas.reduce((s,t)=>s+(Number(t.tiempoMinutos)||0),0)
          const responsables=new Set(todas.map(t=>normalizarNombreResponsable(t.responsable)).filter(Boolean)).size
          return [
            ['📋','Tareas del equipo',todas.length,'var(--accent2)'],
            ['⏳','Abiertas',abiertas.length,'var(--yellow)'],
            ['✅','Finalizadas',cerradas.length,'var(--green)'],
            ['⏱️','Tiempo registrado',formatoTiempoTarea({tiempoMinutos:minutos}),'#0891b2'],
          ].map(([icon,label,value,color])=>(
            <div key={label} style={{...S.card,padding:'12px 14px',borderTop:'3px solid '+color}}>
              <div style={{fontSize:10,color:'var(--text3)',fontWeight:700,textTransform:'uppercase'}}>{icon} {label}</div>
              <div style={{fontSize:20,fontWeight:800,color,marginTop:5}}>{value}</div>
            </div>
          ))
        })()}
      </div>

      <TareasEquipo
        asignadas={tareasCentral.asignadas}
        personales={tareasCentral.personales}
        mostrarPersonales={esLiderVista}
        onRefresh={refrescar}
      />

      {modal&&(
        <Modal title="Asignar nueva tarea" onClose={()=>!guardando&&setModal(false)} wide>
          <div style={{display:'grid',gridTemplateColumns:'1fr 1fr',gap:14}}>
            <Field label="Nombre *" span>
              <input value={form.nombre} onChange={e=>setForm({...form,nombre:e.target.value})}/>
            </Field>
            <Field label="Descripción" span>
              <textarea rows={3} value={form.descripcion} onChange={e=>setForm({...form,descripcion:e.target.value})}/>
            </Field>
            <Field label="Responsable *">
              <select value={form.responsable} onChange={e=>setForm({...form,responsable:e.target.value})}>
                <option value="">Selecciona responsable...</option>
                {RESPONSABLES.filter(r=>esLiderVista||!soyYo(r)).map(r=><option key={r}>{r}</option>)}
              </select>
            </Field>
            <Field label="Fecha límite">
              <input type="date" value={form.fechaLimite} onChange={e=>setForm({...form,fechaLimite:e.target.value})}/>
            </Field>
            <Field label="Estado">
              <select value={form.estado} onChange={e=>setForm({...form,estado:e.target.value})}>
                {['Pendiente','En proceso'].map(s=><option key={s}>{s}</option>)}
              </select>
            </Field>
            <Field label="Áreas que intervienen" span>
              <div style={{display:'flex',gap:8,flexWrap:'wrap'}}>
                {AREAS.map(a=>(
                  <label key={a} style={{
                    fontSize:12,padding:'6px 10px',border:'1px solid var(--border2)',
                    borderRadius:7,cursor:'pointer',
                    background:form.areas.includes(a)?'var(--accent-soft)':'var(--bg3)'
                  }}>
                    <input
                      type="checkbox"
                      style={{display:'none'}}
                      checked={form.areas.includes(a)}
                      onChange={e=>setForm({
                        ...form,
                        areas:e.target.checked?[...form.areas,a]:form.areas.filter(x=>x!==a)
                      })}
                    />
                    {a}
                  </label>
                ))}
              </div>
            </Field>
          </div>

          <div style={{display:'flex',justifyContent:'flex-end',gap:8,marginTop:20}}>
            <button disabled={guardando} onClick={()=>setModal(false)} style={S.btn('var(--bg3)','var(--text2)')}>Cancelar</button>
            <button disabled={guardando} onClick={crear}
              style={S.btn(guardando?'var(--bg3)':'var(--accent)',guardando?'var(--text3)':'#fff')}>
              {guardando?'⏳ Guardando tarea...':'Asignar tarea'}
            </button>
          </div>
        </Modal>
      )}
    </div>
  )
}

function NotificacionesEquipo() {
  const [datos,setDatos] = useState({asignadas:[],personales:[],proyectos:[]})
  const [cargando,setCargando] = useState(true)

  const refrescar = async () => {
    setCargando(true)
    const d = await cargarDesdeSheets('distribucion')
    if(d) setDatos({asignadas:d.tareasAsignadas||[],personales:d.misTareas||[],proyectos:d.proyectos||[]})
    setCargando(false)
  }

  useEffect(()=>{ refrescar() },[])

  const subtareas = (datos.proyectos||[]).flatMap(p=>(p.subtareas||[]).map(s=>({...s,proyectoNombre:p.nombre})))
  const movimientos = [
    ...datos.asignadas.flatMap(t=>[
      {id:'a-crea-'+t.id,titulo:`${t.asignadoPor||NOMBRE_LIDER} asignó una tarea a ${t.responsable||'el equipo'}`,detalle:t.nombre||'Tarea',fecha:t.fechaCreacion||'',estado:'Asignada',finalizada:false},
      ...(t.estado==='Finalizada'?[{id:'a-fin-'+t.id,titulo:`${t.responsable||'El equipo'} finalizó una tarea`,detalle:t.nombre||'Tarea',fecha:t.fechaFinalizacion||'',estado:'Finalizada',finalizada:true}]:[])
    ]),
    ...datos.personales.flatMap(t=>[
      {id:'p-crea-'+t.id,titulo:`${t.responsable||'El equipo'} creó una tarea personal`,detalle:t.nombre||'Tarea personal',fecha:t.fechaCreacion||'',estado:'Creada',finalizada:false},
      ...(t.estado==='Finalizada'?[{id:'p-fin-'+t.id,titulo:`${t.responsable||'El equipo'} finalizó una tarea personal`,detalle:t.nombre||'Tarea personal',fecha:t.fechaFinalizacion||'',estado:'Finalizada',finalizada:true}]:[])
    ]),
    ...(datos.proyectos||[]).flatMap(p=>[
      {id:'pr-crea-'+p.id,titulo:`Proyecto asignado a ${p.responsable||'el equipo'}`,detalle:p.nombre||'Proyecto',fecha:p.fechaCreacion||'',estado:'Asignado',finalizada:false},
      ...(p.estado==='Finalizada'?[{id:'pr-fin-'+p.id,titulo:`${p.responsable||'El equipo'} cerró un proyecto`,detalle:p.nombre||'Proyecto',fecha:p.fechaFinalizacion||'',estado:'Finalizado',finalizada:true}]:[])
    ]),
    ...subtareas.flatMap(s=>[
      {id:'st-crea-'+s.id,titulo:`Subtarea asignada a ${s.responsable||'el equipo'}`,detalle:`${s.proyectoNombre||'Proyecto'} · ${s.nombre||'Subtarea'}`,fecha:s.fechaCreacion||'',estado:'Asignada',finalizada:false},
      ...(s.estado==='Finalizada'?[{id:'st-fin-'+s.id,titulo:`${s.responsable||'El equipo'} finalizó una subtarea`,detalle:`${s.proyectoNombre||'Proyecto'} · ${s.nombre||'Subtarea'}`,fecha:s.fechaFinalizacion||'',estado:'Finalizada',finalizada:true}]:[])
    ]),
  ].sort((a,b)=>String(b.fecha||'').localeCompare(String(a.fecha||'')))

  return (
    <div style={{display:'flex',flexDirection:'column',gap:16}}>
      <div style={{display:'flex',justifyContent:'space-between',alignItems:'center'}}>
        <div><h2 style={{fontSize:18,margin:0}}>Notificaciones del equipo</h2><p style={{fontSize:12,color:'var(--text3)',margin:'4px 0 0'}}>Asignaciones, proyectos, subtareas y cierres del equipo.</p></div>
        <button disabled={cargando} onClick={refrescar} style={S.btn('var(--bg3)','var(--text2)')}>{cargando?'⏳ Cargando...':'↻ Actualizar'}</button>
      </div>
      <div style={S.card}><div style={{padding:12,display:'flex',flexDirection:'column',gap:8}}>
        {!cargando&&movimientos.length===0&&<div style={{padding:35,textAlign:'center',color:'var(--text3)'}}>Aún no hay movimientos registrados.</div>}
        {movimientos.map(n=>(
          <div key={n.id} style={{display:'flex',gap:12,alignItems:'center',padding:'11px 12px',border:'1px solid var(--border2)',borderRadius:10,background:'var(--bg3)'}}>
            <div style={{width:34,height:34,borderRadius:10,display:'grid',placeItems:'center',background:n.finalizada?'var(--green-soft)':'var(--accent-soft)',color:n.finalizada?'var(--green)':'var(--accent2)',fontWeight:800}}>{n.finalizada?'✓':'!'}</div>
            <div style={{flex:1}}><div style={{fontSize:13,fontWeight:700}}>{n.titulo}</div><div style={{fontSize:12,color:'var(--text2)',marginTop:2}}>{n.detalle}</div></div>
            <div style={{textAlign:'right'}}><div style={{fontSize:11,fontWeight:700,color:n.finalizada?'var(--green)':'var(--orange)'}}>{n.estado}</div>{n.fecha&&<div style={{fontSize:10,color:'var(--text3)',marginTop:3}}>{String(n.fecha)}</div>}</div>
          </div>
        ))}
      </div></div>
    </div>
  )
}

function DashboardLider({ initialTab='equipo', hideTabs=false }) {
  const [tabLider, setTabLider] = useState(initialTab)
  const [filtroPersona, setFiltroPersona] = useState('')
  const [filtroUnidad, setFiltroUnidad] = useState('')
  const [filtroMes, setFiltroMes] = useState('')
  const [modalPendiente, setModalPendiente] = useState(false)
  const [guardandoPendiente, setGuardandoPendiente] = useState(false)
  const [tareasCentral, setTareasCentral] = useState({asignadas:[],personales:[],proyectos:[]})
  const [datosUnidadesSheets, setDatosUnidadesSheets] = useState([])
  const [cargandoDashboard, setCargandoDashboard] = useState(true)
  const [formPend, setFormPend] = useState({nombre:'',descripcion:'',responsable:'',areas:[],fechaLimite:'',estado:'Pendiente',prioridad:'Media'})

  const refrescarTareasCentral = async () => {
    const fuentes = ['distribucion'] // todo está en el archivo central

    const dedupe = lista => {
      const mapa = new Map()
      lista.forEach(x=>{
        const key = String(x.id || `${x.nombre||''}_${x.responsable||''}_${x.fechaCreacion||''}`)
        const anterior = mapa.get(key)
        if(!anterior) mapa.set(key,x)
        else {
          const score = y =>
            (y.fechaFinalizacion?2:0) +
            (Number(y.tiempoMinutos||y.tiempoTotalMinutos||0)>0?2:0) +
            ((y.subtareas||[]).length||0) +
            (y.estado==='Finalizada'?1:0)
          if(score(x)>=score(anterior)) mapa.set(key,x)
        }
      })
      return [...mapa.values()]
    }

    try {
      const resultados = await Promise.all(fuentes.map(uid=>cargarDesdeSheets(uid)))
      const validos = resultados.filter(Boolean)

      setTareasCentral({
        asignadas:dedupe(validos.flatMap(d=>d.tareasAsignadas||[])),
        personales:dedupe(validos.flatMap(d=>d.misTareas||[])),
        proyectos:dedupe(validos.flatMap(d=>d.proyectos||[])),
      })
    } catch(e) {
      console.error('Error consolidando productividad del equipo:',e)
    }
  }

  const cargarDashboardDesdeSheets = async () => {
    setCargandoDashboard(true)

    const unidadesDashboard = [
      {id:'industria', nombre:'Industria', color:'#06b6d4'},
      {id:'distribucion', nombre:'Distribución', color:'#3dd68c'},
      {id:'zonas', nombre:'Zonas Directas', color:'#ff9f43'},
      {id:'mercadeoGeneral', nombre:'Mercadeo General', color:'#a855f7'},
    ]

    try {
      const resultados = await Promise.all(
        unidadesDashboard.map(async u => {
          const d = await cargarDesdeSheets(u.id)

          if(d) {
            try {
              localStorage.setItem(getStorageKey(u.id), JSON.stringify(d))
            } catch {}

            return {...d,_id:u.id,_unidad:u.nombre,_color:u.color}
          }

          try {
            const local = localStorage.getItem(getStorageKey(u.id))
            if(local) return {...JSON.parse(local),_id:u.id,_unidad:u.nombre,_color:u.color}
          } catch {}

          return {
            inversiones:[],ventas:[],planes:[],presupuestos:[],
            pendientes:[],gastosPresupuesto:[],
            _id:u.id,_unidad:u.nombre,_color:u.color
          }
        })
      )

      setDatosUnidadesSheets(resultados)
    } catch(e) {
      console.error('Error cargando Dashboard del líder desde Sheets:', e)
    } finally {
      setCargandoDashboard(false)
    }
  }

  useEffect(()=>{
    refrescarTareasCentral()
    cargarDashboardDesdeSheets()
  },[])

  const unidades = [
    {id:'industria', nombre:'Industria'},
    {id:'distribucion', nombre:'Distribución'},
    {id:'zonas', nombre:'Zonas Directas'},
    {id:'mercadeoGeneral', nombre:'Mercadeo General'},
  ]

  const allData = datosUnidadesSheets

  const filtered = filtroUnidad ? allData.filter(d=>d._id===filtroUnidad) : allData
  const esVistaGeneral = !filtroUnidad
  const canalesComerciales = allData.filter(d=>['industria','distribucion','zonas'].includes(d._id))
  const mercadeoGeneralData = allData.find(d=>d._id==='mercadeoGeneral')

  // Mercadeo General es una fuente financiera transversal.
  // Su VENTAS representa la venta consolidada de los 3 canales y NO se suma
  // nuevamente encima de Industria + Distribución + Zonas Directas.
  const ventaMercadeoGeneral = (mercadeoGeneralData?.ventas||[])
    .filter(v=>!filtroMes||normMes(v.mes)===normMes(filtroMes))
    .reduce((s,v)=>s+(Number(v.ventaNeta)||0),0)
  const galonesMercadeoGeneral = (mercadeoGeneralData?.ventas||[])
    .filter(v=>!filtroMes||normMes(v.mes)===normMes(filtroMes))
    .reduce((s,v)=>s+(Number(v.galones)||0),0)

  const ventaTresCanales = canalesComerciales.reduce((s,d)=>s+(d.ventas||[])
    .filter(v=>!filtroMes||normMes(v.mes)===normMes(filtroMes))
    .reduce((ss,v)=>ss+(Number(v.ventaNeta)||0),0),0)
  const galonesTresCanales = canalesComerciales.reduce((s,d)=>s+(d.ventas||[])
    .filter(v=>!filtroMes||normMes(v.mes)===normMes(filtroMes))
    .reduce((ss,v)=>ss+(Number(v.galones)||0),0),0)

  const totalInv = filtered.reduce((s,d)=>s+(d.inversiones||[])
    .filter(i=>!filtroMes||normMes(i.mes)===normMes(filtroMes))
    .reduce((ss,i)=>ss+(Number(i.inversion)||0),0),0)

  const totalVenta = filtroUnidad==='mercadeoGeneral'
    ? ventaMercadeoGeneral
    : esVistaGeneral
      ? (ventaMercadeoGeneral>0 ? ventaMercadeoGeneral : ventaTresCanales)
      : filtered.reduce((s,d)=>s+(d.ventas||[])
          .filter(v=>!filtroMes||normMes(v.mes)===normMes(filtroMes))
          .reduce((ss,v)=>ss+(Number(v.ventaNeta)||0),0),0)

  const totalGalones = filtroUnidad==='mercadeoGeneral'
    ? galonesMercadeoGeneral
    : esVistaGeneral
      ? (galonesMercadeoGeneral>0 ? galonesMercadeoGeneral : galonesTresCanales)
      : filtered.reduce((s,d)=>s+(d.ventas||[])
          .filter(v=>!filtroMes||normMes(v.mes)===normMes(filtroMes))
          .reduce((ss,v)=>ss+(Number(v.galones)||0),0),0)

  const precioPromedioGalon = totalGalones>0 ? totalVenta/totalGalones : 0
  const totalPres = filtered.reduce((s,d)=>s+(d.presupuestos||[])
    .filter(p=>!filtroMes||normMes(p.mes)===normMes(filtroMes))
    .reduce((ss,p)=>ss+(Number(p.monto)||0),0),0)
  const totalGastos = filtered.reduce((s,d)=>s+(d.gastosPresupuesto||[])
    .filter(g=>!filtroMes||normMes(g.mes)===normMes(filtroMes))
    .reduce((ss,g)=>ss+(Number(g.valorFactura)||0),0),0)
  const disponiblePresupuesto = totalPres-totalGastos
  const roiPct = totalVenta>0?(totalInv/totalVenta)*100:0

  const porUnidad = filtered.map(d=>{
    const inv=(d.inversiones||[]).filter(i=>!filtroMes||normMes(i.mes)===normMes(filtroMes)).reduce((s,i)=>s+(Number(i.inversion)||0),0)
    const venta=(d.ventas||[]).filter(v=>!filtroMes||normMes(v.mes)===normMes(filtroMes)).reduce((s,v)=>s+(Number(v.ventaNeta)||0),0)
    const pres=(d.presupuestos||[]).filter(p=>!filtroMes||normMes(p.mes)===normMes(filtroMes)).reduce((s,p)=>s+(Number(p.monto)||0),0)
    const gastos=(d.gastosPresupuesto||[]).filter(g=>!filtroMes||normMes(g.mes)===normMes(filtroMes)).reduce((s,g)=>s+(Number(g.valorFactura)||0),0)
    return {
      unidad:d._unidad,color:d._color,id:d._id,inv,venta,pres,gastos,
      pctInv:venta>0?(inv/venta)*100:0,
      pctEjec:pres>0?(gastos/pres)*100:0,
      pendientes:d._id==='mercadeoGeneral' ? 0 : (d.pendientes||[]).filter(p=>p.estado!=='Listo'&&p.estado!=='Cancelado').length
    }
  })

  const porMesChart = MESES.map(m=>{
    const inv = filtered.reduce((s,d)=>s+(d.inversiones||[]).filter(i=>normMes(i.mes)===m).reduce((ss,i)=>ss+(Number(i.inversion)||0),0),0)
    const ventaMG = (mercadeoGeneralData?.ventas||[]).filter(v=>normMes(v.mes)===m).reduce((ss,v)=>ss+(Number(v.ventaNeta)||0),0)
    const ventaCanales = canalesComerciales.reduce((s,d)=>s+(d.ventas||[]).filter(v=>normMes(v.mes)===m).reduce((ss,v)=>ss+(Number(v.ventaNeta)||0),0),0)
    const venta = filtroUnidad==='mercadeoGeneral'
      ? ventaMG
      : esVistaGeneral
        ? (ventaMG>0 ? ventaMG : ventaCanales)
        : filtered.reduce((s,d)=>s+(d.ventas||[]).filter(v=>normMes(v.mes)===m).reduce((ss,v)=>ss+(Number(v.ventaNeta)||0),0),0)
    const gastos = filtered.reduce((s,d)=>s+(d.gastosPresupuesto||[]).filter(g=>normMes(g.mes)===m).reduce((ss,g)=>ss+(Number(g.valorFactura)||0),0),0)
    const presupuesto = filtered.reduce((s,d)=>s+(d.presupuestos||[]).filter(p=>normMes(p.mes)===m).reduce((ss,p)=>ss+(Number(p.monto)||0),0),0)
    return {name:m.slice(0,3),inv,venta,gastos,presupuesto}
  }).filter(m=>m.inv>0||m.venta>0||m.gastos>0||m.presupuesto>0)

  const inversionPorUnidad = porUnidad.filter(u=>u.inv>0)
  const totalInvVista = inversionPorUnidad.reduce((s,u)=>s+u.inv,0)

  const clientesMap = {}
  filtered.filter(d=>d._id!=='mercadeoGeneral').forEach(d=>{
    d.inversiones.filter(i=>!filtroMes||normMes(i.mes)===normMes(filtroMes)).forEach(i=>{
      const k = i.distribuidor; if(!k) return
      if(!clientesMap[k]) clientesMap[k]={nombre:k,inv:0,venta:0,unidad:d._unidad,color:d._color}
      clientesMap[k].inv += Number(i.inversion)||0
    })
    d.ventas.filter(v=>!filtroMes||normMes(v.mes)===normMes(filtroMes)).forEach(v=>{
      const k = v.distribuidor; if(!k) return
      if(!clientesMap[k]) clientesMap[k]={nombre:k,inv:0,venta:0,unidad:d._unidad,color:d._color}
      clientesMap[k].venta += Number(v.ventaNeta)||0
    })
  })
  const topClientes = Object.values(clientesMap).sort((a,b)=>b.inv-a.inv).slice(0,15)

  // ── Lectura gerencial adicional: inversión por cliente/unidad y Mercadeo General ──
  const clientesDetalleMap = {}
  allData.filter(d=>['industria','distribucion','zonas'].includes(d._id)).forEach(d=>{
    ;(d.inversiones||[]).filter(i=>!filtroMes||normMes(i.mes)===normMes(filtroMes)).forEach(i=>{
      const cliente = String(i.distribuidor||'').trim()
      if(!cliente) return
      const key = d._id+'__'+cliente
      if(!clientesDetalleMap[key]) clientesDetalleMap[key] = {
        cliente,
        unidad:d._unidad,
        unidadId:d._id,
        color:d._color,
        inversion:0,
        planes:{},
        conceptos:{},
      }
      const reg = clientesDetalleMap[key]
      reg.inversion += Number(i.inversion)||0
      const plan = String(i.tipoPlan||'Sin tipo').trim()
      const concepto = String(i.concepto||'Sin concepto').trim()
      reg.planes[plan] = (reg.planes[plan]||0) + (Number(i.inversion)||0)
      reg.conceptos[concepto] = (reg.conceptos[concepto]||0) + (Number(i.inversion)||0)
    })
  })
  const inversionClientesDetalle = Object.values(clientesDetalleMap)
    .filter(r=>!filtroUnidad || r.unidadId===filtroUnidad)
    .sort((a,b)=>b.inversion-a.inversion)

  const inversionCanalesTotal = inversionClientesDetalle.reduce((s,r)=>s+r.inversion,0)

  const resumenUnidadesClientes = ['industria','distribucion','zonas'].map(id=>{
    const info = allData.find(d=>d._id===id)
    const lista = inversionClientesDetalle.filter(r=>r.unidadId===id)
    return {
      id,
      unidad:info?._unidad||id,
      color:info?._color||'#999',
      inversion:lista.reduce((s,r)=>s+r.inversion,0),
      clientes:lista.length
    }
  }).filter(r=>r.inversion>0||r.clientes>0)

  const inversionesMG = (mercadeoGeneralData?.inversiones||[])
    .filter(i=>!filtroMes||normMes(i.mes)===normMes(filtroMes))

  const agruparMG = campo => {
    const mapa = {}
    inversionesMG.forEach(i=>{
      const key = String(i[campo]||'Sin clasificar').trim() || 'Sin clasificar'
      mapa[key] = (mapa[key]||0) + (Number(i.inversion)||0)
    })
    return Object.entries(mapa)
      .map(([nombre,valor])=>({nombre,valor}))
      .filter(x=>x.valor>0)
      .sort((a,b)=>b.valor-a.valor)
  }

  const mgPorConcepto = agruparMG('concepto')
  const mgPorTipo = agruparMG('tipoPlan')
  const totalInvMG = inversionesMG.reduce((s,i)=>s+(Number(i.inversion)||0),0)

  const todasActividades = filtered.flatMap(d=>d.pendientes.map(p=>({...p,_unidad:d._unidad,_color:d._color,_uid:d._id}))).sort((a,b)=>['Alta','Media','Baja'].indexOf(a.prioridad)-['Alta','Media','Baja'].indexOf(b.prioridad))
  const actFiltradas = todasActividades.filter(a=>!filtroUnidad||a._uid===filtroUnidad)

  const EMAILS_UNIDAD_LIDER = {
    industria:    'epabon@gulfcolombia.com',
    distribucion: 'msilva@prolub.com.co',
    zonas:        'msilva@prolub.com.co',
    diseno:       'aalvarado@gulfcolombia.com',
  }
  const SHEETS_URL_LIDER = 'https://script.google.com/macros/s/AKfycbxpXwPP9P6Ik_WTXvoUKCscTZz2lbAARt_NV-2UUY-4bzajnIpEUcigT0VUrLklbKWI/exec'

  const crearPendiente = async () => {
    if(guardandoPendiente) return
    if(!formPend.nombre||!formPend.responsable) return alert('Completa nombre y responsable.')
    setGuardandoPendiente(true)

    const nuevo = {
      id:Date.now(),...formPend,asignadoPor:NOMBRE_LIDER,
      fechaCreacion:new Date().toLocaleString('es-CO'),
      fechaFinalizacion:'',tiempoValor:'',tiempoUnidad:'',tiempoMinutos:0
    }
    const destinoUid = obtenerUidResponsable(nuevo.responsable)

    try {
      await insertarFilaSheets('distribucion','tareasAsignadas',nuevo)
      if(destinoUid!=='distribucion') await insertarFilaSheets(destinoUid,'tareasAsignadas',nuevo)

      const email = obtenerCorreoResponsable(nuevo.responsable)
      if(email) {
        await enviarViaJsonp(SHEETS_CONFIG.distribucion.url,{
          accion:'enviar_correo_tarea',
          destinatario:email,copia:EMAIL_LIDER_PROY,
          asignadoPor:nuevo.asignadoPor,
          comercial:nuevo.responsable,responsable:nuevo.responsable,
          tarea:nuevo.nombre,producto:nuevo.nombre,
          notas:nuevo.descripcion||'',descripcion:nuevo.descripcion||'',
          fechaLimite:nuevo.fechaLimite||'',mes:nuevo.fechaLimite||'',
          fecha:new Date().toLocaleDateString('es-CO'),
          areas:(nuevo.areas||[]).join(', '),
        })
      }

      await refrescarTareasCentral()
      setModalPendiente(false)
      setFormPend({nombre:'',descripcion:'',responsable:'',areas:[],fechaLimite:'',estado:'Pendiente',prioridad:'Media'})
    } catch(e) {
      console.error(e)
      alert('Error guardando la tarea: '+e.message)
    } finally { setGuardandoPendiente(false) }
  }

  const CT2 = ({active,payload,label}) => {
    if(!active||!payload?.length) return null
    return <div style={{background:'var(--bg3)',border:'1px solid var(--border2)',borderRadius:10,padding:'10px 14px',fontSize:12}}>
      <p style={{fontWeight:600,marginBottom:4}}>{label}</p>
      {payload.map((p,i)=><p key={i} style={{color:p.color}}>{p.name}: {cop(p.value)}</p>)}
    </div>
  }

  const TABS_L = [
    {id:'equipo',label:'Dashboard de tiempos'},
    {id:'dashboard',label:'Dashboard financiero'}
  ]

  const subtareasCentral = (tareasCentral.proyectos||[]).flatMap(p=>(p.subtareas||[]).map(s=>({...s,proyectoNombre:p.nombre,proyectoId:p.id})))
  const tareasMedibles = [
    ...tareasCentral.asignadas.map(t=>({...t,_tipo:'Tarea asignada'})),
    ...tareasCentral.personales.map(t=>({...t,_tipo:'Tarea personal'})),
    ...subtareasCentral.map(t=>({...t,_tipo:'Subtarea'})),
  ].filter(t=>t.estado==='Finalizada'&&Number(t.tiempoMinutos||0)>0)

  const proyectosFinalizados = (tareasCentral.proyectos||[]).filter(p=>p.estado==='Finalizada')
  const minutosProyectos = proyectosFinalizados.reduce((s,p)=>s+resumenProyecto(p).minutos,0)
  const promedioDiasProyecto = proyectosFinalizados.length
    ? proyectosFinalizados.reduce((s,p)=>s+resumenProyecto(p).dias,0)/proyectosFinalizados.length
    : 0

  const pendientesAsignadas = tareasCentral.asignadas.filter(t=>t.estado!=='Finalizada'&&t.estado!=='Cancelada')
  const proyectosPendientes = (tareasCentral.proyectos||[]).filter(p=>p.estado!=='Finalizada'&&p.estado!=='Cancelada')
  const subtareasPendientes = subtareasCentral.filter(s=>s.estado!=='Finalizada'&&s.estado!=='Cancelada')

  const coincidePersona = item => !filtroPersona || normalizarNombreResponsable(item.responsable)===normalizarNombreResponsable(filtroPersona)
  const pendientesAsignadasFiltradas = pendientesAsignadas.filter(coincidePersona)
  const proyectosPendientesFiltrados = proyectosPendientes.filter(coincidePersona)
  const subtareasPendientesFiltradas = subtareasPendientes.filter(coincidePersona)


  const hoyEquipo = new Date(); hoyEquipo.setHours(0,0,0,0)
  const todosPendientesEquipo = [...pendientesAsignadas,...proyectosPendientes,...subtareasPendientes]
  const vencidasEquipo = todosPendientesEquipo.filter(x=>estadoVencimiento(x).tipo==='vencida'||estadoVencimiento(x).tipo==='hoy')
  const vencenSemanaEquipo = todosPendientesEquipo.filter(x=>{
    const f=parseFechaFlexible(x.fechaLimite||x.fechaEntrega); if(!f) return false
    f.setHours(0,0,0,0); const d=Math.ceil((f-hoyEquipo)/86400000)
    return d>=0&&d<=7
  })
  const cargaEquipo = RESPONSABLES.map(nombre=>{
    const abiertas=todosPendientesEquipo.filter(x=>normalizarNombreResponsable(x.responsable)===normalizarNombreResponsable(nombre)).length
    return {nombre,abiertas,nivel:abiertas>=7?'Alta':abiertas>=4?'Media':'Normal'}
  })
  const personasAltaCarga = cargaEquipo.filter(x=>x.nivel==='Alta').length

  const metricasEquipo = RESPONSABLES.map(nombre=>{
    const cerradas=tareasMedibles.filter(t=>normalizarNombreResponsable(t.responsable)===normalizarNombreResponsable(nombre))
    const pendientes=todosPendientesEquipo.filter(t=>normalizarNombreResponsable(t.responsable)===normalizarNombreResponsable(nombre))
    const promedio=cerradas.length?cerradas.reduce((s,t)=>s+Number(t.tiempoMinutos||0),0)/cerradas.length:0
    const aTiempo=cerradas.filter(t=>{
      const fin=parseFechaFlexible(t.fechaFinalizacion), lim=parseFechaFlexible(t.fechaLimite||t.fechaEntrega)
      return fin&&lim&&fin<=lim
    }).length
    const conFecha=cerradas.filter(t=>parseFechaFlexible(t.fechaFinalizacion)&&parseFechaFlexible(t.fechaLimite||t.fechaEntrega)).length
    const cumplimiento=conFecha?Math.round(aTiempo/conFecha*100):0
    return {nombre,cerradas:cerradas.length,pendientes:pendientes.length,promedio,cumplimiento}
  })

  const exportarDashboardTiempos = () => {
    const wb=XLSX.utils.book_new()
    const resumen=metricasEquipo.map(m=>({
      Persona:m.nombre,'Cierres con tiempo':m.cerradas,'Pendientes actuales':m.pendientes,
      'Tiempo promedio (min)':Math.round(m.promedio),'Cumplimiento a tiempo %':m.cumplimiento
    }))
    XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet(resumen),'Equipo')
    XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet(todosPendientesEquipo.map(t=>({
      Tipo:t.proyectoNombre?'Subtarea':(t.subtareas?'Proyecto':'Tarea'),
      Nombre:t.nombre,Responsable:t.responsable,Prioridad:t.prioridad||'Media',
      Fecha:t.fechaLimite||t.fechaEntrega||'',Estado:t.estado,
      Vencimiento:estadoVencimiento(t).label
    }))),'Pendientes')
    XLSX.writeFile(wb,`Reporte_equipo_${new Date().toISOString().slice(0,10)}.xlsx`)
  }
  const exportarDashboardPDF = () => window.print()

  const resumenTiempos = RESPONSABLES.map(nombre=>{
    const lista = tareasMedibles.filter(t=>normalizarNombreResponsable(t.responsable)===normalizarNombreResponsable(nombre))
    const promedio = lista.length?lista.reduce((s,t)=>s+Number(t.tiempoMinutos||0),0)/lista.length:0
    const asignadas = lista.filter(t=>t._tipo==='Tarea asignada').length
    const personales = lista.filter(t=>t._tipo==='Tarea personal').length
    const subtareas = lista.filter(t=>t._tipo==='Subtarea').length
    return {nombre,cerradas:lista.length,promedio,asignadas,personales,subtareas}
  }).filter(r=>r.cerradas>0)

  return (
    <div style={{display:'flex',flexDirection:'column',gap:20}}>
      <div style={{display:'flex',gap:8,alignItems:'center',flexWrap:'wrap'}}>
        {!hideTabs&&(
          <div style={{display:'flex',gap:4,background:'var(--bg2)',border:'1px solid var(--border)',borderRadius:10,padding:4}}>
            {TABS_L.map(t=>(
              <button key={t.id} onClick={()=>setTabLider(t.id)}
                style={{...S.btn(tabLider===t.id?'var(--accent)':'transparent',tabLider===t.id?'#fff':'var(--text2)'),padding:'6px 16px',fontSize:12,borderRadius:7}}>
                {t.label}
              </button>
            ))}
          </div>
        )}
        {(tabLider==='dashboard'||tabLider==='clientes'||tabLider==='presupuesto')&&(
          <>
            <select value={filtroUnidad} onChange={e=>setFiltroUnidad(e.target.value)} style={{width:190}}>
              <option value="">Todas las unidades</option>
              {unidades.map(u=><option key={u.id} value={u.id}>{u.nombre}</option>)}
            </select>
            <select value={filtroMes} onChange={e=>setFiltroMes(e.target.value)} style={{width:140}}>
              <option value="">Todos los meses</option>
              {MESES.map(m=><option key={m}>{m}</option>)}
            </select>
            {(filtroUnidad||filtroMes)&&<button onClick={()=>{setFiltroUnidad('');setFiltroMes('')}} style={{...S.btn('var(--bg3)','var(--text2)'),padding:'5px 10px',fontSize:12}}>✕</button>}
          </>
        )}
        {(tabLider==='equipo'||tabLider==='tiempos'||tabLider==='pendientesEquipo')&&(
          <>
            <span style={{fontSize:11,color:'var(--text3)',fontWeight:600}}>Filtrar por persona:</span>
            <select value={filtroPersona} onChange={e=>setFiltroPersona(e.target.value)} style={{width:190}}>
              <option value="">Todo el equipo</option>
              {RESPONSABLES.map(r=><option key={r} value={r}>{r}</option>)}
            </select>
            {filtroPersona&&<button onClick={()=>setFiltroPersona('')} style={{...S.btn('var(--bg3)','var(--text2)'),padding:'5px 10px',fontSize:12}}>✕</button>}
          </>
        )}
        
      </div>

      {(tabLider==='dashboard'||tabLider==='clientes'||tabLider==='presupuesto')&&cargandoDashboard&&datosUnidadesSheets.length===0&&(
        <div style={{...S.card,padding:'12px 16px',fontSize:12,color:'var(--text2)'}}>
          ⏳ Cargando información financiera de Google Sheets...
        </div>
      )}

      {tabLider==='dashboard'&&(
        <div style={{display:'flex',flexDirection:'column',gap:14}}>
          <div>
            <h2 style={{fontSize:20,margin:0}}>Dashboard financiero de Mercadeo</h2>
            <p style={{fontSize:12,color:'var(--text3)',margin:'4px 0 0'}}>
              Vista gerencial de inversión, venta consolidada, presupuesto y ejecución. Mercadeo General se integra sin duplicar la venta de los tres canales.
            </p>
          </div>

          <div style={{display:'flex',gap:8,flexWrap:'wrap',alignItems:'center'}}>
            {[
              {id:'',nombre:'Todas las unidades',emoji:'✨'},
              {id:'industria',nombre:'Industria',emoji:'🏭'},
              {id:'distribucion',nombre:'Distribución',emoji:'🛒'},
              {id:'zonas',nombre:'Zonas Directas',emoji:'📍'},
              {id:'mercadeoGeneral',nombre:'Mercadeo General',emoji:'📣'},
            ].map(u=>(
              <button key={u.id||'all'} onClick={()=>setFiltroUnidad(u.id)}
                style={{
                  ...S.btn(filtroUnidad===u.id?'var(--accent)':'var(--bg2)',filtroUnidad===u.id?'#fff':'var(--text2)'),
                  border:'1px solid '+(filtroUnidad===u.id?'transparent':'var(--border)'),
                  padding:'7px 12px',fontSize:11,borderRadius:18,
                  boxShadow:filtroUnidad===u.id?'0 5px 14px rgba(108,63,196,.18)':'none'
                }}>
                <span>{u.emoji}</span> {u.nombre}
              </button>
            ))}
          </div>

          <div style={{display:'grid',gridTemplateColumns:'repeat(auto-fit,minmax(190px,1fr))',gap:12,overflow:'visible'}}>
          <KpiCard icon={ShoppingCart} label={esVistaGeneral?'Venta consolidada':'Venta neta'} value={cop(totalVenta)} sub={esVistaGeneral?(ventaMercadeoGeneral>0?'Referencia cargada en Mercadeo General':'Suma automática de los 3 canales'):(filtroUnidad==='mercadeoGeneral'?'Venta consolidada de referencia':'Unidad seleccionada')} accent="var(--green)"/>
          <KpiCard icon={TrendingUp} label="Inversión total Mercadeo" value={cop(totalInv)} sub={filtroMes||'Acumulado'} accent="var(--accent2)"/>
          <KpiCard icon={BarChart2} label="% Mercadeo / Venta" value={roiPct.toFixed(1)+'%'} sub="Peso de la inversión sobre la venta" accent={roiPct>15?'var(--red)':roiPct>10?'var(--yellow)':'var(--green)'}/>
          <KpiCard icon={DollarSign} label="Presupuesto" value={cop(totalPres)} sub={totalPres>0?((totalGastos/totalPres)*100).toFixed(1)+'% ejecutado':'Sin presupuesto'}/>
          <KpiCard icon={DollarSign} label="Gastado" value={cop(totalGastos)} accent={totalGastos>totalPres&&totalPres>0?'var(--red)':'var(--text)'}/>
          <KpiCard icon={DollarSign} label="Disponible" value={cop(disponiblePresupuesto)} sub={disponiblePresupuesto<0?'Presupuesto excedido':'Saldo por ejecutar'} accent={disponiblePresupuesto<0?'var(--red)':'var(--green)'}/>
          <KpiCard icon={ShoppingCart} label="Galones consolidados" value={num(totalGalones)} accent="var(--accent2)"/>
          <KpiCard icon={DollarSign} label="Precio prom./galón" value={precioPromedioGalon?cop(precioPromedioGalon):'—'} accent="var(--green)"/>
          </div>
        </div>
      )}

      {tabLider==='dashboard'&&(
        <div style={{display:'flex',flexDirection:'column',gap:16}}>
          <div style={{display:'grid',gridTemplateColumns:'repeat(4,minmax(0,1fr))',gap:10}}>
            {(()=>{
              const unidadTop=[...porUnidad].sort((a,b)=>b.inv-a.inv)[0]
              const clienteTop=topClientes[0]
              const ejecPct=totalPres>0?(totalGastos/totalPres)*100:0
              const top3Inv=topClientes.slice(0,3).reduce((s,c)=>s+c.inv,0)
              const concentracion=totalInv>0?(top3Inv/totalInv)*100:0
              const cards=[
                {icon:'🏆',titulo:'Unidad líder',valor:unidadTop?.unidad||'—',sub:unidadTop?`${cop(unidadTop.inv)} invertidos`:'Sin datos',color:'var(--accent2)'},
                {icon:'🎯',titulo:'Cliente con mayor inversión',valor:clienteTop?.nombre||'—',sub:clienteTop?`${cop(clienteTop.inv)}`:'Sin datos',color:'var(--green)'},
                {icon:'💰',titulo:'Ejecución presupuesto',valor:totalPres?ejecPct.toFixed(1)+'%':'—',sub:totalPres?`${cop(disponiblePresupuesto)} disponibles`:'Sin presupuesto',color:ejecPct>100?'var(--red)':'var(--orange)'},
                {icon:'📊',titulo:'Concentración Top 3',valor:topClientes.length?concentracion.toFixed(1)+'%':'—',sub:'Peso de los 3 clientes principales',color:'#0891b2'},
              ]
              return cards.map(c=>(
                <div key={c.titulo} style={{...S.card,padding:'13px 15px',borderTop:'3px solid '+c.color}}>
                  <div style={{display:'flex',justifyContent:'space-between',gap:8,alignItems:'center'}}>
                    <span style={{fontSize:10,fontWeight:700,color:'var(--text3)',textTransform:'uppercase',letterSpacing:'.04em'}}>{c.titulo}</span>
                    <span style={{fontSize:16}}>{c.icon}</span>
                  </div>
                  <div style={{fontSize:15,fontWeight:800,color:c.color,marginTop:7,whiteSpace:'nowrap',overflow:'hidden',textOverflow:'ellipsis'}}>{c.valor}</div>
                  <div style={{fontSize:10,color:'var(--text3)',marginTop:4,whiteSpace:'nowrap',overflow:'hidden',textOverflow:'ellipsis'}}>{c.sub}</div>
                </div>
              ))
            })()}
          </div>

          <div style={{display:'grid',gridTemplateColumns:'1.4fr 1fr',gap:16}}>
            <div style={{...S.card,padding:20}}>
              <h4 style={{fontSize:11,fontWeight:600,color:'var(--text2)',textTransform:'uppercase',letterSpacing:'0.05em',marginBottom:14}}>Venta consolidada vs inversión y presupuesto por mes</h4>
              <ResponsiveContainer width="100%" height={200}>
                <BarChart data={porMesChart} barGap={3}>
                  <XAxis dataKey="name" tick={{fill:'var(--text3)',fontSize:11}} axisLine={false} tickLine={false}/>
                  <YAxis tickFormatter={v=>(v/1000000).toFixed(0)+'M'} tick={{fill:'var(--text3)',fontSize:10}} axisLine={false} tickLine={false}/>
                  <Tooltip content={<CT2/>}/>
                  <Bar dataKey="venta" name="Venta neta" fill="var(--green)" radius={[4,4,0,0]} opacity={0.7}/>
                  <Bar dataKey="inv" name="Inversión" fill="var(--accent)" radius={[4,4,0,0]}/>
                  <Bar dataKey="gastos" name="Gastos presup." fill="var(--orange)" radius={[4,4,0,0]}/>
                  <Bar dataKey="presupuesto" name="Presupuesto" fill="var(--bg4)" radius={[4,4,0,0]}/>
                </BarChart>
              </ResponsiveContainer>
            </div>
            <div style={{...S.card,padding:20}}>
              <div style={{display:'flex',alignItems:'flex-start',justifyContent:'space-between',gap:10,marginBottom:15}}>
                <div>
                  <h4 style={{fontSize:11,fontWeight:700,color:'var(--text2)',textTransform:'uppercase',letterSpacing:'0.05em',margin:0}}>Inversión por unidad</h4>
                  <div style={{fontSize:10,color:'var(--text3)',marginTop:4}}>Participación de cada frente en la inversión seleccionada</div>
                </div>
                <span style={{fontSize:10,color:'var(--accent2)',fontWeight:700}}>{cop(totalInvVista)}</span>
              </div>

              <div style={{display:'flex',flexDirection:'column',gap:13}}>
                {[...inversionPorUnidad].sort((a,b)=>b.inv-a.inv).map((u,i)=>{
                  const pct=totalInvVista>0?(u.inv/totalInvVista)*100:0
                  return (
                    <button key={u.id} onClick={()=>setFiltroUnidad(u.id)}
                      style={{background:'transparent',border:'none',padding:0,cursor:'pointer',textAlign:'left',fontFamily:'var(--font)'}}>
                      <div style={{display:'flex',justifyContent:'space-between',gap:10,alignItems:'center',marginBottom:5}}>
                        <div style={{display:'flex',alignItems:'center',gap:7}}>
                          <span style={{width:22,height:22,borderRadius:7,background:u.color,color:'#fff',display:'flex',alignItems:'center',justifyContent:'center',fontSize:10,fontWeight:800}}>{i+1}</span>
                          <span style={{fontSize:11,fontWeight:700,color:'var(--text)'}}>{u.unidad}</span>
                        </div>
                        <div style={{textAlign:'right'}}>
                          <span style={{fontSize:11,fontWeight:800,color:'var(--text)'}}>{cop(u.inv)}</span>
                          <span style={{fontSize:10,color:'var(--text3)',marginLeft:7}}>{pct.toFixed(1)}%</span>
                        </div>
                      </div>
                      <div style={{height:8,background:'var(--bg4)',borderRadius:8,overflow:'hidden'}}>
                        <div style={{height:'100%',width:Math.min(pct,100)+'%',background:u.color,borderRadius:8,transition:'width .35s ease'}}/>
                      </div>
                    </button>
                  )
                })}
                {inversionPorUnidad.length===0&&<div style={{padding:34,textAlign:'center',fontSize:12,color:'var(--text3)'}}>Sin inversión para el filtro seleccionado.</div>}
              </div>
            </div>
          </div>
          <div style={{display:'grid',gridTemplateColumns:'repeat(auto-fit,minmax(180px,1fr))',gap:12}}>
            {inversionPorUnidad.map(u=>(
              <div key={u.id} onClick={()=>setFiltroUnidad(filtroUnidad===u.id?'':u.id)}
                style={{...S.card,padding:16,cursor:'pointer',borderTop:'4px solid '+u.color,background:filtroUnidad===u.id?'rgba(108,99,255,0.06)':'var(--bg2)'}}>
                <div style={{display:'flex',alignItems:'center',justifyContent:'space-between',gap:8}}>
                  <div style={{fontSize:12,fontWeight:700}}>{u.unidad}</div>
                  <div style={{width:9,height:9,borderRadius:'50%',background:u.color}}/>
                </div>
                <div style={{fontSize:20,fontWeight:800,fontFamily:'var(--mono)',marginTop:8}}>{cop(u.inv)}</div>
                <div style={{fontSize:11,color:'var(--text3)',marginTop:4}}>
                  {totalInvVista>0?((u.inv/totalInvVista)*100).toFixed(1):0}% de la inversión total
                </div>
                <div style={{height:5,background:'var(--bg4)',borderRadius:4,marginTop:9,overflow:'hidden'}}>
                  <div style={{height:'100%',width:(totalInvVista>0?Math.min((u.inv/totalInvVista)*100,100):0)+'%',background:u.color,borderRadius:4}}/>
                </div>
              </div>
            ))}
          </div>

          <div style={S.card}>
            <div style={{padding:'12px 18px',borderBottom:'1px solid var(--border)'}}><h4 style={{fontSize:11,fontWeight:600,color:'var(--text2)',textTransform:'uppercase',letterSpacing:'0.05em'}}>Resumen por unidad de negocio</h4></div>
            <table style={{width:'100%',borderCollapse:'collapse'}}>
              <thead><tr>{['Unidad','Inversión','Venta Neta','% Inv/Venta','Presupuesto','Gastado','% Ejec.','Pendientes'].map(h=><th key={h} style={S.th}>{h}</th>)}</tr></thead>
              <tbody>
                {porUnidad.map((u,i)=>(
                  <tr key={i} onClick={()=>setFiltroUnidad(filtroUnidad===u.id?'':u.id)} style={{cursor:'pointer',background:filtroUnidad===u.id?'rgba(108,99,255,0.06)':'transparent'}}>
                    <td style={{...S.td,fontWeight:600}}><div style={{display:'flex',alignItems:'center',gap:8}}><div style={{width:10,height:10,borderRadius:'50%',background:u.color}}/>{u.unidad}</div></td>
                    <td style={{...S.td,fontFamily:'var(--mono)'}}>{cop(u.inv)}</td>
                    <td style={{...S.td,fontFamily:'var(--mono)',color:'var(--green)'}}>{u.id==='mercadeoGeneral'?(u.venta>0?cop(u.venta)+' *':'—'):cop(u.venta)}</td>
                    <td style={{...S.td,fontFamily:'var(--mono)',fontWeight:600,color:u.pctInv>15?'var(--red)':u.pctInv>10?'var(--yellow)':'var(--green)'}}>{u.venta>0?u.pctInv.toFixed(1)+'%':'—'}</td>
                    <td style={{...S.td,fontFamily:'var(--mono)',color:'var(--text2)'}}>{cop(u.pres)}</td>
                    <td style={{...S.td,fontFamily:'var(--mono)'}}>{cop(u.gastos)}</td>
                    <td style={{...S.td,fontFamily:'var(--mono)',fontWeight:600,color:u.pctEjec>100?'var(--red)':u.pctEjec>80?'var(--yellow)':'var(--green)'}}>{u.pres>0?u.pctEjec.toFixed(1)+'%':'—'}</td>
                    <td style={{...S.td,textAlign:'center'}}>{u.pendientes>0?<span style={{background:'var(--yellow-soft)',color:'var(--yellow)',padding:'2px 8px',borderRadius:6,fontSize:12,fontWeight:600}}>{u.pendientes}</span>:'—'}</td>
                  </tr>
                ))}
                <tr style={{borderTop:'2px solid var(--border2)',background:'var(--bg3)'}}>
                  <td style={{...S.td,fontWeight:700}}>TOTAL</td>
                  <td style={{...S.td,fontFamily:'var(--mono)',fontWeight:700,color:'var(--accent2)'}}>{cop(totalInv)}</td>
                  <td style={{...S.td,fontFamily:'var(--mono)',fontWeight:700,color:'var(--green)'}}>{cop(totalVenta)}</td>
                  <td style={{...S.td,fontFamily:'var(--mono)',fontWeight:700}}>{roiPct.toFixed(1)}%</td>
                  <td style={{...S.td,fontFamily:'var(--mono)',fontWeight:700}}>{cop(totalPres)}</td>
                  <td style={{...S.td,fontFamily:'var(--mono)',fontWeight:700,color:totalGastos>totalPres?'var(--red)':'var(--text)'}}>{cop(totalGastos)}</td>
                  <td style={{...S.td,fontFamily:'var(--mono)',fontWeight:700}}>{totalPres>0?((totalGastos/totalPres)*100).toFixed(1)+'%':'—'}</td>
                  <td style={S.td}/>
                </tr>
              </tbody>
            </table>
            {porUnidad.some(u=>u.id==='mercadeoGeneral'&&u.venta>0)&&(
              <div style={{padding:'9px 18px',fontSize:10,color:'var(--text3)',borderTop:'1px solid var(--border)'}}>
                * La venta de Mercadeo General es una referencia consolidada de Industria + Distribución + Zonas Directas. En el total general se usa una sola vez para evitar duplicidades.
              </div>
            )}
          </div>

          {/* ── INVERSIÓN POR CLIENTE Y UNIDAD ── */}
          <div style={{display:'grid',gridTemplateColumns:'1.15fr 0.85fr',gap:16}}>
            <div style={S.card}>
              <div style={{padding:'14px 18px',borderBottom:'1px solid var(--border)',display:'flex',justifyContent:'space-between',gap:12,alignItems:'center',flexWrap:'wrap'}}>
                <div>
                  <h4 style={{fontSize:12,fontWeight:800,margin:0}}>Inversión por cliente</h4>
                  <div style={{fontSize:11,color:'var(--text3)',marginTop:3}}>Top clientes de Industria, Distribución y Zonas Directas · incluye los planes que concentran la inversión.</div>
                </div>
                <span style={{fontSize:11,color:'var(--text3)'}}>{inversionClientesDetalle.length} clientes</span>
              </div>
              <div style={{overflowX:'auto'}}>
                <table style={{width:'100%',borderCollapse:'collapse',minWidth:760}}>
                  <thead><tr>{['Cliente','Unidad','Inversión','Plan principal','Concepto principal','% canales'].map(h=><th key={h} style={S.th}>{h}</th>)}</tr></thead>
                  <tbody>
                    {inversionClientesDetalle.slice(0,15).map((r,i)=>{
                      const planPrincipal = Object.entries(r.planes).sort((a,b)=>b[1]-a[1])[0]?.[0] || '—'
                      const conceptoPrincipal = Object.entries(r.conceptos).sort((a,b)=>b[1]-a[1])[0]?.[0] || '—'
                      const pct = inversionCanalesTotal>0?(r.inversion/inversionCanalesTotal)*100:0
                      return <tr key={r.unidadId+'-'+r.cliente}>
                        <td style={{...S.td,fontWeight:700}}>{r.cliente}</td>
                        <td style={S.td}>
                          <div style={{display:'flex',alignItems:'center',gap:6}}>
                            <div style={{width:8,height:8,borderRadius:'50%',background:r.color}}/>
                            <span>{r.unidad}</span>
                          </div>
                        </td>
                        <td style={{...S.td,fontFamily:'var(--mono)',fontWeight:700}}>{cop(r.inversion)}</td>
                        <td style={S.td}>{planPrincipal}</td>
                        <td style={S.td}>{conceptoPrincipal}</td>
                        <td style={S.td}>
                          <div style={{display:'flex',alignItems:'center',gap:7}}>
                            <div style={{width:70,height:5,background:'var(--bg4)',borderRadius:4,overflow:'hidden'}}>
                              <div style={{height:'100%',width:Math.min(pct,100)+'%',background:r.color,borderRadius:4}}/>
                            </div>
                            <span style={{fontSize:11,fontWeight:700}}>{pct.toFixed(1)}%</span>
                          </div>
                        </td>
                      </tr>
                    })}
                    {inversionClientesDetalle.length===0&&<tr><td colSpan={6} style={{...S.td,textAlign:'center',padding:30,color:'var(--text3)'}}>No hay inversión por cliente para este filtro.</td></tr>}
                  </tbody>
                </table>
              </div>
            </div>

            <div style={{...S.card,padding:18}}>
              <h4 style={{fontSize:12,fontWeight:800,margin:'0 0 4px'}}>Inversión por unidad</h4>
              <div style={{fontSize:11,color:'var(--text3)',marginBottom:14}}>Cuánto invierte cada canal y cuántos clientes concentra.</div>
              <div style={{display:'flex',flexDirection:'column',gap:12}}>
                {resumenUnidadesClientes.map(u=>{
                  const pct = inversionCanalesTotal>0?(u.inversion/inversionCanalesTotal)*100:0
                  return <div key={u.id}>
                    <div style={{display:'flex',justifyContent:'space-between',gap:10,alignItems:'center'}}>
                      <div>
                        <div style={{fontSize:12,fontWeight:700}}>{u.unidad}</div>
                        <div style={{fontSize:10,color:'var(--text3)'}}>{u.clientes} cliente{u.clientes===1?'':'s'}</div>
                      </div>
                      <div style={{textAlign:'right'}}>
                        <div style={{fontSize:13,fontFamily:'var(--mono)',fontWeight:800}}>{cop(u.inversion)}</div>
                        <div style={{fontSize:10,color:'var(--text3)'}}>{pct.toFixed(1)}%</div>
                      </div>
                    </div>
                    <div style={{height:7,background:'var(--bg4)',borderRadius:5,marginTop:7,overflow:'hidden'}}>
                      <div style={{height:'100%',width:Math.min(pct,100)+'%',background:u.color,borderRadius:5}}/>
                    </div>
                  </div>
                })}
              </div>
            </div>
          </div>

          {/* ── MERCADEO GENERAL: EN QUÉ NOS ESTAMOS GASTANDO ── */}
          <div style={{...S.card,padding:20,borderTop:'4px solid #a855f7'}}>
            <div style={{display:'flex',justifyContent:'space-between',alignItems:'flex-start',gap:14,flexWrap:'wrap',marginBottom:16}}>
              <div>
                <h4 style={{fontSize:13,fontWeight:800,margin:0}}>Mercadeo General · principales inversiones</h4>
                <div style={{fontSize:11,color:'var(--text3)',marginTop:4}}>Lectura transversal: POP, promotoría, eventos, digital y demás conceptos registrados en el archivo general.</div>
              </div>
              <div style={{textAlign:'right'}}>
                <div style={{fontSize:10,color:'var(--text3)',fontWeight:700}}>INVERSIÓN MERCADEO GENERAL</div>
                <div style={{fontSize:21,fontFamily:'var(--mono)',fontWeight:800,color:'#a855f7',marginTop:3}}>{cop(totalInvMG)}</div>
              </div>
            </div>

            <div style={{display:'grid',gridTemplateColumns:'1fr 1fr',gap:18}}>
              <div>
                <div style={{fontSize:11,fontWeight:800,color:'var(--text2)',marginBottom:10,textTransform:'uppercase'}}>Por concepto</div>
                <div style={{display:'flex',flexDirection:'column',gap:9}}>
                  {mgPorConcepto.slice(0,8).map((x,i)=>{
                    const pct=totalInvMG>0?(x.valor/totalInvMG)*100:0
                    return <div key={x.nombre}>
                      <div style={{display:'flex',justifyContent:'space-between',gap:8,fontSize:11}}>
                        <span style={{fontWeight:600}}>{x.nombre}</span>
                        <span style={{fontFamily:'var(--mono)',fontWeight:700}}>{cop(x.valor)} · {pct.toFixed(1)}%</span>
                      </div>
                      <div style={{height:6,background:'var(--bg4)',borderRadius:4,marginTop:5,overflow:'hidden'}}>
                        <div style={{height:'100%',width:Math.min(pct,100)+'%',background:COLORES[i%COLORES.length],borderRadius:4}}/>
                      </div>
                    </div>
                  })}
                  {mgPorConcepto.length===0&&<div style={{padding:22,textAlign:'center',fontSize:12,color:'var(--text3)',background:'var(--bg3)',borderRadius:10}}>Aún no hay inversiones clasificadas en Mercadeo General.</div>}
                </div>
              </div>

              <div>
                <div style={{fontSize:11,fontWeight:800,color:'var(--text2)',marginBottom:10,textTransform:'uppercase'}}>Por tipo de inversión / plan</div>
                <div style={{display:'flex',flexDirection:'column',gap:9}}>
                  {mgPorTipo.slice(0,8).map((x,i)=>{
                    const pct=totalInvMG>0?(x.valor/totalInvMG)*100:0
                    return <div key={x.nombre} style={{display:'flex',alignItems:'center',justifyContent:'space-between',gap:12,padding:'10px 12px',background:'var(--bg3)',border:'1px solid var(--border)',borderRadius:10}}>
                      <div style={{display:'flex',alignItems:'center',gap:8,minWidth:0}}>
                        <div style={{width:9,height:9,borderRadius:3,background:COLORES[(i+3)%COLORES.length],flexShrink:0}}/>
                        <div style={{fontSize:11,fontWeight:700,overflow:'hidden',textOverflow:'ellipsis'}}>{x.nombre}</div>
                      </div>
                      <div style={{textAlign:'right',flexShrink:0}}>
                        <div style={{fontSize:11,fontFamily:'var(--mono)',fontWeight:800}}>{cop(x.valor)}</div>
                        <div style={{fontSize:10,color:'var(--text3)'}}>{pct.toFixed(1)}%</div>
                      </div>
                    </div>
                  })}
                  {mgPorTipo.length===0&&<div style={{padding:22,textAlign:'center',fontSize:12,color:'var(--text3)',background:'var(--bg3)',borderRadius:10}}>Aún no hay tipos de inversión registrados.</div>}
                </div>
              </div>
            </div>
          </div>

        </div>
      )}

      {(tabLider==='tiempos'||tabLider==='equipo')&&(
        <div style={{display:'flex',flexDirection:'column',gap:16}}>
          <div style={{display:'flex',justifyContent:'space-between',alignItems:'center',gap:10,flexWrap:'wrap'}}>
            <div>
              <h2 style={{fontSize:20,margin:0}}>Dashboard de tiempos del equipo</h2>
              <p style={{fontSize:12,color:'var(--text3)',margin:'4px 0 0'}}>Cumplimiento, carga, velocidad y alertas operativas.</p>
            </div>
            <div style={{display:'flex',gap:8,flexWrap:'wrap'}}>
              <button onClick={exportarDashboardTiempos} style={S.btn('var(--green-soft)','var(--green)')}><Download size={13}/> Excel</button>
              <button onClick={exportarDashboardPDF} style={S.btn('var(--accent-soft)','var(--accent2)')}><Download size={13}/> PDF</button>
            </div>
          </div>
          <div style={{display:'grid',gridTemplateColumns:'repeat(auto-fit,minmax(190px,1fr))',gap:12}}>
            <div style={{...S.card,padding:16,borderLeft:'4px solid #dc2626'}}>
              <div style={{fontSize:11,color:'var(--text3)',fontWeight:700}}>VENCIDAS / VENCEN HOY</div>
              <div style={{fontSize:28,fontWeight:800,color:'#dc2626',marginTop:5}}>{vencidasEquipo.filter(coincidePersona).length}</div>
            </div>
            <div style={{...S.card,padding:16,borderLeft:'4px solid #d97706'}}>
              <div style={{fontSize:11,color:'var(--text3)',fontWeight:700}}>VENCEN ESTA SEMANA</div>
              <div style={{fontSize:28,fontWeight:800,color:'#d97706',marginTop:5}}>{vencenSemanaEquipo.filter(coincidePersona).length}</div>
            </div>
            <div style={{...S.card,padding:16,borderLeft:'4px solid #7c3aed'}}>
              <div style={{fontSize:11,color:'var(--text3)',fontWeight:700}}>PERSONAS CON ALTA CARGA</div>
              <div style={{fontSize:28,fontWeight:800,color:'#7c3aed',marginTop:5}}>{filtroPersona?(cargaEquipo.find(x=>x.nombre===filtroPersona)?.nivel==='Alta'?1:0):personasAltaCarga}</div>
            </div>
          </div>

          <div style={{display:'grid',gridTemplateColumns:'repeat(4,minmax(0,1fr))',gap:12}}>
            <KpiCard icon={Check} label="Tareas con tiempo" value={tareasMedibles.filter(coincidePersona).length} accent="var(--green)"/>
            <KpiCard icon={BookOpen} label="Proyectos cerrados" value={proyectosFinalizados.filter(coincidePersona).length} accent="var(--accent2)"/>
            <KpiCard
              icon={BarChart2}
              label="Horas en proyectos"
              value={formatoTiempoTarea({tiempoMinutos:proyectosFinalizados.filter(coincidePersona).reduce((s,p)=>s+resumenProyecto(p).minutos,0)})}
              accent="var(--orange)"
            />
            <KpiCard
              icon={ListTodo}
              label="Prom. cierre proyecto"
              value={proyectosFinalizados.filter(coincidePersona).length
                ? (proyectosFinalizados.filter(coincidePersona).reduce((s,p)=>s+resumenProyecto(p).dias,0)/proyectosFinalizados.filter(coincidePersona).length).toFixed(1)+' días'
                :'—'}
              accent="var(--yellow)"
            />
          </div>

          <div style={S.card}>
            <div style={{padding:'12px 18px',borderBottom:'1px solid var(--border)'}}>
              <h4 style={{fontSize:12,fontWeight:700,margin:0}}>Velocidad del equipo</h4>
              <div style={{fontSize:11,color:'var(--text3)',marginTop:3}}>Incluye tareas asignadas, tareas personales y subtareas de proyectos.</div>
            </div>
            <table style={{width:'100%',borderCollapse:'collapse'}}>
              <thead><tr>{['Persona','Cierres','Asignadas','Personales','Subtareas','Tiempo promedio'].map(h=><th key={h} style={S.th}>{h}</th>)}</tr></thead>
              <tbody>
                {resumenTiempos.filter(r=>!filtroPersona||normalizarNombreResponsable(r.nombre)===normalizarNombreResponsable(filtroPersona)).length===0&&
                  <tr><td colSpan={6} style={{...S.td,textAlign:'center',padding:35,color:'var(--text3)'}}>Aún no hay cierres con tiempo reportado.</td></tr>}
                {resumenTiempos.filter(r=>!filtroPersona||normalizarNombreResponsable(r.nombre)===normalizarNombreResponsable(filtroPersona)).map(r=>(
                  <tr key={r.nombre}>
                    <td style={{...S.td,fontWeight:700}}>{r.nombre}</td>
                    <td style={S.td}>{r.cerradas}</td>
                    <td style={S.td}>{r.asignadas}</td>
                    <td style={S.td}>{r.personales}</td>
                    <td style={S.td}>{r.subtareas}</td>
                    <td style={{...S.td,fontFamily:'var(--mono)',color:'var(--accent2)'}}>{formatoTiempoTarea({tiempoMinutos:r.promedio})}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>

          <div style={S.card}>
            <div style={{padding:'12px 18px',borderBottom:'1px solid var(--border)'}}><h4 style={{fontSize:12,fontWeight:700,margin:0}}>Resumen de proyectos finalizados</h4></div>
            <table style={{width:'100%',borderCollapse:'collapse'}}>
              <thead><tr>{['Proyecto','Responsable','Días para cerrar','Horas trabajadas','Subtareas'].map(h=><th key={h} style={S.th}>{h}</th>)}</tr></thead>
              <tbody>
                {proyectosFinalizados.filter(coincidePersona).length===0&&<tr><td colSpan={5} style={{...S.td,textAlign:'center',padding:30,color:'var(--text3)'}}>No hay proyectos finalizados para este filtro.</td></tr>}
                {proyectosFinalizados.filter(coincidePersona).map(p=>{const r=resumenProyecto(p);return (
                  <tr key={p.id}>
                    <td style={{...S.td,fontWeight:700}}>{p.nombre}</td>
                    <td style={S.td}>{p.responsable||'—'}</td>
                    <td style={S.td}>{r.dias} días</td>
                    <td style={S.td}>{formatoTiempoTarea({tiempoMinutos:r.minutos})}</td>
                    <td style={S.td}>{r.finalizadas}/{r.total}</td>
                  </tr>
                )})}
              </tbody>
            </table>
          </div>
        </div>
      )}


      {tabLider==='equipo'&&(
        <div style={{...S.card,overflow:'hidden'}}>
          <div style={{padding:'14px 18px',borderBottom:'1px solid var(--border)'}}>
            <h3 style={{fontSize:14,margin:0}}>Carga y cumplimiento del equipo</h3>
            <p style={{fontSize:11,color:'var(--text3)',margin:'3px 0 0'}}>No es un ranking competitivo: ayuda a detectar carga, SLA y capacidad.</p>
          </div>
          <div style={{overflowX:'auto'}}>
            <table style={{width:'100%',borderCollapse:'collapse',minWidth:650}}>
              <thead><tr>{['Persona','Pendientes','Carga','Cierres medidos','Tiempo promedio','Cumplimiento'].map(h=><th key={h} style={S.th}>{h}</th>)}</tr></thead>
              <tbody>
                {metricasEquipo.filter(m=>!filtroPersona||m.nombre===filtroPersona).map(m=>{
                  const carga=cargaEquipo.find(c=>c.nombre===m.nombre)
                  return <tr key={m.nombre}>
                    <td style={{...S.td,fontWeight:700}}>{m.nombre}</td>
                    <td style={S.td}>{m.pendientes}</td>
                    <td style={S.td}><span style={{fontWeight:700,color:carga?.nivel==='Alta'?'#dc2626':carga?.nivel==='Media'?'#d97706':'#16a34a'}}>{carga?.nivel}</span></td>
                    <td style={S.td}>{m.cerradas}</td>
                    <td style={S.td}>{formatoTiempoTarea({tiempoMinutos:m.promedio})}</td>
                    <td style={S.td}><span style={{fontWeight:800,color:m.cumplimiento>=90?'#16a34a':m.cumplimiento>=70?'#d97706':'#dc2626'}}>{m.cumplimiento}%</span></td>
                  </tr>
                })}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {(tabLider==='pendientesEquipo'||tabLider==='equipo')&&(
        <div style={{display:'flex',flexDirection:'column',gap:16}}>
          {tabLider==='equipo'&&(
            <div style={{marginTop:8}}>
              <h3 style={{fontSize:15,margin:0}}>Pendientes actuales</h3>
              <p style={{fontSize:11,color:'var(--text3)',margin:'4px 0 0'}}>
                Tareas asignadas, proyectos y subtareas que aún no han sido finalizados.
              </p>
            </div>
          )}
          <div style={{display:'grid',gridTemplateColumns:'repeat(3,minmax(0,1fr))',gap:12}}>
            <KpiCard icon={ListTodo} label="Tareas asignadas pendientes" value={pendientesAsignadasFiltradas.length} accent="var(--orange)"/>
            <KpiCard icon={BookOpen} label="Proyectos pendientes" value={proyectosPendientesFiltrados.length} accent="var(--accent2)"/>
            <KpiCard icon={Check} label="Subtareas pendientes" value={subtareasPendientesFiltradas.length} accent="var(--yellow)"/>
          </div>
          <div style={S.card}>
            <div style={{padding:'12px 18px',borderBottom:'1px solid var(--border)',fontWeight:700,fontSize:12}}>Pendientes por persona</div>
            <div style={{padding:12,display:'flex',flexDirection:'column',gap:8}}>
              {[...pendientesAsignadasFiltradas.map(t=>({...t,_clase:'Tarea asignada',_fecha:t.fechaLimite})),...proyectosPendientesFiltrados.map(t=>({...t,_clase:'Proyecto',_fecha:t.fechaEntrega})),...subtareasPendientesFiltradas.map(t=>({...t,_clase:'Subtarea · '+t.proyectoNombre,_fecha:t.fechaEntrega}))].map((t,i)=>(
                <div key={t._clase+'-'+t.id+'-'+i} style={{display:'flex',alignItems:'center',gap:12,padding:'11px 13px',background:'var(--bg3)',border:'1px solid var(--border2)',borderRadius:9}}>
                  <div style={{flex:1}}><div style={{fontSize:13,fontWeight:700}}>{t.nombre}</div><div style={{fontSize:11,color:'var(--text3)',marginTop:3}}>{t._clase} · 👤 {t.responsable||'Sin responsable'} {t._fecha?' · 📅 '+String(t._fecha).slice(0,10):''}</div></div>
                  <Badge label={t.estado||'Pendiente'}/>
                </div>
              ))}
              {pendientesAsignadasFiltradas.length+proyectosPendientesFiltrados.length+subtareasPendientesFiltradas.length===0&&<div style={{padding:35,textAlign:'center',color:'var(--text3)'}}>No hay pendientes para este filtro.</div>}
            </div>
          </div>
        </div>
      )}

      {tabLider==='clientes'&&(
        <div style={S.card}>
          <div style={{padding:'12px 18px',borderBottom:'1px solid var(--border)'}}><h4 style={{fontSize:11,fontWeight:600,color:'var(--text2)',textTransform:'uppercase',letterSpacing:'0.05em'}}>Inversión por cliente/distribuidor</h4></div>
          <table style={{width:'100%',borderCollapse:'collapse'}}>
            <thead><tr>{['Distribuidor','Unidad','Inversión','Venta Neta','% Inv/Venta','Participación'].map(h=><th key={h} style={S.th}>{h}</th>)}</tr></thead>
            <tbody>
              {topClientes.length===0&&<tr><td colSpan={6} style={{...S.td,textAlign:'center',color:'var(--text3)',padding:32}}>Sin datos</td></tr>}
              {topClientes.map((c,i)=>{
                const pct = c.venta>0?(c.inv/c.venta)*100:0
                return (
                  <tr key={i}>
                    <td style={{...S.td,fontWeight:500}}>{c.nombre}</td>
                    <td style={{...S.td}}><div style={{display:'flex',alignItems:'center',gap:6}}><div style={{width:8,height:8,borderRadius:'50%',background:c.color}}/><span style={{fontSize:12,color:'var(--text2)'}}>{c.unidad}</span></div></td>
                    <td style={{...S.td,fontFamily:'var(--mono)'}}>{cop(c.inv)}</td>
                    <td style={{...S.td,fontFamily:'var(--mono)',color:'var(--green)'}}>{c.venta>0?cop(c.venta):'—'}</td>
                    <td style={{...S.td}}>{c.venta>0?<span style={{fontFamily:'var(--mono)',fontWeight:600,color:pct>15?'var(--red)':pct>10?'var(--yellow)':'var(--green)'}}>{pct.toFixed(1)}%</span>:'—'}</td>
                    <td style={{...S.td,minWidth:130}}>
                      <div style={{display:'flex',alignItems:'center',gap:7}}>
                        <div style={{flex:1,height:5,background:'var(--bg4)',borderRadius:3}}><div style={{width:Math.min(totalInv>0?(c.inv/totalInv)*100:0,100)+'%',height:'100%',background:COLORES[i%COLORES.length],borderRadius:3}}/></div>
                        <span style={{fontSize:11,color:'var(--text2)',minWidth:34}}>{totalInv>0?((c.inv/totalInv)*100).toFixed(1):0}%</span>
                      </div>
                    </td>
                  </tr>
                )
              })}
              {topClientes.length>0&&(
                <tr style={{borderTop:'2px solid var(--border2)',background:'var(--bg3)'}}>
                  <td colSpan={2} style={{...S.td,fontWeight:700}}>TOTAL</td>
                  <td style={{...S.td,fontFamily:'var(--mono)',fontWeight:700,color:'var(--accent2)'}}>{cop(totalInv)}</td>
                  <td style={{...S.td,fontFamily:'var(--mono)',fontWeight:700,color:'var(--green)'}}>{cop(totalVenta)}</td>
                  <td style={{...S.td,fontFamily:'var(--mono)',fontWeight:700}}>{roiPct.toFixed(1)}%</td>
                  <td style={S.td}/>
                </tr>
              )}
            </tbody>
          </table>
        </div>
      )}

      {tabLider==='presupuesto'&&(
        <div style={{display:'flex',flexDirection:'column',gap:16}}>
          <div style={S.card}>
            <div style={{padding:'12px 18px',borderBottom:'1px solid var(--border)'}}><h4 style={{fontSize:11,fontWeight:600,color:'var(--text2)',textTransform:'uppercase',letterSpacing:'0.05em'}}>Presupuesto ejecutado vs asignado por mes</h4></div>
            <table style={{width:'100%',borderCollapse:'collapse'}}>
              <thead><tr>{['Mes','Asignado','Ejecutado','Disponible','% Ejec.','Barra'].map(h=><th key={h} style={S.th}>{h}</th>)}</tr></thead>
              <tbody>
                {MESES.map(m=>{
                  const pres=filtered.reduce((s,d)=>s+d.presupuestos.filter(p=>normMes(p.mes)===m).reduce((ss,p)=>ss+(Number(p.monto)||0),0),0)
                  const gastado=filtered.reduce((s,d)=>s+(d.gastosPresupuesto||[]).filter(g=>normMes(g.mes)===m).reduce((ss,g)=>ss+(Number(g.valorFactura)||0),0),0)
                  if(pres===0&&gastado===0) return null
                  const ejec=pres>0?(gastado/pres)*100:0
                  return (
                    <tr key={m} onClick={()=>setFiltroMes(filtroMes===m?'':m)} style={{cursor:'pointer',background:filtroMes===m?'rgba(108,99,255,0.06)':'transparent'}}>
                      <td style={{...S.td,fontWeight:600,color:filtroMes===m?'var(--accent2)':'var(--text)'}}>{m}</td>
                      <td style={{...S.td,fontFamily:'var(--mono)',color:'var(--text2)'}}>{cop(pres)}</td>
                      <td style={{...S.td,fontFamily:'var(--mono)'}}>{cop(gastado)}</td>
                      <td style={{...S.td,fontFamily:'var(--mono)',color:pres-gastado>=0?'var(--green)':'var(--red)'}}>{cop(pres-gastado)}</td>
                      <td style={{...S.td,fontFamily:'var(--mono)',fontWeight:600,color:ejec>100?'var(--red)':ejec>80?'var(--yellow)':'var(--green)'}}>{ejec.toFixed(1)}%</td>
                      <td style={{...S.td,minWidth:120}}><div style={{height:5,background:'var(--bg4)',borderRadius:3}}><div style={{width:Math.min(ejec,100)+'%',height:'100%',background:ejec>100?'var(--red)':ejec>80?'var(--yellow)':'var(--green)',borderRadius:3}}/></div></td>
                    </tr>
                  )
                })}
                <tr style={{borderTop:'2px solid var(--border2)',background:'var(--bg3)'}}>
                  <td style={{...S.td,fontWeight:700}}>TOTAL</td>
                  <td style={{...S.td,fontFamily:'var(--mono)',fontWeight:700}}>{cop(totalPres)}</td>
                  <td style={{...S.td,fontFamily:'var(--mono)',fontWeight:700,color:'var(--accent2)'}}>{cop(totalGastos)}</td>
                  <td style={{...S.td,fontFamily:'var(--mono)',fontWeight:700,color:totalPres-totalGastos>=0?'var(--green)':'var(--red)'}}>{cop(totalPres-totalGastos)}</td>
                  <td colSpan={2} style={S.td}/>
                </tr>
              </tbody>
            </table>
          </div>
          <div style={S.card}>
            <div style={{padding:'12px 18px',borderBottom:'1px solid var(--border)'}}><h4 style={{fontSize:11,fontWeight:600,color:'var(--text2)',textTransform:'uppercase',letterSpacing:'0.05em'}}>Por unidad de negocio</h4></div>
            <table style={{width:'100%',borderCollapse:'collapse'}}>
              <thead><tr>{['Unidad','Presupuesto','Ejecutado','Disponible','% Ejec.'].map(h=><th key={h} style={S.th}>{h}</th>)}</tr></thead>
              <tbody>
                {filtered.map((d,i)=>{
                  const pres=d.presupuestos.filter(p=>!filtroMes||normMes(p.mes)===normMes(filtroMes)).reduce((s,p)=>s+(Number(p.monto)||0),0)
                  const gastado=(d.gastosPresupuesto||[]).filter(g=>!filtroMes||normMes(g.mes)===normMes(filtroMes)).reduce((s,g)=>s+(Number(g.valorFactura)||0),0)
                  const ejec=pres>0?(gastado/pres)*100:0
                  return (
                    <tr key={i}>
                      <td style={{...S.td,fontWeight:600}}><div style={{display:'flex',alignItems:'center',gap:8}}><div style={{width:10,height:10,borderRadius:'50%',background:d._color}}/>{d._unidad}</div></td>
                      <td style={{...S.td,fontFamily:'var(--mono)',color:'var(--text2)'}}>{cop(pres)}</td>
                      <td style={{...S.td,fontFamily:'var(--mono)'}}>{cop(gastado)}</td>
                      <td style={{...S.td,fontFamily:'var(--mono)',color:pres-gastado>=0?'var(--green)':'var(--red)'}}>{cop(pres-gastado)}</td>
                      <td style={{...S.td,fontFamily:'var(--mono)',fontWeight:600,color:ejec>100?'var(--red)':ejec>80?'var(--yellow)':'var(--green)'}}>{pres>0?ejec.toFixed(1)+'%':'—'}</td>
                    </tr>
                  )
                })}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {modalPendiente&&(
        <Modal title="Asignar nueva tarea" onClose={()=>!guardandoPendiente&&setModalPendiente(false)} wide>
          <div style={{display:'grid',gridTemplateColumns:'1fr 1fr',gap:14}}>
            <Field label="Nombre *" span><input value={formPend.nombre} onChange={e=>setFormPend({...formPend,nombre:e.target.value})}/></Field>
            <Field label="Descripción" span><textarea rows={3} value={formPend.descripcion} onChange={e=>setFormPend({...formPend,descripcion:e.target.value})}/></Field>
            <Field label="Responsable *">
              <select value={formPend.responsable} onChange={e=>setFormPend({...formPend,responsable:e.target.value})}>
                <option value="">Selecciona responsable...</option>
                {RESPONSABLES.map(r=><option key={r}>{r}</option>)}
              </select>
            </Field>
            <Field label="Fecha límite"><input type="date" value={formPend.fechaLimite} onChange={e=>setFormPend({...formPend,fechaLimite:e.target.value})}/></Field>
            <Field label="Estado"><select value={formPend.estado} onChange={e=>setFormPend({...formPend,estado:e.target.value})}>{['Pendiente','En proceso'].map(s=><option key={s}>{s}</option>)}</select></Field>
            <Field label="Prioridad">
              <select value={formPend.prioridad||'Media'} onChange={e=>setFormPend({...formPend,prioridad:e.target.value})}>
                {PRIORIDADES_TRABAJO.map(p=><option key={p}>{p}</option>)}
              </select>
            </Field>
            <Field label="Áreas que intervienen" span>
              <div style={{display:'flex',gap:8,flexWrap:'wrap'}}>
                {AREAS.map(a=>(
                  <label key={a} style={{fontSize:12,padding:'6px 10px',border:'1px solid var(--border2)',borderRadius:7,cursor:'pointer',background:formPend.areas.includes(a)?'var(--accent-soft)':'var(--bg3)'}}>
                    <input type="checkbox" style={{display:'none'}} checked={formPend.areas.includes(a)}
                      onChange={e=>setFormPend({...formPend,areas:e.target.checked?[...formPend.areas,a]:formPend.areas.filter(x=>x!==a)})}/>
                    {a}
                  </label>
                ))}
              </div>
            </Field>
          </div>
          <div style={{display:'flex',justifyContent:'flex-end',gap:8,marginTop:20}}>
            <button onClick={()=>setModalPendiente(false)} disabled={guardandoPendiente} style={S.btn('var(--bg3)','var(--text2)')}>Cancelar</button>
            <button onClick={crearPendiente} disabled={guardandoPendiente}
              style={S.btn(guardandoPendiente?'var(--bg3)':'var(--accent)',guardandoPendiente?'var(--text3)':'#fff')}>
              {guardandoPendiente?'⏳ Guardando tarea...':'Asignar tarea'}
            </button>
          </div>
        </Modal>
      )}
    </div>
  )
}

// ═══════════════════════════════════════════════════════
// PRESUPUESTO CONSOLIDADO
// ═══════════════════════════════════════════════════════
function PresupuestoConsolidado() {
  const allData = USUARIOS.filter(u=>u.rol==='normal').map(u=>{
    try { const d=localStorage.getItem(getStorageKey(u.id)); return d?{...JSON.parse(d),_unidad:u.nombre,_color:u.color}:null } catch { return null }
  }).filter(Boolean)

  const porMes = MESES.map(m=>{
    const pres = allData.reduce((s,d)=>s+d.presupuestos.filter(p=>normMes(p.mes)===m).reduce((ss,p)=>ss+(Number(p.monto)||0),0),0)
    const gastado = allData.reduce((s,d)=>s+(d.gastosPresupuesto||[]).filter(g=>normMes(g.mes)===m).reduce((ss,g)=>ss+(Number(g.valorFactura)||0),0),0)
    return {mes:m,pres,gastado,ejec:pres>0?(gastado/pres)*100:0}
  }).filter(r=>r.pres>0||r.gastado>0)

  const totalPres = porMes.reduce((s,r)=>s+r.pres,0)
  const totalGastado = porMes.reduce((s,r)=>s+r.gastado,0)

  return (
    <div style={{display:'flex',flexDirection:'column',gap:20}}>
      <div style={{padding:'12px 18px',background:'rgba(167,139,250,0.1)',borderRadius:12,border:'1px solid rgba(167,139,250,0.2)',fontSize:13,color:'#a78bfa'}}>
        💰 Presupuesto consolidado de todas las unidades de negocio
      </div>
      <div style={{display:'grid',gridTemplateColumns:'repeat(3,1fr)',gap:13}}>
        <KpiCard icon={DollarSign} label="Presupuesto total asignado" value={cop(totalPres)} accent="var(--text)"/>
        <KpiCard icon={TrendingUp} label="Total ejecutado" value={cop(totalGastado)} accent="var(--accent2)"/>
        <KpiCard icon={BarChart2} label="% Ejecutado global" value={totalPres>0?((totalGastado/totalPres)*100).toFixed(1)+'%':'—'} accent={totalGastado>totalPres?'var(--red)':'var(--green)'}/>
      </div>
      <div style={S.card}>
        <div style={{padding:'12px 18px',borderBottom:'1px solid var(--border)'}}><h4 style={{fontSize:11,fontWeight:600,color:'var(--text2)',textTransform:'uppercase',letterSpacing:'0.05em'}}>Ejecutado vs Presupuesto por mes — Consolidado</h4></div>
        <table style={{width:'100%',borderCollapse:'collapse'}}>
          <thead><tr>{['Mes','Presupuesto','Ejecutado','Disponible','% Ejec.','Barra'].map(h=><th key={h} style={S.th}>{h}</th>)}</tr></thead>
          <tbody>
            {porMes.map((r,i)=>(
              <tr key={i}>
                <td style={{...S.td,fontWeight:600}}>{r.mes}</td>
                <td style={{...S.td,fontFamily:'var(--mono)',color:'var(--text2)'}}>{cop(r.pres)}</td>
                <td style={{...S.td,fontFamily:'var(--mono)'}}>{cop(r.gastado)}</td>
                <td style={{...S.td,fontFamily:'var(--mono)',color:r.pres-r.gastado>=0?'var(--green)':'var(--red)'}}>{cop(r.pres-r.gastado)}</td>
                <td style={{...S.td,fontFamily:'var(--mono)',fontWeight:600,color:r.ejec>100?'var(--red)':r.ejec>80?'var(--yellow)':'var(--green)'}}>{r.ejec.toFixed(1)}%</td>
                <td style={{...S.td,minWidth:120}}><div style={{height:6,background:'var(--bg4)',borderRadius:3}}><div style={{width:Math.min(r.ejec,100)+'%',height:'100%',background:r.ejec>100?'var(--red)':r.ejec>80?'var(--yellow)':'var(--green)',borderRadius:3}}/></div></td>
              </tr>
            ))}
            <tr style={{borderTop:'2px solid var(--border2)',background:'var(--bg3)'}}>
              <td style={{...S.td,fontWeight:700}}>TOTAL</td>
              <td style={{...S.td,fontFamily:'var(--mono)',fontWeight:700}}>{cop(totalPres)}</td>
              <td style={{...S.td,fontFamily:'var(--mono)',fontWeight:700,color:'var(--accent2)'}}>{cop(totalGastado)}</td>
              <td style={{...S.td,fontFamily:'var(--mono)',fontWeight:700,color:totalPres-totalGastado>=0?'var(--green)':'var(--red)'}}>{cop(totalPres-totalGastado)}</td>
              <td colSpan={2} style={S.td}/>
            </tr>
          </tbody>
        </table>
      </div>
      <div style={S.card}>
        <div style={{padding:'12px 18px',borderBottom:'1px solid var(--border)'}}><h4 style={{fontSize:11,fontWeight:600,color:'var(--text2)',textTransform:'uppercase',letterSpacing:'0.05em'}}>Por unidad de negocio</h4></div>
        <table style={{width:'100%',borderCollapse:'collapse'}}>
          <thead><tr>{['Unidad','Presupuesto','Ejecutado','Disponible','% Ejec.'].map(h=><th key={h} style={S.th}>{h}</th>)}</tr></thead>
          <tbody>
            {allData.map((d,i)=>{
              const pres=d.presupuestos.reduce((s,p)=>s+(Number(p.monto)||0),0)
              const gastado=(d.gastosPresupuesto||[]).reduce((s,g)=>s+(Number(g.valorFactura)||0),0)
              const ejec=pres>0?(gastado/pres)*100:0
              return (
                <tr key={i}>
                  <td style={{...S.td,fontWeight:600}}><div style={{display:'flex',alignItems:'center',gap:8}}><div style={{width:10,height:10,borderRadius:'50%',background:d._color}}/>{d._unidad}</div></td>
                  <td style={{...S.td,fontFamily:'var(--mono)',color:'var(--text2)'}}>{cop(pres)}</td>
                  <td style={{...S.td,fontFamily:'var(--mono)'}}>{cop(gastado)}</td>
                  <td style={{...S.td,fontFamily:'var(--mono)',color:pres-gastado>=0?'var(--green)':'var(--red)'}}>{cop(pres-gastado)}</td>
                  <td style={{...S.td,fontFamily:'var(--mono)',fontWeight:600,color:ejec>100?'var(--red)':ejec>80?'var(--yellow)':'var(--green)'}}>{pres>0?ejec.toFixed(1)+'%':'—'}</td>
                </tr>
              )
            })}
          </tbody>
        </table>
      </div>
    </div>
  )
}

function CampanaNotificaciones({usuario,data,onIr}) {
  const [abierta,setAbierta] = useState(false)
  const [central,setCentral] = useState(null)
  // Notificaciones leídas: se recuerdan en este navegador para cada perfil.
  const claveLeidas = 'proli_notif_leidas_'+(usuario?.id||'')
  const [leidas,setLeidas] = useState(()=>{ try { return new Set(JSON.parse(localStorage.getItem(claveLeidas)||'[]')) } catch { return new Set() } })
  const [nuevasSesion,setNuevasSesion] = useState([])
  const [verAnteriores,setVerAnteriores] = useState(false)

  useEffect(()=>{
    if(usuario?.rol==='lider') {
      cargarDesdeSheets('distribucion').then(d=>{ if(d) setCentral(d) })
    }
  },[usuario?.id,abierta])

  const fuente = usuario?.rol==='lider' ? (central||{tareasAsignadas:[],misTareas:[],proyectos:[]}) : (data||{})
  const persona = nombrePersonaPorUsuario(usuario)
  const esLider = usuario?.rol==='lider'
  const propios = item => esLider || normalizarNombreResponsable(item?.responsable)===normalizarNombreResponsable(persona)
  const proyectos = fuente.proyectos||[]
  const subtareas = proyectos.flatMap(p=>(p.subtareas||[]).map(s=>({...s,proyectoNombre:p.nombre})))

  const movimientos = [
    ...(fuente.tareasAsignadas||[]).filter(propios).flatMap(t=>[
      {id:'ta-crea-'+t.id,titulo:`${t.asignadoPor||NOMBRE_LIDER} te asignó: ${t.nombre||'Tarea'}`,detalle:`Responsable: ${t.responsable||'—'}`,fecha:t.fechaCreacion||'',finalizada:false,destino:esLider?'asignarTareas':'tareasasignadas'},
      ...(t.estado==='Finalizada'?[{id:'ta-fin-'+t.id,titulo:`${t.responsable||'El equipo'} finalizó una tarea`,detalle:t.nombre||'Tarea',fecha:t.fechaFinalizacion||'',finalizada:true,destino:esLider?'asignarTareas':'tareasasignadas'}]:[])
    ]),
    ...(fuente.misTareas||[]).filter(propios).flatMap(t=>[
      {id:'mp-crea-'+t.id,titulo:`${t.responsable||'El equipo'} creó una tarea personal`,detalle:t.nombre||'Tarea personal',fecha:t.fechaCreacion||'',finalizada:false,destino:esLider?'dashboard':'tareasProyectos'},
      ...(t.estado==='Finalizada'?[{id:'mp-fin-'+t.id,titulo:`${t.responsable||'El equipo'} finalizó una tarea personal`,detalle:t.nombre||'Tarea personal',fecha:t.fechaFinalizacion||'',finalizada:true,destino:esLider?'dashboard':'tareasProyectos'}]:[])
    ]),
    ...proyectos.filter(propios).flatMap(p=>[
      {id:'pr-crea-'+p.id,titulo:`Proyecto asignado a ${p.responsable||'el equipo'}`,detalle:p.nombre||'Proyecto',fecha:p.fechaCreacion||'',finalizada:false,destino:'tareasProyectos'},
      ...(p.estado==='Finalizada'?[{id:'pr-fin-'+p.id,titulo:`${p.responsable||'El equipo'} cerró un proyecto`,detalle:p.nombre||'Proyecto',fecha:p.fechaFinalizacion||'',finalizada:true,destino:'tareasProyectos'}]:[])
    ]),
    ...subtareas.filter(propios).flatMap(s=>[
      {id:'st-crea-'+s.id,titulo:`Subtarea asignada a ${s.responsable||'el equipo'}`,detalle:`${s.proyectoNombre||'Proyecto'} · ${s.nombre||'Subtarea'}`,fecha:s.fechaCreacion||'',finalizada:false,destino:'tareasProyectos'},
      ...(s.estado==='Finalizada'?[{id:'st-fin-'+s.id,titulo:`${s.responsable||'El equipo'} finalizó una subtarea`,detalle:`${s.proyectoNombre||'Proyecto'} · ${s.nombre||'Subtarea'}`,fecha:s.fechaFinalizacion||'',finalizada:true,destino:'tareasProyectos'}]:[])
    ]),
  ].filter(m=>esLider||!m.id.startsWith('mp-crea-'))
   .sort((a,b)=>String(b.fecha||'').localeCompare(String(a.fecha||''))).slice(0,30)

  const noLeidas = movimientos.filter(m=>!leidas.has(m.id))
  const guardarLeidas = set => {
    setLeidas(set)
    try { localStorage.setItem(claveLeidas, JSON.stringify([...set].slice(-600))) } catch {}
  }
  const alternar = () => {
    if(!abierta) {
      // Al abrir: se muestran las nuevas y quedan marcadas como leídas.
      setNuevasSesion(noLeidas.map(m=>m.id))
      setVerAnteriores(false)
      if(noLeidas.length) { const set=new Set(leidas); noLeidas.forEach(m=>set.add(m.id)); guardarLeidas(set) }
    }
    setAbierta(v=>!v)
  }
  const nuevas = movimientos.filter(m=>nuevasSesion.includes(m.id))
  const anteriores = movimientos.filter(m=>!nuevasSesion.includes(m.id))

  const pendientes =
    (fuente.tareasAsignadas||[]).filter(t=>propios(t)&&t.estado!=='Finalizada'&&t.estado!=='Cancelada').length +
    (fuente.misTareas||[]).filter(t=>propios(t)&&t.estado!=='Finalizada'&&t.estado!=='Cancelada').length +
    proyectos.filter(p=>propios(p)&&p.estado!=='Finalizada'&&p.estado!=='Cancelada').length +
    subtareas.filter(s=>propios(s)&&s.estado!=='Finalizada'&&s.estado!=='Cancelada').length

  return (
    <div style={{position:'relative'}}>
      <button onClick={alternar} title="Notificaciones" style={{width:36,height:36,borderRadius:10,background:'rgba(255,255,255,0.1)',border:'1px solid rgba(255,255,255,0.16)',display:'grid',placeItems:'center',cursor:'pointer',position:'relative'}}>
        <Bell size={16} color="#fff"/>
        {noLeidas.length>0&&<span style={{position:'absolute',top:-5,right:-5,minWidth:18,height:18,padding:'0 4px',borderRadius:10,background:'#ef4444',color:'#fff',fontSize:9,fontWeight:800,display:'grid',placeItems:'center',border:'2px solid var(--sidebar-bg)'}}>{noLeidas.length>99?'99+':noLeidas.length}</span>}
      </button>
      {abierta&&(
        <div style={{position:'absolute',right:0,top:44,width:360,maxHeight:430,overflowY:'auto',background:'var(--bg2)',border:'1px solid var(--border2)',borderRadius:12,boxShadow:'0 16px 45px rgba(0,0,0,.25)',zIndex:500,padding:10}}>
          <div style={{display:'flex',justifyContent:'space-between',alignItems:'center',padding:'5px 7px 10px'}}>
            <div><div style={{fontWeight:800,fontSize:13}}>Notificaciones</div><div style={{fontSize:10,color:'var(--text3)'}}>Movimientos de tareas y proyectos</div></div>
            <span style={{fontSize:10,color:'var(--text3)'}}>{movimientos.length}</span>
          </div>
          {movimientos.length===0&&<div style={{padding:24,textAlign:'center',fontSize:12,color:'var(--text3)'}}>Sin movimientos todavía.</div>}
          {movimientos.length>0&&nuevas.length===0&&<div style={{padding:'14px 8px',textAlign:'center',fontSize:12,color:'var(--green)',fontWeight:700}}>✓ Estás al día, no hay notificaciones nuevas</div>}
          {nuevas.length>0&&<div style={{fontSize:10,fontWeight:800,color:'#f15a22',padding:'4px 8px',textTransform:'uppercase',letterSpacing:'.05em'}}>Nuevas · {nuevas.length}</div>}
          {nuevas.map(m=>(
            <button key={m.id} onClick={()=>{setAbierta(false);onIr?.(m.destino)}} style={{width:'100%',textAlign:'left',background:'transparent',border:'none',borderTop:'1px solid var(--border)',padding:'10px 8px',cursor:'pointer',fontFamily:'var(--font)'}}>
              <div style={{display:'flex',gap:9}}>
                <div style={{width:28,height:28,borderRadius:8,display:'grid',placeItems:'center',flexShrink:0,background:m.finalizada?'var(--green-soft)':'var(--accent-soft)',color:m.finalizada?'var(--green)':'var(--accent2)'}}>{m.finalizada?'✓':'!'}</div>
                <div style={{minWidth:0}}><div style={{fontSize:11,fontWeight:700,color:'var(--text)'}}>{m.titulo}</div><div style={{fontSize:11,color:'var(--text2)',marginTop:2,whiteSpace:'nowrap',overflow:'hidden',textOverflow:'ellipsis'}}>{m.detalle}</div>{m.fecha&&<div style={{fontSize:9,color:'var(--text3)',marginTop:3}}>{String(m.fecha)}</div>}</div>
              </div>
            </button>
          ))}
          {anteriores.length>0&&(
            <button onClick={()=>setVerAnteriores(v=>!v)} style={{width:'100%',border:'none',borderTop:'1px solid var(--border)',background:'transparent',padding:'10px 8px',fontSize:11.5,fontWeight:700,color:'var(--accent2)',cursor:'pointer',textAlign:'left',fontFamily:'var(--font)'}}>
              {verAnteriores?'Ocultar anteriores':`Ver anteriores (${anteriores.length})`}
            </button>
          )}
          {verAnteriores&&<div style={{opacity:.6}}>
          {anteriores.map(m=>(
            <button key={m.id} onClick={()=>{setAbierta(false);onIr?.(m.destino)}} style={{width:'100%',textAlign:'left',background:'transparent',border:'none',borderTop:'1px solid var(--border)',padding:'10px 8px',cursor:'pointer',fontFamily:'var(--font)'}}>
              <div style={{display:'flex',gap:9}}>
                <div style={{width:28,height:28,borderRadius:8,display:'grid',placeItems:'center',flexShrink:0,background:m.finalizada?'var(--green-soft)':'var(--accent-soft)',color:m.finalizada?'var(--green)':'var(--accent2)'}}>{m.finalizada?'✓':'!'}</div>
                <div style={{minWidth:0}}><div style={{fontSize:11,fontWeight:700,color:'var(--text)'}}>{m.titulo}</div><div style={{fontSize:11,color:'var(--text2)',marginTop:2,whiteSpace:'nowrap',overflow:'hidden',textOverflow:'ellipsis'}}>{m.detalle}</div>{m.fecha&&<div style={{fontSize:9,color:'var(--text3)',marginTop:3}}>{String(m.fecha)}</div>}</div>
              </div>
            </button>
          ))}
          </div>}
        </div>
      )}
    </div>
  )
}

// ═══════════════════════════════════════════════════════
// APP PRINCIPAL
// ═══════════════════════════════════════════════════════
// ── CONTROL PRESUPUESTAL MENSUAL COMPARTIDO ──
const PRESUPUESTO_UNIDADES = ['Industria','Zonas Directas','Mercadeo General']
const PRESUPUESTO_CENTRAL = SHEETS_CONFIG.distribucion
function solicitudPresupuesto(payload) {
  return new Promise((resolve,reject)=>{
    const cb='proli_pres_'+Date.now()+'_'+Math.random().toString(36).slice(2)
    const script=document.createElement('script')
    const timer=setTimeout(()=>finalizar(new Error('Se agotó el tiempo de conexión')),15000)
    let terminado=false
    function finalizar(err,result){if(terminado)return;terminado=true;clearTimeout(timer);delete window[cb];script.remove();err?reject(err):resolve(result)}
    window[cb]=result=>result?.ok===false?finalizar(new Error(result.error||result.mensaje||'Error de Sheets')):finalizar(null,result)
    script.onerror=()=>finalizar(new Error('No se pudo conectar con Google Sheets'))
    script.src=PRESUPUESTO_CENTRAL.url+'?callback='+cb+'&data='+encodeURIComponent(JSON.stringify({...payload,spreadsheetId:PRESUPUESTO_CENTRAL.spreadsheetId}))
    document.head.appendChild(script)
  })
}
async function leerPresupuestoCentral(){
  const res=await fetch(PRESUPUESTO_CENTRAL.url+'?spreadsheetId='+encodeURIComponent(PRESUPUESTO_CENTRAL.spreadsheetId)+'&v='+Date.now(),{cache:'no-store'})
  const json=await res.json()
  if(!json.ok)throw new Error(json.error||'Error leyendo presupuesto')
  return {bolsas:json.data?.bolsa_presupuestal||[],movimientos:json.data?.movimientos_bolsa||[]}
}
function ControlPresupuestalMensual({usuario}) {
  const administrador=usuario.id==='mercadeoGeneral'||usuario.rol==='lider'
  const unidadPropia=usuario.id==='industria'?'Industria':usuario.id==='zonas'?'Zonas Directas':'Mercadeo General'
  const [periodo,setPeriodo]=useState(()=>new Date().toISOString().slice(0,7))
  const [unidad,setUnidad]=useState(administrador?'Todas':unidadPropia)
  const [bolsas,setBolsas]=useState([])
  const [movimientos,setMovimientos]=useState([])
  const [cargando,setCargando]=useState(true)
  const [error,setError]=useState('')
  const [editando,setEditando]=useState(null)
  const [modal,setModal]=useState(false)
  const [valorPresupuesto,setValorPresupuesto]=useState('')
  const [unidadPresupuesto,setUnidadPresupuesto]=useState('Industria')
  const [form,setForm]=useState({fecha:new Date().toISOString().slice(0,10),cliente:'',concepto:'',estado:'Planeado',valor:'',comentario:'',soporte:'',unidad:unidadPropia})
  const refrescar=async()=>{setCargando(true);setError('');try{const d=await leerPresupuestoCentral();setBolsas(d.bolsas);setMovimientos(d.movimientos)}catch(e){setError(e.message)}finally{setCargando(false)}}
  useEffect(()=>{refrescar()},[])
  const presupuestoMes=bolsas.filter(b=>String(b.periodo).slice(0,7)===periodo)
  const gastosMes=movimientos.filter(m=>String(m.periodo).slice(0,7)===periodo)
  const visibles=gastosMes.filter(m=>administrador?(unidad==='Todas'||m.unidad===unidad):m.unidad===unidadPropia)
  const bolsasVisibles=presupuestoMes.filter(b=>administrador?(unidad==='Todas'||b.unidad===unidad):b.unidad===unidadPropia)
  const totalPresupuesto=bolsasVisibles.reduce((a,b)=>a+(Number(b.presupuesto)||0),0)
  const ejecutado=visibles.filter(m=>String(m.estado).toLowerCase()==='ejecutado').reduce((a,m)=>a+(Number(m.valor)||0),0)
  const planeado=visibles.filter(m=>String(m.estado).toLowerCase()!=='ejecutado'&&String(m.estado).toLowerCase()!=='cancelado').reduce((a,m)=>a+(Number(m.valor)||0),0)
  const saldo=totalPresupuesto-ejecutado-planeado
  const inputStyle={padding:'9px 11px',border:'1px solid var(--border2)',borderRadius:9,background:'var(--bg3)',color:'var(--text)',width:'100%',fontFamily:'var(--font)'}
  const abrirNuevo=()=>{setEditando(null);setForm({fecha:periodo+'-01',cliente:'',concepto:'',estado:'Planeado',valor:'',comentario:'',soporte:'',unidad:administrador?(unidad==='Todas'?'Mercadeo General':unidad):unidadPropia});setModal(true)}
  const guardarMovimiento=async()=>{
    if(!form.concepto.trim()||!form.valor||Number(form.valor)<0){alert('Ingresa concepto y valor aproximado válido.');return}
    if(!administrador&&form.unidad!==unidadPropia){alert('Solo puedes registrar gastos de tu unidad.');return}
    if(form.fecha.slice(0,7)!==periodo){alert('La fecha debe corresponder al mes seleccionado.');return}
    const fila={id:editando?.id||('mov_'+Date.now()+'_'+Math.random().toString(36).slice(2)),periodo,unidad:form.unidad,fecha:form.fecha,cliente:form.cliente,concepto:form.concepto,estado:form.estado,valor:Number(form.valor),comentario:form.comentario,soporte:form.soporte,creadoPor:editando?.creadoPor||usuario.nombre}
    try{
      if(editando)await solicitudPresupuesto({accion:'eliminar',hoja:'MOVIMIENTOS_BOLSA',id:editando.id})
      await solicitudPresupuesto({accion:'insertar',hoja:'MOVIMIENTOS_BOLSA',fila})
      setModal(false);await refrescar()
    }catch(e){setError('No se pudo guardar: '+e.message);await refrescar()}
  }
  const borrarMovimiento=async m=>{
    if(!administrador&&m.unidad!==unidadPropia)return
    if(!window.confirm('¿Eliminar este gasto estimado?'))return
    try{await solicitudPresupuesto({accion:'eliminar',hoja:'MOVIMIENTOS_BOLSA',id:m.id});await refrescar()}catch(e){setError(e.message)}
  }
  const guardarPresupuesto=async()=>{
    const n=Number(valorPresupuesto)
    if(!Number.isFinite(n)||n<0||valorPresupuesto===''){alert('Escribe un presupuesto válido');return}
    const existente=presupuestoMes.find(b=>b.unidad===unidadPresupuesto)
    try{
      if(existente)await solicitudPresupuesto({accion:'eliminar',hoja:'BOLSA_PRESUPUESTAL',id:existente.id})
      await solicitudPresupuesto({accion:'insertar',hoja:'BOLSA_PRESUPUESTAL',fila:{id:existente?.id||('bol_'+Date.now()),periodo,unidad:unidadPresupuesto,presupuesto:n}})
      setValorPresupuesto('');await refrescar()
    }catch(e){setError('No se pudo guardar el presupuesto: '+e.message);await refrescar()}
  }
  return <div style={{display:'flex',flexDirection:'column',gap:18}}>
    <div style={{display:'flex',justifyContent:'space-between',alignItems:'center',gap:12,flexWrap:'wrap'}}><div><h2 style={{fontSize:22,fontWeight:800}}>💰 Gastos de presupuesto</h2><p style={{fontSize:12,color:'var(--text3)'}}>Planeación mensual · El historial de meses anteriores se conserva.</p></div><button style={S.btn('var(--accent)','white')} onClick={abrirNuevo}><PlusCircle size={15}/> Registrar actividad</button></div>
    <div style={{display:'flex',gap:10,flexWrap:'wrap',alignItems:'center'}}><label>Mes <input type="month" value={periodo} onChange={e=>setPeriodo(e.target.value)} style={{...inputStyle,width:165,marginLeft:8}}/></label>{administrador&&<label>Unidad <select value={unidad} onChange={e=>setUnidad(e.target.value)} style={{...inputStyle,width:200,marginLeft:8}}><option>Todas</option>{PRESUPUESTO_UNIDADES.map(x=><option key={x}>{x}</option>)}</select></label>}<button onClick={refrescar} style={S.btn('var(--bg3)','var(--text)')}>Actualizar</button></div>
    {error&&<div style={{padding:12,borderRadius:9,background:'var(--red-soft)',color:'var(--red)'}}>{error}</div>}
    {cargando?<p>Sincronizando presupuesto...</p>:<>
      <div style={{display:'grid',gridTemplateColumns:'repeat(auto-fit,minmax(180px,1fr))',gap:12}}><KpiCard icon={DollarSign} label="Presupuesto del mes" value={cop(totalPresupuesto)}/><KpiCard icon={BookOpen} label="Planeado por ejecutar" value={cop(planeado)}/><KpiCard icon={Check} label="Ejecutado" value={cop(ejecutado)}/><KpiCard icon={TrendingUp} label="Saldo disponible" value={cop(saldo)} accent={saldo<0?'var(--red)':'var(--green)'}/></div>
      {administrador&&<div style={{...S.card,padding:18}}><h3 style={{fontWeight:700,marginBottom:12}}>Asignación mensual por unidad</h3><div style={{display:'flex',gap:10,flexWrap:'wrap',alignItems:'end'}}><label>Unidad<select value={unidadPresupuesto} onChange={e=>{setUnidadPresupuesto(e.target.value);setValorPresupuesto(String(presupuestoMes.find(b=>b.unidad===e.target.value)?.presupuesto??''))}} style={{...inputStyle,width:205,marginTop:5}}>{PRESUPUESTO_UNIDADES.map(x=><option key={x}>{x}</option>)}</select></label><label>Presupuesto asignado<input type="number" min="0" value={valorPresupuesto} onChange={e=>setValorPresupuesto(e.target.value)} style={{...inputStyle,width:200,marginTop:5}}/></label><button onClick={guardarPresupuesto} style={S.btn('var(--accent)','white')}>Guardar asignación</button></div><div style={{display:'flex',gap:12,flexWrap:'wrap',marginTop:12,fontSize:12}}>{PRESUPUESTO_UNIDADES.map(x=><span key={x}>{x}: <strong>{cop(Number(presupuestoMes.find(b=>b.unidad===x)?.presupuesto)||0)}</strong></span>)}</div></div>}
      <div style={S.card}><div style={{padding:16,fontWeight:700}}>Registro de actividades · {visibles.length} registros</div><div style={{overflowX:'auto'}}><table style={{width:'100%',borderCollapse:'collapse',minWidth:1050}}><thead><tr>{['Fecha','Unidad','Cliente','Concepto del gasto','Estado','Valor aproximado','Saldo después','Comentario / ajuste','Correo / soporte','Acciones'].map(h=><th key={h} style={S.th}>{h}</th>)}</tr></thead><tbody>{visibles.slice().sort((a,b)=>String(a.fecha).localeCompare(String(b.fecha))).map((m,i,arr)=>{const saldoFila=totalPresupuesto-arr.slice(0,i+1).filter(x=>x.estado!=='Cancelado').reduce((a,x)=>a+(Number(x.valor)||0),0);return <tr key={m.id}><td style={S.td}>{String(m.fecha).slice(0,10)}</td><td style={S.td}>{m.unidad}</td><td style={S.td}>{m.cliente}</td><td style={S.td}>{m.concepto}</td><td style={S.td}><Badge label={m.estado}/></td><td style={S.td}>{cop(Number(m.valor)||0)}</td><td style={S.td}>{cop(saldoFila)}</td><td style={S.td}>{m.comentario}</td><td style={S.td}>{m.soporte}</td><td style={S.td}><div style={{display:'flex',gap:7}}><button onClick={()=>{setEditando(m);setForm({...m,valor:String(m.valor)});setModal(true)}} title="Editar" style={S.btn('var(--bg3)','var(--text)')}><Edit2 size={13}/></button><button onClick={()=>borrarMovimiento(m)} title="Eliminar" style={S.btn('var(--red-soft)','var(--red)')}><Trash2 size={13}/></button></div></td></tr>})}{!visibles.length&&<tr><td colSpan={10} style={{padding:24,textAlign:'center',color:'var(--text3)'}}>Sin actividades para este mes.</td></tr>}</tbody></table></div></div>
    </>}
    {modal&&<Modal title={editando?'Editar actividad':'Registrar gasto estimado'} onClose={()=>setModal(false)} wide><div style={{display:'grid',gridTemplateColumns:'1fr 1fr',gap:12}}>{administrador&&<Field label="Unidad"><select value={form.unidad} onChange={e=>setForm({...form,unidad:e.target.value})} style={inputStyle}>{PRESUPUESTO_UNIDADES.map(x=><option key={x}>{x}</option>)}</select></Field>}<Field label="Fecha"><input type="date" value={form.fecha} onChange={e=>setForm({...form,fecha:e.target.value})} style={inputStyle}/></Field><Field label="Cliente"><input value={form.cliente} onChange={e=>setForm({...form,cliente:e.target.value})} style={inputStyle}/></Field><Field label="Concepto del gasto"><input value={form.concepto} onChange={e=>setForm({...form,concepto:e.target.value})} style={inputStyle}/></Field><Field label="Estado"><select value={form.estado} onChange={e=>setForm({...form,estado:e.target.value})} style={inputStyle}><option>Planeado</option><option>Ejecutado</option><option>Cancelado</option></select></Field><Field label="Valor aproximado"><input type="number" min="0" value={form.valor} onChange={e=>setForm({...form,valor:e.target.value})} style={inputStyle}/></Field><Field label="Comentario / ajuste"><input value={form.comentario} onChange={e=>setForm({...form,comentario:e.target.value})} style={inputStyle}/></Field><Field label="Correo / soporte"><input value={form.soporte} onChange={e=>setForm({...form,soporte:e.target.value})} style={inputStyle}/></Field></div><div style={{display:'flex',justifyContent:'flex-end',gap:10,marginTop:20}}><button onClick={()=>setModal(false)} style={S.btn('var(--bg3)','var(--text)')}>Cancelar</button><button onClick={guardarMovimiento} style={S.btn('var(--accent)','white')}>Guardar actividad</button></div></Modal>}
  </div>
}

export default function App() {
  const [usuario, setUsuario] = useState(() => { const previo=getSessionUser(); if(!previo) return null; const vigente=USUARIOS.find(u=>u.id===previo.id); return vigente ? {...previo,nombre:vigente.nombre,rol:vigente.rol,color:vigente.color} : null })
  const pestanaInicial = u => u?.rol==='lider' ? 'tableroEquipo' : u?.rol==='mercadeo' ? 'dashboard' : 'miSemana'
  const [tab, setTab] = useState(()=>pestanaInicial(getSessionUser()))
  const [importResult, setImportResult] = useState(null)
  const [importando, setImportando] = useState(false)
  const [chatOpen, setChatOpen] = useState(false)
  const [sheetsLoading, setSheetsLoading] = useState(false)
  const [sheetsSync, setSheetsSync] = useState(null)
  const [sidebarOpen, setSidebarOpen] = useState(true)
  const [detalleGastosMes, setDetalleGastosMes] = useState('')
  const [mostrarGuiaIOS, setMostrarGuiaIOS] = useState(false)
  const [deferredInstallPrompt, setDeferredInstallPrompt] = useState(null)
  const [appInstalada, setAppInstalada] = useState(
    () => window.matchMedia?.('(display-mode: standalone)').matches || window.navigator.standalone === true
  )

  const esIOS = /iPad|iPhone|iPod/.test(navigator.userAgent) ||
    (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1)

  const esStandalone = () =>
    window.matchMedia?.('(display-mode: standalone)').matches ||
    window.navigator.standalone === true

  const loadUser = (uid) => {
    if(!uid) { _currentUserKey = STORAGE_KEY; return load() }
    _currentUserKey = getStorageKey(uid)
    try { const d=localStorage.getItem(_currentUserKey); return d?JSON.parse(d):load() } catch { return load() }
  }
  const [data, setData] = useState(()=>loadUser(usuario?.id))

  useEffect(()=>{
    if(esStandalone()) setAppInstalada(true)

    const onBeforeInstallPrompt = e => {
      e.preventDefault()
      setDeferredInstallPrompt(e)
    }

    const onAppInstalled = () => {
      setAppInstalada(true)
      setDeferredInstallPrompt(null)
      setMostrarGuiaIOS(false)
    }

    window.addEventListener('beforeinstallprompt', onBeforeInstallPrompt)
    window.addEventListener('appinstalled', onAppInstalled)

    return () => {
      window.removeEventListener('beforeinstallprompt', onBeforeInstallPrompt)
      window.removeEventListener('appinstalled', onAppInstalled)
    }
  },[])

  // Revisa nuevas versiones al abrir, al volver a PROLI y cada 30 minutos.
  useEffect(()=>{
    const revisarActualizacion = async () => {
      try {
        if(!('serviceWorker' in navigator)) return
        const registro = await navigator.serviceWorker.getRegistration()
        if(registro) await registro.update()
      } catch(e) {
        console.log('PROLI: revisión de actualización pendiente.', e)
      }
    }

    const alVolver = () => {
      if(document.visibilityState === 'visible') revisarActualizacion()
    }

    revisarActualizacion()
    const intervalo = setInterval(revisarActualizacion, 30 * 60 * 1000)
    document.addEventListener('visibilitychange', alVolver)
    window.addEventListener('focus', revisarActualizacion)

    return () => {
      clearInterval(intervalo)
      document.removeEventListener('visibilitychange', alVolver)
      window.removeEventListener('focus', revisarActualizacion)
    }
  },[])

  const instalarPROLI = async () => {
    if(appInstalada || esStandalone()) {
      setAppInstalada(true)
      return
    }

    if(esIOS) {
      setMostrarGuiaIOS(true)
      return
    }

    if(!deferredInstallPrompt) {
      alert('Para instalar PROLI, abre esta página en Chrome o Edge y busca “Instalar aplicación” o “Agregar a pantalla de inicio” en el menú del navegador.')
      return
    }

    try {
      await deferredInstallPrompt.prompt()
      const choice = await deferredInstallPrompt.userChoice
      if(choice?.outcome === 'accepted') setAppInstalada(true)
      setDeferredInstallPrompt(null)
    } catch(e) {
      console.error('Error instalando PROLI:', e)
      alert('No se pudo abrir el instalador de PROLI Marketing 360 en este navegador.')
    }
  }

  useEffect(()=>{
    if(!usuario) return
    const uidCarga = usuario.rol==='lider' ? 'distribucion' : usuario.id
    setData(loadUser(uidCarga))
    if(SHEETS_CONFIG[uidCarga]?.enabled) {
      setSheetsLoading(true)
      setSheetsSync('syncing')
      const loadTimeout = setTimeout(() => setSheetsLoading(false), 5000)
      Promise.all([
        cargarDesdeSheets(uidCarga),
        uidCarga==='distribucion' ? Promise.resolve(null) : cargarDesdeSheets('distribucion'),
      ]).then(([sheetDataPropio, central]) => {
        const sheetData = sheetDataPropio
        // Tareas y proyectos salen SIEMPRE del archivo central.
        if(sheetData && central) TIPOS_TAREAS.forEach(k => { sheetData[k] = central[k] || [] })
        clearTimeout(loadTimeout)
        setSheetsLoading(false)
        if(sheetData) {
          // Salvaguarda: si Sheets devuelve presupuestos vacío pero localmente
          // ya teníamos datos, conservar los locales (evita pérdida por
          // desajuste de nombres de columna en el backend de Sheets)
          const localActual = loadUser(uidCarga)
          if((!sheetData.presupuestos || sheetData.presupuestos.length===0) && localActual.presupuestos?.length>0) {
            sheetData.presupuestos = localActual.presupuestos
          }
          if((!sheetData.proyectos || sheetData.proyectos.length===0) && localActual.proyectos?.length>0) {
            sheetData.proyectos = localActual.proyectos
          }
          if((!sheetData.tareasAsignadas || sheetData.tareasAsignadas.length===0) && localActual.tareasAsignadas?.length>0) {
            sheetData.tareasAsignadas = localActual.tareasAsignadas
          }
          setData(sheetData)
          _currentUserKey = getStorageKey(uidCarga)
          localStorage.setItem(_currentUserKey, JSON.stringify(sheetData))
          setSheetsSync('ok')
        } else {
          setSheetsSync('error')
        }
      })
    }
  },[usuario?.id])

  const saveUser = (d, opts={}) => {
    if(!usuario) return
    _currentUserKey = getStorageKey(usuario.id)
    localStorage.setItem(_currentUserKey, JSON.stringify(d))
    if(SHEETS_CONFIG[usuario.id]?.enabled && opts.insertar) {
      setSheetsSync('syncing')
      insertarFilaSheets(usuario.id, opts.tipo, opts.insertar)
        .then(()=>setSheetsSync('ok'))
        .catch(()=>setSheetsSync('error'))
    }
    if(SHEETS_CONFIG[usuario.id]?.enabled && opts.eliminar) {
      setSheetsSync('syncing')
      eliminarFilaSheets(usuario.id, opts.tipo, opts.eliminar)
        .then(()=>setSheetsSync('ok'))
        .catch(()=>setSheetsSync('error'))
    }
  }

  const setDataUser = (d, opts={}) => { setData(d); saveUser(d, opts) }
  window._sheetsSyncFn = (d, opts) => saveUser(d, opts)

  const cerrarSesion = () => { localStorage.removeItem(AUTH_KEY); setUsuario(null); setTab('dashboard') }

  const handleFile = e => {
    const file=e.target.files[0]; if(!file) return
    setImportando(true); setImportResult(null)
    parsearExcel(file,data,setDataUser,result=>{setImportResult(result);setImportando(false)})
    e.target.value=''
  }
  const totalImp = importResult?Object.values(importResult.importados).reduce((s,n)=>s+n,0):0

  if(!usuario) return <LoginScreen onLogin={u=>{setUsuario(u);setTab(pestanaInicial(u))}}/>

  if(sheetsLoading) return (
    <div style={{minHeight:'100vh',display:'flex',flexDirection:'column',alignItems:'center',justifyContent:'center',background:'linear-gradient(135deg,#13203f 0%,#1c3a6e 100%)',gap:20}}>
      <div style={{width:64,height:64,borderRadius:18,overflow:'hidden',display:'flex',alignItems:'center',justifyContent:'center',boxShadow:'0 8px 32px rgba(36,87,214,0.3)',background:'#fff'}}>
        <img src="/pwa-512x512.png" onError={e=>{e.currentTarget.onerror=null;e.currentTarget.src="/proli-mascota.png"}} alt="PROLI" style={{width:'100%',height:'100%',objectFit:'cover'}}/>
      </div>
      <div style={{textAlign:'center'}}>
        <div style={{fontWeight:900,fontSize:22,color:'#fff',marginBottom:2,letterSpacing:'-0.02em'}}>PROLI Marketing 360</div>
        <div style={{fontSize:11,fontWeight:700,color:'#93c5fd',marginBottom:6}}>Prolub Marketing Intelligence</div>
        <div style={{fontSize:13,color:'rgba(255,255,255,0.6)'}}>Sincronizando datos de <strong style={{color:'#ff8a5c'}}>{usuario.nombre}</strong>...</div>
      </div>
      <div style={{width:220,height:5,background:'var(--bg3)',borderRadius:4,overflow:'hidden'}}>
        <div style={{height:'100%',background:'var(--accent)',borderRadius:4,animation:'loadbar 1.8s ease-in-out infinite'}}/>
      </div>
      <button onClick={()=>setSheetsLoading(false)} style={{fontSize:12,color:'rgba(255,255,255,0.5)',background:'rgba(255,255,255,0.08)',border:'1px solid rgba(255,255,255,0.15)',borderRadius:8,padding:'7px 18px',cursor:'pointer',fontFamily:'var(--font)',marginTop:4}}>
        Entrar sin sincronizar →
      </button>
      <style>{`@keyframes loadbar{0%{width:0%;margin-left:0}50%{width:60%;margin-left:20%}100%{width:0%;margin-left:100%}}`}</style>
    </div>
  )

  const esLider = usuario.rol==='lider'
  const esPresupuesto = usuario.rol==='presupuesto'
  const esColaborador = usuario.rol==='colaborador'
  const esMercadeoGeneral = usuario.rol==='mercadeo'

  const TABS_LIDER = [
    {id:'tableroEquipo',label:'Tablero del equipo',icon:Users},
    {id:'indicadores',label:'Indicadores',icon:TrendingUp},
    {id:'dashboardFinanciero',label:'Dashboard financiero',icon:LayoutDashboard},
    {id:'dashboardEquipo',label:'Dashboard de tiempos',icon:BarChart2},
    {id:'asignarTareas',label:'Tareas asignadas',icon:ListTodo},
    {id:'tareasProyectos',label:'Proyectos y subtareas',icon:BookOpen},
    {id:'notificaciones',label:'Notificaciones',icon:Bell},
    {id:'controlPresupuestal',label:'Gastos de presupuesto',icon:DollarSign},
    {id:'resumenMes',label:'Resumen del mes (PDF)',icon:FileText},
    {id:'parrillas',label:'Parrillas de contenido',icon:Megaphone},
  ]
  const TABS_PRES = [
    {id:'miSemana',label:'Mi semana',icon:CalendarDays},
    {id:'dashboard',label:'Presupuesto Consolidado',icon:DollarSign},
    {id:'controlPresupuestal',label:'Gastos de presupuesto',icon:DollarSign},
    {id:'tareasasignadas',label:'Tareas Asignadas',icon:ListTodo},
    {id:'asignarTareas',label:'Asignar tarea',icon:Send},
    {id:'tareasProyectos',label:'Proyectos y Subtareas',icon:BookOpen},
    {id:'parrillas',label:'Parrillas de contenido',icon:Megaphone},
  ]
  const TABS_COLAB = [
    {id:'miSemana',label:'Mi semana',icon:CalendarDays},
    {id:'tareasasignadas',label:'Tareas Asignadas',icon:ListTodo},
    {id:'asignarTareas',label:'Asignar tarea',icon:Send},
    {id:'tareasProyectos',label:'Proyectos y Subtareas',icon:BookOpen},
    {id:'parrillas',label:'Parrillas de contenido',icon:Megaphone},
  ]
  const TABS_MERCADEO_GENERAL = [
    {id:'dashboard',label:'Dashboard financiero',icon:LayoutDashboard},
    {id:'inversiones',label:'Inversiones',icon:TrendingUp},
    {id:'ventas',label:'Venta consolidada',icon:ShoppingCart},
    {id:'presupuesto',label:'Presupuesto',icon:DollarSign},
    {id:'detalleGastos',label:'Detalle de gastos',icon:ListTodo},
    {id:'controlPresupuestal',label:'Gastos de presupuesto',icon:DollarSign},
    {id:'resumenMes',label:'Resumen del mes (PDF)',icon:FileText},
    {id:'parrillas',label:'Parrillas de contenido',icon:Megaphone},
  ]
  const responsableActualMenu = nombrePersonaPorUsuario(usuario)
  const tareasAsignadasUsuario = (data.tareasAsignadas||[]).filter(
    t => normalizarNombreResponsable(t.responsable) === normalizarNombreResponsable(responsableActualMenu)
  )
  const tareasAsignadasCount = !esLider&&!esPresupuesto&&!esColaborador&&!esMercadeoGeneral
    ? tareasAsignadasUsuario.filter(p=>p.estado!=='Finalizada'&&p.estado!=='Cancelada'&&p.estado!=='Listo').length
    : 0
  const TABS_NORMAL = [
    {id:'miSemana', label:'Mi semana', icon:CalendarDays},
    {id:'tareasasignadas', label:'Tareas Asignadas', icon:ListTodo, badge:tareasAsignadasCount},
    {id:'asignarTareas', label:'Asignar tarea', icon:Send},
    {id:'tareasProyectos', label:'Proyectos y Subtareas', icon:BookOpen},
    {id:'dashboard',  label:'Dashboard',   icon:LayoutDashboard},
    {id:'inversiones',label:'Inversiones', icon:TrendingUp},
    {id:'ventas',     label:'Ventas',      icon:ShoppingCart},
    {id:'planes',     label:'Planes Q',    icon:BookOpen},
    {id:'presupuesto',label:'Presupuesto', icon:DollarSign},
    {id:'detalleGastos',label:'Detalle de gastos',icon:ListTodo},
    {id:'pendientes', label:'Pendientes',  icon:ListTodo},
    {id:'apoyocierre', label:'Apoyo Cierre', icon:DollarSign},
    {id:'controlPresupuestal',label:'Gastos de presupuesto',icon:DollarSign},
    {id:'resumenMes',label:'Resumen del mes (PDF)',icon:FileText},
    {id:'parrillas',label:'Parrillas de contenido',icon:Megaphone},
  ]
  const tabs = esLider?TABS_LIDER:esPresupuesto?TABS_PRES:esColaborador?TABS_COLAB:esMercadeoGeneral?TABS_MERCADEO_GENERAL:TABS_NORMAL

  return (
    <div style={{minHeight:'100vh',display:'flex',flexDirection:'column',background:'var(--bg)'}}>
      <style>{`
        :root {
          --sidebar-bg: #13203f;
          --sidebar-bg2: #1c2c55;
          --accent: #2457d6;
          --accent2: #1f4fc4;
          --accent-soft: rgba(36,87,214,0.10);
          --accent-gradient: linear-gradient(135deg, #2457d6 0%, #0ea5e9 100%);
          --kpi1: linear-gradient(135deg,#2457d6,#0ea5e9);
          --bg: #f2f4f8;
          --gulf: #f15a22;
          --gulf-soft: rgba(241,90,34,0.10);
          --teal: #0d9488;
          --teal-soft: rgba(13,148,136,0.10);
        }
        @media (max-width: 760px) {
          .app-main { padding: 16px 12px 82px !important; }
          .app-topbar { padding: 0 10px !important; }
          .app-topbar > div:nth-of-type(1) span:last-child { display:none; }
          .app-topbar button span { max-width:88px; overflow:hidden; text-overflow:ellipsis; white-space:nowrap; }
          .app-sidebar {
            position:fixed !important; left:0 !important; right:0 !important; bottom:0 !important; top:auto !important;
            width:100% !important; height:64px !important; z-index:50 !important; flex-direction:row !important;
            padding:6px !important; justify-content:space-around !important; box-shadow:0 -4px 18px rgba(30,16,64,.18) !important;
          }
          .app-sidebar button { flex:1 !important; min-width:0 !important; margin:0 2px !important; padding:8px 4px !important; justify-content:center !important; border-left:none !important; }
          .app-sidebar button span { display:none !important; }
          button, select, input { min-height:40px; }
        }
        @media print {
          .app-sidebar,.app-topbar { display:none !important; }
          .app-main { padding:0 !important; overflow:visible !important; }
          body { background:white !important; }
        }
      `}</style>
      {/* TOPBAR */}
      <header className="app-topbar" style={{background:'var(--sidebar-bg)',padding:'0 20px',display:'flex',alignItems:'center',height:56,gap:14,position:'sticky',top:0,zIndex:20,boxShadow:'0 2px 16px rgba(19,32,63,0.25)'}}>
        <button onClick={()=>setSidebarOpen(o=>!o)} style={{width:34,height:34,borderRadius:9,background:'rgba(255,255,255,0.1)',border:'1px solid rgba(255,255,255,0.15)',display:'flex',alignItems:'center',justifyContent:'center',cursor:'pointer',flexShrink:0}}>
          <BarChart2 size={15} color="rgba(255,255,255,0.8)"/>
        </button>
        <div style={{display:'flex',alignItems:'center',gap:9}}>
          <div style={{width:32,height:32,borderRadius:9,overflow:'hidden',background:'#fff',boxShadow:'0 2px 8px rgba(108,63,196,0.4)',flexShrink:0}}>
            <img src="/pwa-512x512.png" onError={e=>{e.currentTarget.onerror=null;e.currentTarget.src="/proli-mascota.png"}} alt="PROLI" style={{width:'100%',height:'100%',objectFit:'cover'}}/>
          </div>
          <div style={{display:'flex',flexDirection:'column',lineHeight:1.05}}>
            <span style={{fontWeight:900,fontSize:15,color:'#fff',letterSpacing:'-0.02em'}}>PROLI Marketing 360</span>
            <span style={{color:'rgba(255,255,255,0.58)',fontSize:9.5,fontWeight:600}}>Prolub Marketing Intelligence</span>
          </div>
        </div>
        <div style={{marginLeft:'auto',display:'flex',alignItems:'center',gap:8}}>
          {sheetsSync==='syncing'&&(
            <div style={{display:'flex',alignItems:'center',gap:6,background:'rgba(217,119,6,0.1)',border:'1px solid rgba(217,119,6,0.3)',borderRadius:20,padding:'4px 12px'}}>
              <span style={{fontSize:11,color:'var(--orange)',fontWeight:600,animation:'spin 1s linear infinite',display:'inline-block'}}>↻</span>
              <span style={{fontSize:11,color:'var(--orange)',fontWeight:500}}>Sincronizando...</span>
            </div>
          )}
          {sheetsSync==='error'&&(
            <button onClick={()=>{setSheetsSync('syncing');cargarDesdeSheets(usuario.id).then(sd=>{if(sd){setData(sd);localStorage.setItem(getStorageKey(usuario.id),JSON.stringify(sd));setSheetsSync('ok')}else setSheetsSync('error')})}} style={{display:'flex',alignItems:'center',gap:6,background:'rgba(224,60,60,0.1)',border:'1px solid rgba(224,60,60,0.3)',borderRadius:20,padding:'4px 12px',cursor:'pointer',fontFamily:'var(--font)'}}>
              <span style={{fontSize:11,color:'var(--red)',fontWeight:600}}>✗ Sin conexión — Reintentar</span>
            </button>
          )}
          {!appInstalada&&(
            <button
              onClick={instalarPROLI}
              title={esIOS?'Cómo instalar PROLI en iPhone/iPad':'Instalar PROLI Marketing 360'}
              style={{
                display:'flex',alignItems:'center',gap:7,
                background:(deferredInstallPrompt||esIOS)?'linear-gradient(135deg,#f15a22,#ff8a5c)':'rgba(255,255,255,0.10)',
                color:'#fff',border:'1px solid rgba(255,255,255,.18)',
                borderRadius:20,padding:'6px 12px',cursor:'pointer',
                fontFamily:'var(--font)',fontSize:11,fontWeight:700,
                boxShadow:(deferredInstallPrompt||esIOS)?'0 4px 14px rgba(168,85,247,.28)':'none'
              }}>
              <Download size={13}/>
              <span>{esIOS?'Instalar en iPhone':deferredInstallPrompt?'Instalar PROLI':'Instalar'}</span>
            </button>
          )}
          <CampanaNotificaciones usuario={usuario} data={data} onIr={setTab}/>
          <div style={{display:'flex',alignItems:'center',gap:7,background:'rgba(255,255,255,0.12)',border:'1px solid rgba(255,255,255,0.18)',borderRadius:20,padding:'5px 14px'}}>
            <div style={{width:8,height:8,borderRadius:'50%',background:usuario.color,boxShadow:'0 0 6px '+usuario.color}}/>
            <span style={{fontSize:12,fontWeight:600,color:'#fff'}}>{usuario.nombre}</span>
            {sheetsSync==='ok'&&<span style={{fontSize:10,color:'#4ade80',fontWeight:600}}>✓</span>}
          </div>
          <style>{`@keyframes spin{from{transform:rotate(0deg)}to{transform:rotate(360deg)}}`}</style>
          <button onClick={cerrarSesion} style={{fontSize:11,color:'rgba(255,255,255,0.5)',background:'none',border:'none',cursor:'pointer',padding:'4px 8px',fontFamily:'var(--font)',letterSpacing:'0.02em'}}>Salir</button>
        </div>
      </header>

      <div style={{display:'flex',flex:1,overflow:'hidden'}}>
        {/* SIDEBAR OSCURO */}
        <aside className="app-sidebar" style={{width:sidebarOpen?220:60,flexShrink:0,background:'var(--sidebar-bg)',display:'flex',flexDirection:'column',padding:'16px 0',gap:2,transition:'width 0.22s cubic-bezier(.4,0,.2,1)',overflow:'hidden',position:'sticky',top:52,height:'calc(100vh - 52px)',boxShadow:'4px 0 24px rgba(30,16,64,0.18)'}}>
          {tabs.map(t=>{ const Icon=t.icon; const active=tab===t.id; return (
            <button key={t.id} onClick={()=>{if(t.id==='detalleGastos') setDetalleGastosMes('');setTab(t.id)}} title={t.label} style={{display:'flex',alignItems:'center',gap:11,padding:sidebarOpen?'10px 18px':'10px 0',justifyContent:sidebarOpen?'flex-start':'center',margin:'0 8px',borderRadius:10,fontSize:13,fontWeight:active?600:400,background:active?'rgba(255,255,255,0.13)':'transparent',color:active?'#fff':'rgba(255,255,255,0.55)',border:'none',cursor:'pointer',fontFamily:'var(--font)',whiteSpace:'nowrap',position:'relative',transition:'all 0.15s',borderLeft:active?'3px solid #f15a22':'3px solid transparent'}}>
              <Icon size={16} style={{flexShrink:0,color:active?'#ff8a5c':'rgba(255,255,255,0.5)'}}/>
              {sidebarOpen&&<span style={{overflow:'hidden',textOverflow:'ellipsis'}}>{t.label}</span>}
              {t.badge>0&&<span style={{background:'#f15a22',color:'#fff',borderRadius:10,fontSize:9,fontWeight:700,padding:'1px 6px',marginLeft:'auto',flexShrink:0}}>{t.badge}</span>}
            </button>
          )})}
        </aside>

        {/* CONTENIDO */}
        <main className="app-main" style={{flex:1,padding:'24px 28px',overflowY:'auto',minWidth:0}}>
        <div key={tab+usuario.id}>
          {tab==='parrillas' && <ParrillasContenido usuario={usuario}/>}
          {tab==='resumenMes' && <ResumenMensual usuario={usuario}/>}
          {!esColaborador && tab==='controlPresupuestal' && <ControlPresupuestalMensual usuario={usuario}/>}
          {esLider && tab==='dashboardEquipo' && <DashboardLider initialTab="equipo" hideTabs/>}
          {esLider && tab==='dashboardFinanciero' && <DashboardLider initialTab="dashboard" hideTabs/>}
          {esLider && tab==='asignarTareas' && <AsignarTareasEquipo usuario={usuario}/>}
          {esLider && tab==='notificaciones' && <NotificacionesEquipo/>}
          {esLider && tab==='tareasProyectos' && <TareasYProyectos data={data} setData={setDataUser} usuario={usuario}/>}
          {esLider && tab==='tableroEquipo' && <TableroEquipo/>}
          {esLider && tab==='indicadores' && <IndicadoresEquipo/>}
          {!esLider && !esMercadeoGeneral && tab==='miSemana' && <MiSemana data={data} usuario={usuario} onIr={setTab}/>}
          {esPresupuesto && tab==='dashboard' && <PresupuestoConsolidado/>}
          {esPresupuesto && tab==='tareasasignadas' && <TareasAsignadas data={data} setData={setDataUser} usuario={usuario}/>}
          {esPresupuesto && tab==='asignarTareas' && <AsignarTareasEquipo usuario={usuario}/>}
          {esPresupuesto && tab==='tareasProyectos' && <TareasYProyectos data={data} setData={setDataUser} usuario={usuario}/>}
          {esColaborador && (
            <>
              {tab==='tareasasignadas' && <TareasAsignadas data={data} setData={setDataUser} usuario={usuario}/>}
              {tab==='asignarTareas' && <AsignarTareasEquipo usuario={usuario}/>}
              {tab==='tareasProyectos' && <TareasYProyectos data={data} setData={setDataUser} usuario={usuario}/>}
            </>
          )}
          {esMercadeoGeneral && (
            <>
              {tab==='dashboard'    && <Dashboard    data={data}/>}
              {tab==='inversiones' && <Inversiones  data={data} setData={setDataUser}/>}
              {tab==='ventas'      && <Ventas       data={data} setData={setDataUser}/>}
              {tab==='presupuesto' && <Presupuesto data={data} setData={setDataUser} onIrDetalle={mes=>{setDetalleGastosMes(mes||'');setTab('detalleGastos')}}/>}
              {tab==='detalleGastos' && <DetalleGastos data={data} setData={setDataUser} mesInicial={detalleGastosMes} onVolver={()=>{setDetalleGastosMes('');setTab('presupuesto')}}/>}
            </>
          )}
          {!esLider&&!esPresupuesto&&!esColaborador&&!esMercadeoGeneral&&(
            <>
              {(()=>{
                const tareasLider = (data.tareasAsignadas||[]).filter(
                  p =>
                    normalizarNombreResponsable(p.responsable) === normalizarNombreResponsable(nombrePersonaPorUsuario(usuario)) &&
                    p.estado!=='Finalizada' &&
                    p.estado!=='Listo' &&
                    p.estado!=='Cancelado'
                )
                if(tareasLider.length===0||tab==='miSemana') return null
                return (
                  <div style={{background:'rgba(36,87,214,0.08)',border:'1px solid rgba(36,87,214,0.25)',borderRadius:12,padding:'12px 18px',marginBottom:8,display:'flex',alignItems:'center',gap:12,cursor:'pointer'}} onClick={()=>setTab('tareasasignadas')}>
                    <div style={{width:32,height:32,borderRadius:8,background:'var(--accent)',display:'flex',alignItems:'center',justifyContent:'center',fontSize:16,flexShrink:0}}>📋</div>
                    <div style={{flex:1}}>
                      <div style={{fontWeight:600,fontSize:13,color:'var(--accent2)'}}>Tienes {tareasLider.length} actividad{tareasLider.length>1?'es':''} asignada{tareasLider.length>1?'s':''} pendiente{tareasLider.length>1?'s':''}</div>
                      <div style={{fontSize:11,color:'var(--text3)',marginTop:2}}>{tareasLider.map(t=>t.nombre||t.tarea).slice(0,2).join(' · ')}{tareasLider.length>2?' · ...':''} — Clic para ver</div>
                    </div>
                    <span style={{fontSize:20,color:'var(--accent2)'}}>→</span>
                  </div>
                )
              })()}
              {tab==='dashboard'        &&<Dashboard         data={data}/>}
              {tab==='inversiones'     &&<Inversiones       data={data} setData={setDataUser}/>}
              {tab==='ventas'          &&<Ventas            data={data} setData={setDataUser}/>}
              {tab==='planes'          &&<Planes            data={data} setData={setDataUser}/>}
              {tab==='presupuesto'     &&<Presupuesto data={data} setData={setDataUser} onIrDetalle={mes=>{setDetalleGastosMes(mes||'');setTab('detalleGastos')}}/>}
              {tab==='detalleGastos'    &&<DetalleGastos data={data} setData={setDataUser} mesInicial={detalleGastosMes} onVolver={()=>{setDetalleGastosMes('');setTab('presupuesto')}}/>}
              {tab==='pendientes'      &&<Pendientes        data={data} setData={setDataUser}/>}
              {tab==='apoyocierre'     &&<ApoyoCierre       data={data} setData={setDataUser} usuario={usuario}/>}
              {tab==='tareasasignadas' &&<TareasAsignadas   data={data} setData={setDataUser} usuario={usuario}/>}
              {tab==='asignarTareas'   &&<AsignarTareasEquipo usuario={usuario}/>}
              {tab==='tareasProyectos'  &&<TareasYProyectos   data={data} setData={setDataUser} usuario={usuario}/>}
            </>
          )}
        </div>
        </main>
      </div>

      {!esLider&&!esPresupuesto&&(
        <footer style={{padding:'12px 28px',borderTop:'1px solid var(--border)',display:'flex',justifyContent:'space-between',alignItems:'center',flexWrap:'wrap',gap:8}}>
          <span style={{fontSize:11,color:'var(--text3)'}}>Datos de <strong style={{color:usuario.color}}>{usuario.nombre}</strong> — guardados en tu navegador</span>
          <div style={{display:'flex',gap:10,alignItems:'center',flexWrap:'wrap'}}>
            <label style={{...S.btn('var(--accent-soft)','var(--accent2)'),fontSize:12,padding:'5px 14px',border:'1px solid rgba(108,99,255,0.25)',cursor:'pointer'}}>
              ↑ Importar Excel<input type="file" accept=".xlsx,.xls" onChange={handleFile} style={{display:'none'}}/>
            </label>
            <button onClick={()=>exportarExcel(data)} style={{...S.btn('var(--green-soft)','var(--green)'),fontSize:12,padding:'5px 14px',border:'1px solid rgba(61,214,140,0.2)'}}>
              <Download size={13}/> Exportar Excel
            </button>
            {SHEETS_CONFIG[usuario?.id]?.enabled&&(
              <button onClick={()=>{
                setSheetsSync('syncing')
                cargarDesdeSheets(usuario.id).then(sd=>{
                  if(sd){setData(sd);localStorage.setItem(getStorageKey(usuario.id),JSON.stringify(sd));setSheetsSync('ok')}
                  else setSheetsSync('error')
                })
              }} style={{...S.btn('rgba(6,182,212,0.15)','#06b6d4'),fontSize:12,padding:'5px 14px',border:'1px solid rgba(6,182,212,0.3)'}}>
                ↻ Recargar Sheets
              </button>
            )}
            {SHEETS_CONFIG[usuario?.id]?.enabled&&(
              <button onClick={async ()=>{
                setSheetsSync('syncing')
                const tipos=['inversiones','ventas','presupuestos','gastosPresupuesto','planes','apoyoCierre','redenciones','pendientes','tareasAsignadas','proyectos']
                for(const t of tipos){
                  guardarEnSheets(usuario.id,t,data[t]||[])
                  await new Promise(r=>setTimeout(r,600))
                }
                setTimeout(()=>setSheetsSync('ok'),2000)
              }} disabled={sheetsSync==='syncing'} style={{...S.btn('rgba(168,139,250,0.15)','#a78bfa'),fontSize:12,padding:'5px 14px',border:'1px solid rgba(168,139,250,0.3)',opacity:sheetsSync==='syncing'?0.6:1}}>
                {sheetsSync==='syncing'?'⏳ Subiendo...':'↑ Subir todo a Sheets'}
              </button>
            )}
            <button onClick={()=>{if(confirm('¿Borrar tus datos?')){localStorage.removeItem(getStorageKey(usuario.id));_currentUserKey=STORAGE_KEY;window.location.reload()}}} style={{fontSize:11,color:'var(--text3)',background:'none',border:'none',cursor:'pointer',padding:'4px 8px',fontFamily:'var(--font)'}}>Resetear</button>
          </div>
        </footer>
      )}

      {mostrarGuiaIOS&&(
        <Modal title="Instalar PROLI en iPhone" onClose={()=>setMostrarGuiaIOS(false)}>
          <div style={{display:'flex',flexDirection:'column',gap:16}}>
            <div style={{display:'flex',alignItems:'center',gap:12,padding:'12px 14px',background:'var(--accent-soft)',borderRadius:12}}>
              <img src="/pwa-512x512.png" onError={e=>{e.currentTarget.onerror=null;e.currentTarget.src="/proli-mascota.png"}} alt="PROLI" style={{width:48,height:48,borderRadius:12,objectFit:'cover',background:'#fff'}}/>
              <div><div style={{fontWeight:800,fontSize:15}}>PROLI Marketing 360</div><div style={{fontSize:11,color:'var(--text3)',marginTop:2}}>Instálala como app en tu pantalla de inicio.</div></div>
            </div>
            {[
              ['1','Abre PROLI en Safari','Si estás en otro navegador, abre este mismo enlace en Safari.'],
              ['2','Toca Compartir ↑','Usa el botón Compartir de Safari.'],
              ['3','Agregar a pantalla de inicio','Busca y toca “Agregar a pantalla de inicio”.'],
              ['4','Toca Agregar','PROLI aparecerá en tu iPhone como una aplicación.'],
            ].map(([n,ti,de])=>(
              <div key={n} style={{display:'flex',gap:12,alignItems:'flex-start',padding:'8px 0',borderBottom:'1px solid var(--border)'}}>
                <div style={{width:28,height:28,borderRadius:9,background:'var(--accent)',color:'#fff',display:'flex',alignItems:'center',justifyContent:'center',fontSize:12,fontWeight:800,flexShrink:0}}>{n}</div>
                <div><div style={{fontSize:13,fontWeight:700}}>{ti}</div><div style={{fontSize:11,color:'var(--text3)',marginTop:3,lineHeight:1.45}}>{de}</div></div>
              </div>
            ))}
            <button onClick={()=>setMostrarGuiaIOS(false)} style={{...S.btn('var(--accent)','#fff'),justifyContent:'center',padding:'10px 14px'}}>Entendido</button>
          </div>
        </Modal>
      )}

      {importando&&<div style={{position:'fixed',bottom:80,right:28,background:'var(--bg2)',border:'1px solid var(--border2)',borderRadius:12,padding:'14px 20px',zIndex:200,fontSize:13,color:'var(--accent2)'}}>⏳ Importando datos...</div>}
      {importResult&&(
        <div style={{position:'fixed',bottom:80,right:28,background:'var(--bg2)',border:'1px solid '+(importResult.errores?.length?'var(--red)':'var(--green)'),borderRadius:12,padding:'16px 20px',zIndex:200,maxWidth:320,boxShadow:'0 8px 32px rgba(0,0,0,0.4)'}}>
          <div style={{display:'flex',justifyContent:'space-between',alignItems:'center',marginBottom:10}}>
            <span style={{fontWeight:600,fontSize:13,color:importResult.errores?.length?'var(--red)':'var(--green)'}}>{importResult.errores?.length?'⚠️ Error':'✅ '+totalImp+' registros importados'}</span>
            <button onClick={()=>setImportResult(null)} style={{background:'none',border:'none',color:'var(--text3)',cursor:'pointer'}}><X size={14}/></button>
          </div>
          {Object.entries(importResult.importados).map(([k,v])=><div key={k} style={{fontSize:12,color:'var(--text2)',marginBottom:3}}>✓ <strong>{k}</strong>: {v} filas</div>)}
          {importResult.errores?.map((e,i)=><div key={i} style={{fontSize:12,color:'var(--red)',marginTop:4}}>{e}</div>)}
        </div>
      )}

      {!esLider&&!esPresupuesto&&!esMercadeoGeneral&&(
        <>
          <button onClick={()=>setChatOpen(o=>!o)} title={chatOpen?'Cerrar Proli':'Hablar con Proli'}
            style={{position:'fixed',bottom:24,right:24,width:64,height:64,borderRadius:20,background:chatOpen?'var(--bg3)':'#fff',color:'#fff',border:chatOpen?'1px solid var(--border2)':'2px solid rgba(168,85,247,.22)',cursor:'pointer',display:'flex',alignItems:'center',justifyContent:'center',boxShadow:'0 8px 28px rgba(108,63,196,.35)',zIndex:250,transition:'all 0.2s',padding:chatOpen?0:3,overflow:'hidden'}}>
            {chatOpen?<X size={20} color="var(--text2)"/>:<img src="/pwa-512x512.png" onError={e=>{e.currentTarget.onerror=null;e.currentTarget.src="/proli-mascota.png"}} alt="Proli" style={{width:'100%',height:'100%',objectFit:'cover',borderRadius:16}}/>}
          </button>
          {!chatOpen&&(
            <div onClick={()=>setChatOpen(true)} style={{position:'fixed',bottom:97,right:24,zIndex:240,background:'var(--bg2)',border:'1px solid var(--border2)',borderRadius:12,padding:'8px 11px',boxShadow:'0 8px 24px rgba(30,16,64,.16)',cursor:'pointer',maxWidth:190}}>
              <div style={{fontSize:11,fontWeight:800,color:'var(--accent2)'}}>¡Hola, soy Proli! 🤖</div>
              <div style={{fontSize:10,color:'var(--text3)',marginTop:2}}>Tu asistente de Marketing.</div>
            </div>
          )}
          {chatOpen&&<Asistente data={data} setData={setDataUser} onClose={()=>setChatOpen(false)}/>}
        </>
      )}
    </div>
  )
}
