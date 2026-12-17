// Reemplaza esta URL por la URL de implementación de tu Web App de Google Apps Script
const API_URL = 'https://script.google.com/macros/s/AKfycbwi1F-e5WtIdryRl_NgaOrWZswkbcs12WLtJfwGfrj621CPz93OzS9aQWVjkBGUv4rK/exec';

// Datos de respaldo visuales mientras conectas API_URL
const EQUIPOS_DEMO = [
  {
    codigo: 'EQ-001',
    nombre: 'Aire acondicionado',
    descripcion: 'A/A de ventana de 9 mil BTU marca Condesa',
    ubicacion: 'Cuarto Ppal',
    estado: 'Operativo',
    ultimo_mtto: '09-12-2026 (Mantenimiento preventivo)',
    proximo_mtto: '09-03-2027'
  },
  {
    codigo: 'EQ-002',
    nombre: 'Aire acondicionado',
    descripcion: 'A/A de ventana de 13 mil BTU marca Condesa',
    ubicacion: 'Sala',
    estado: 'Operativo',
    ultimo_mtto: '05-12-2026 (Mantenimiento correctivo)',
    proximo_mtto: '05-03-2027'
  },
  {
    codigo: 'EQ-003',
    nombre: 'Nevera',
    descripcion: 'Marca Mabe, 14 pies, sin escarcha',
    ubicacion: 'Cocina',
    estado: 'Operativo',
    ultimo_mtto: '05-12-2026 (Mantenimiento correctivo)',
    proximo_mtto: '05-03-2027'
  },
  {
    codigo: 'EQ-004',
    nombre: 'Congelador Freezer (Perco)',
    descripcion: 'Marca GPLUS / Modelo GP-05M / 115V~ 60Hz (1.1A) / R600a (40g)',
    ubicacion: 'Sala',
    estado: 'Operativo',
    ultimo_mtto: '06-12-2026 (Mantenimiento preventivo)',
    proximo_mtto: '06-03-2027'
  }
];

let equipos = [...EQUIPOS_DEMO];
let filtroActual = 'todos';
let equipoActivo = null;
let catalogoPartes = [];

const equiposGrid = document.getElementById('equiposGrid');
const searchInput = document.getElementById('searchInput');
const filterTabs = document.getElementById('filterTabs');
const partesModal = document.getElementById('partesModal');

function renderEquipos() {
  const q = searchInput.value.trim().toLowerCase();
  const filtrados = equipos.filter(eq => {
    const matchFiltro = filtroActual === 'todos' || eq.estado === filtroActual;
    const texto = `${eq.codigo} ${eq.nombre} ${eq.descripcion} ${eq.ubicacion}`.toLowerCase();
    return matchFiltro && texto.includes(q);
  });

  document.getElementById('countTodos').textContent = equipos.length;
  document.getElementById('countOperativos').textContent = equipos.filter(e => e.estado === 'Operativo').length;
  document.getElementById('countFalla').textContent = equipos.filter(e => e.estado === 'Con Falla').length;
  document.getElementById('countDesinc').textContent = equipos.filter(e => e.estado === 'Desincorporado').length;

  equiposGrid.innerHTML = filtrados.map(eq => `
    <article class="card">
      <div class="card-header">
        <h3 class="card-title">${eq.codigo} • ${eq.nombre}</h3>
        <span class="status-badge">${eq.estado}</span>
      </div>
      <p class="card-desc">${eq.descripcion}</p>
      <div class="card-meta">
        <span>Ubicación: <strong>${eq.ubicacion}</strong></span>
        <span class="next-date">Próx: ${eq.proximo_mtto}</span>
      </div>
      <div class="last-mtto">
        <strong>Último mtto:</strong> ${eq.ultimo_mtto}
      </div>
      <div class="card-actions">
        <button class="btn" onclick="alert('Historial de ${eq.codigo}')">📋 Historial</button>
        <button class="btn btn-primary" onclick="alert('Nuevo reporte para ${eq.codigo}')">+ Reporte</button>
        <button class="btn btn-outline-emerald" onclick="abrirModalPartes('${eq.codigo}', '${eq.nombre}')">🔧 Repuestos</button>
      </div>
    </article>
  `).join('');
}

async function abrirModalPartes(codigo, nombre) {
  equipoActivo = { codigo, nombre };
  document.getElementById('modalTitle').textContent = `Partes y Repuestos • ${codigo}`;
  document.getElementById('modalSubtitle').textContent = nombre;
  partesModal.classList.remove('hidden');
  cambiarSubtab('asignadas');
  await cargarPartesEquipo(codigo);
}

function cerrarModalPartes() {
  partesModal.classList.add('hidden');
}

function cambiarSubtab(tab) {
  document.querySelectorAll('.subtab').forEach(btn => {
    btn.classList.toggle('active', btn.dataset.tab === tab);
  });
  document.getElementById('tabAsignadas').classList.toggle('hidden', tab !== 'asignadas');
  document.getElementById('tabAsignar').classList.toggle('hidden', tab !== 'asignar');
}

async function cargarPartesEquipo(codigo) {
  const lista = document.getElementById('listaAsignaciones');
  const select = document.getElementById('selectParteCatalogo');

  if (!API_URL || API_URL.includes('PEGAR_AQUI')) {
    lista.innerHTML = `<div class="parte-item"><div><strong>Configura API_URL en app.js</strong><div class="parte-meta">Conecta la URL de tu Web App de Google Apps Script para leer Partes_Catalogo y Equipo_Partes.</div></div></div>`;
    select.innerHTML = `<option value="">Sin conexión a Apps Script</option>`;
    return;
  }

  lista.innerHTML = `<p class="parte-meta">Cargando repuestos...</p>`;
  const res = await fetch(`${API_URL}?action=getPartesPorEquipo&codigo_equipo=${encodeURIComponent(codigo)}`);
  const json = await res.json();

  if (!json.ok) {
    lista.innerHTML = `<p class="parte-meta">Error: ${json.error}</p>`;
    return;
  }

  catalogoPartes = json.catalogo || [];
  select.innerHTML = catalogoPartes.length
    ? catalogoPartes.map(p => `<option value="${p.id_parte}">${p.nombre} (${p.referencia_marca || p.categoria || 'Sin ref'})</option>`).join('')
    : `<option value="">No hay repuestos en el catálogo</option>`;

  const asignaciones = json.asignaciones || [];
  if (!asignaciones.length) {
    lista.innerHTML = `<p class="parte-meta">Este equipo aún no tiene repuestos asignados.</p>`;
    return;
  }

  lista.innerHTML = asignaciones.map(asig => `
    <div class="parte-item">
      <div>
        <strong>${asig.nombre_parte}</strong>
        <div class="parte-meta">
          ${asig.cantidad} ${asig.unidad} • Estado: ${asig.estado} ${asig.ubicacion_detalle ? '• ' + asig.ubicacion_detalle : ''}
        </div>
      </div>
      <button class="btn" onclick="eliminarAsignacion('${asig.id_asignacion}')">Quitar</button>
    </div>
  `).join('');
}

async function eliminarAsignacion(idAsignacion) {
  if (!confirm('¿Quitar esta asignación del equipo?')) return;
  await fetch(API_URL, {
    method: 'POST',
    body: JSON.stringify({ action: 'eliminarAsignacionParte', id_asignacion: idAsignacion })
  });
  await cargarPartesEquipo(equipoActivo.codigo);
}

document.getElementById('formAsignarParte').addEventListener('submit', async (e) => {
  e.preventDefault();
  if (!equipoActivo || !API_URL || API_URL.includes('PEGAR_AQUI')) return;

  const payload = {
    action: 'asignarParteEquipo',
    codigo_equipo: equipoActivo.codigo,
    id_parte: document.getElementById('selectParteCatalogo').value,
    cantidad: document.getElementById('inputCantidad').value,
    estado: document.getElementById('selectEstadoParte').value,
    ubicacion_detalle: document.getElementById('inputUbicacionDetalle').value
  };

  await fetch(API_URL, { method: 'POST', body: JSON.stringify(payload) });
  e.target.reset();
  cambiarSubtab('asignadas');
  await cargarPartesEquipo(equipoActivo.codigo);
});

document.getElementById('formCrearParte').addEventListener('submit', async (e) => {
  e.preventDefault();
  if (!API_URL || API_URL.includes('PEGAR_AQUI')) return;

  const payload = {
    action: 'crearParteCatalogo',
    nombre: document.getElementById('newParteNombre').value,
    categoria: document.getElementById('newParteCategoria').value,
    referencia_marca: document.getElementById('newParteRef').value,
    unidad: document.getElementById('newParteUnidad').value || 'und'
  };

  await fetch(API_URL, { method: 'POST', body: JSON.stringify(payload) });
  e.target.reset();
  await cargarPartesEquipo(equipoActivo.codigo);
});

searchInput.addEventListener('input', renderEquipos);
filterTabs.addEventListener('click', (e) => {
  const btn = e.target.closest('.tab');
  if (!btn) return;
  document.querySelectorAll('.tab').forEach(t => t.classList.remove('active'));
  btn.classList.add('active');
  filtroActual = btn.dataset.filter;
  renderEquipos();
});

document.querySelectorAll('.subtab').forEach(btn => {
  btn.addEventListener('click', () => cambiarSubtab(btn.dataset.tab));
});

document.getElementById('btnCerrarModal').addEventListener('click', cerrarModalPartes);
partesModal.addEventListener('click', (e) => {
  if (e.target === partesModal) cerrarModalPartes();
});

renderEquipos();
