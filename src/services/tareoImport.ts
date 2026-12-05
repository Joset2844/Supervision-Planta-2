import * as XLSX from 'xlsx';
import {
  CatalogoItem,
  Maquina,
  RegistroTurno,
  TurnoMaquina,
} from '../types';
import { buscarEnCatalogo, normalizar, parsearCantidad, resolverModelo } from './excel';

export interface TareoMaquinaImport {
  nombre: string;
  codigo?: string;
  area?: 'vasos_envases' | 'papel_carton' | '';
  tipoProducto?: 'pp' | 'pt' | '';
  activa?: boolean;
  meta?: number;
  undPorMin?: number;
  multiOp?: boolean;
  op?: string;
  personal?: string;
  motivoParada?: string;
  observaciones?: string;
}

export interface TareoOrdenImport {
  maquina: string;
  codigoMaquina?: string;
  op: string;
  modelo?: string;
  descripcion?: string;
  sap?: string;
  pliego?: string | number;
  personal?: string;
  objetivo?: number | null;
  motivoParada?: string;
  observaciones?: string;
}

export interface TareoProduccionImport {
  maquina: string;
  codigoMaquina?: string;
  op: string;
  modelo?: string;
  descripcion?: string;
  sap?: string;
  pliego?: string | number;
  cantidad: number;
  merma: number;
  observacion?: string;
  personal?: string;
  fecha?: string;
}

export interface TareoPayloadNormalizado {
  fecha?: string;
  turno?: 'dia' | 'noche' | '';
  maquinas: TareoMaquinaImport[];
  ordenes: TareoOrdenImport[];
  producciones: TareoProduccionImport[];
}

export interface TareoFuenteConfig {
  modo: 'url_unica' | 'urls_separadas' | 'archivo_texto';
  urlPrincipal: string;
  urlMaquinas: string;
  urlOrdenes: string;
  urlProducciones: string;
  apiKey: string;
}

export interface AplicarTareoOpciones {
  cargarMaquinas: boolean;
  soloActivarImportadas: boolean;
  cargarOrdenes: boolean;
  cargarProducciones: boolean;
  modoProducciones: 'verificar' | 'reemplazar' | 'agregar';
}

export interface AplicarTareoResultado {
  maquinasCreadas: number;
  maquinasActivadas: number;
  ordenesAsignadas: number;
  registrosCargados: number;
  totalCantidad: number;
  totalMerma: number;
}

export interface ModeloCatalogoOpcion {
  modeloIdx: number;
  nombre: string;
  descripcion: string;
  sap: string;
  cantidadTotal: number;
}

export interface DetalleModeloEnTurno {
  descripcion: string;
  cantidad: number;
  merma: number;
}

export interface ItemProdTareoRevisado {
  key: string;
  maquinaNombre: string;
  codigoMaquina: string;
  maquinaId?: string;
  tipoProducto: 'pp' | 'pt' | '';
  op: string;
  opCatalogo: string;
  modeloTexto: string;
  modeloIdxTareo: number;
  modeloIdxActual: number;
  pliego: string | number;
  personal: string;
  observacion: string;
  fecha: string;
  tareoCantidad: number;
  tareoMerma: number;
  actualCantidad: number;
  actualMerma: number;
  detalleActual: DetalleModeloEnTurno[];
  estado: 'nuevo' | 'incremento' | 'sin_cambios' | 'mayor_en_prod';
  deltaCantidad: number;
  deltaMerma: number;
  esMultiModelo: boolean;
  enCatalogo: boolean;
  requiereCuadrarModelos: boolean;
  faltaDesgloseEnProd: boolean;
  modelosOpciones: ModeloCatalogoOpcion[];
}

export interface ItemOrdenTareoRevisado {
  key: string;
  maquinaNombre: string;
  codigoMaquina: string;
  maquinaId?: string;
  tipoProducto: 'pp' | 'pt' | '';
  op: string;
  opCatalogo: string;
  modeloTexto: string;
  modeloIdxTareo: number;
  modeloIdxActual: number;
  pliego: string | number;
  personal: string;
  objetivo: number | null;
  motivoParada: string;
  observaciones: string;
  yaAsignadaEnTurno: boolean;
  tieneProduccionAsociada: boolean;
  esMultiModelo: boolean;
  enCatalogo: boolean;
  requiereElegirModelo: boolean;
  modelosOpciones: ModeloCatalogoOpcion[];
}

export interface AnalisisTareoResultado {
  producciones: ItemProdTareoRevisado[];
  ordenes: ItemOrdenTareoRevisado[];
  maquinasSinOp: TareoMaquinaImport[];
  resumen: {
    nuevos: number;
    incrementos: number;
    sinCambios: number;
    mayoresEnProd: number;
    pendientesModelo: number;
  };
}

export interface DistribucionModeloDecision {
  modeloIdx: number;
  cantidad: number;
  merma: number;
}

export interface TareoDecisionUsuario {
  soloOrdenesPorClave?: Record<
    string,
    {
      incluir: boolean;
      modeloIdx: number;
    }
  >;
  produccionesPorClave?: Record<
    string,
    {
      incluir: boolean;
      accion: 'agregar' | 'reemplazar';
      cantidadObjetivo: number;
      mermaObjetivo: number;
      distribucionModelos?: DistribucionModeloDecision[];
    }
  >;
}

export const TAREO_CONFIG_DEFAULT: TareoFuenteConfig = {
  modo: 'url_unica',
  urlPrincipal: '',
  urlMaquinas: '',
  urlOrdenes: '',
  urlProducciones: '',
  apiKey: '',
};

function limpiarTexto(v: any): string {
  return String(v ?? '').trim();
}

function normalizarClave(v: any): string {
  return normalizar(String(v ?? '').replace(/\s+/g, ' '));
}

function normalizarArea(raw: any): 'vasos_envases' | 'papel_carton' | '' {
  const s = normalizar(raw);
  if (!s) return '';
  if (s.includes('vaso') || s.includes('envase') || s.includes('termo') || s.includes('termoform')) {
    return 'vasos_envases';
  }
  if (s.includes('papel') || s.includes('carton') || s.includes('impres') || s.includes('troquel') || s.includes('pegad') || s.includes('guillot')) {
    return 'papel_carton';
  }
  return '';
}

function normalizarTipoProd(raw: any): 'pp' | 'pt' | '' {
  const s = normalizar(raw);
  if (!s) return '';
  if (s === 'pp' || s === 'producto en proceso' || s === 'en proceso') return 'pp';
  if (s === 'pt' || s === 'producto terminado' || s === 'terminado') return 'pt';
  return '';
}

function normalizarTurnoTipo(raw: any): 'dia' | 'noche' | '' {
  const s = normalizar(raw);
  if (!s) return '';
  if (s.includes('noche') || s === 'n') return 'noche';
  if (s.includes('dia') || s === 'd') return 'dia';
  return '';
}

function normalizarFechaISO(raw: any): string {
  const s = limpiarTexto(raw);
  if (!s) return '';
  if (/^\d{4}-\d{2}-\d{2}/.test(s)) return s.slice(0, 10);
  const m = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2,4})$/);
  if (m) {
    const d = m[1].padStart(2, '0');
    const mo = m[2].padStart(2, '0');
    const y = m[3].length === 2 ? `20${m[3]}` : m[3];
    return `${y}-${mo}-${d}`;
  }
  return '';
}

function parseBooleanFlexible(raw: any, defaultVal = true): boolean {
  if (typeof raw === 'boolean') return raw;
  const s = normalizar(raw);
  if (!s) return defaultVal;
  if (['false', '0', 'no', 'inactiva', 'inactivo', 'apagada', 'detenida'].includes(s)) return false;
  if (['true', '1', 'si', 'activa', 'activo', 'operando', 'encendida', 'produccion'].includes(s)) return true;
  return defaultVal;
}

function pickField(obj: Record<string, any>, candidates: string[]): any {
  if (!obj || typeof obj !== 'object') return undefined;
  for (const c of candidates) {
    if (obj[c] !== undefined && obj[c] !== null && obj[c] !== '') return obj[c];
  }
  const entries = Object.entries(obj);
  for (const cand of candidates) {
    const candNorm = normalizar(cand);
    const found = entries.find(([k, v]) => normalizar(k) === candNorm && v !== undefined && v !== null && v !== '');
    if (found) return found[1];
  }
  return undefined;
}

function unwrapDataField(item: any): any {
  if (!item || typeof item !== 'object') return item;
  let res = item;
  if (typeof res.datos === 'string' && res.datos.trim().startsWith('{')) {
    try {
      res = { ...res, ...JSON.parse(res.datos) };
    } catch {}
  } else if (res.datos && typeof res.datos === 'object' && !Array.isArray(res.datos)) {
    res = { ...res, ...res.datos };
  }
  if (typeof res.payload === 'string' && res.payload.trim().startsWith('{')) {
    try {
      res = { ...res, ...JSON.parse(res.payload) };
    } catch {}
  } else if (res.payload && typeof res.payload === 'object' && !Array.isArray(res.payload)) {
    res = { ...res, ...res.payload };
  }
  return res;
}

function leerTextoCampo(val: any, subKeys: string[] = ['nombre', 'codigo', 'op', 'label', 'name']): string {
  if (val === undefined || val === null) return '';
  if (typeof val === 'object' && !Array.isArray(val)) {
    for (const sk of subKeys) {
      if (val[sk] !== undefined && val[sk] !== null && String(val[sk]).trim() !== '') {
        return String(val[sk]).trim();
      }
    }
    return '';
  }
  return String(val).trim();
}

function parseMaquinaRow(rawItem: any): TareoMaquinaImport | null {
  const r = unwrapDataField(rawItem);
  if (!r || typeof r !== 'object') return null;
  const nombre = leerTextoCampo(
    pickField(r, ['nombre', 'maquina', 'maquinaNombre', 'nombreMaquina', 'nombre_maquina', 'maquina_nombre', 'equipo', 'linea']),
    ['nombre', 'maquina', 'name', 'codigo']
  );
  const codigo = leerTextoCampo(
    pickField(r, ['codigo', 'codigoMaquina', 'codigo_maquina', 'codMaquina', 'cod_maq', 'cod']),
    ['codigo', 'cod']
  );
  if (!nombre && !codigo) return null;

  const op = leerTextoCampo(
    pickField(r, [
      'op',
      'opActual',
      'op_actual',
      'odt',
      'odtCod',
      'orden',
      'numeroOp',
      'nroOp',
      'op_numero',
      'numero_op',
      'nro_op',
      'codigoOp',
      'codigo_op',
      'ordenProduccion',
      'orden_produccion',
      'ordenActual',
      'orden_actual',
      'opAsignada',
      'op_asignada',
      'ultimaOp',
      'ultima_op',
    ]),
    ['op', 'numero', 'codigo']
  );
  const personal = limpiarTexto(pickField(r, ['personal', 'operario', 'operarios', 'trabajador', 'maquinista']))
    .toLocaleUpperCase('es-PE');
  const motivoParada = limpiarTexto(pickField(r, ['motivoParada', 'motivo_parada', 'parada', 'motivo']));
  const observaciones = limpiarTexto(pickField(r, ['observaciones', 'observacion', 'obs', 'nota']));
  const estadoRaw = pickField(r, ['activa', 'activo', 'habilitada', 'estado', 'status']);
  const metaNum = parsearCantidad(pickField(r, ['meta', 'objetivo', 'metaTurno']));
  const undMinNum = parsearCantidad(pickField(r, ['undPorMin', 'und_por_min', 'velocidad', 'rpm']));

  return {
    nombre: nombre || codigo,
    codigo,
    area: normalizarArea(pickField(r, ['area', 'seccion', 'lineaArea'])),
    tipoProducto: normalizarTipoProd(pickField(r, ['tipoProducto', 'tipo_producto', 'tipo'])),
    activa: parseBooleanFlexible(estadoRaw, true),
    ...(metaNum > 0 ? { meta: metaNum } : {}),
    ...(undMinNum > 0 ? { undPorMin: undMinNum } : {}),
    ...(pickField(r, ['multiOp', 'multi_op']) !== undefined
      ? { multiOp: parseBooleanFlexible(pickField(r, ['multiOp', 'multi_op']), false) }
      : {}),
    ...(op ? { op } : {}),
    ...(personal ? { personal } : {}),
    ...(motivoParada ? { motivoParada } : {}),
    ...(observaciones ? { observaciones } : {}),
  };
}

function parseOrdenRow(rawItem: any): TareoOrdenImport | null {
  const r = unwrapDataField(rawItem);
  if (!r || typeof r !== 'object') return null;
  const maquina = leerTextoCampo(
    pickField(r, ['maquina', 'maquinaNombre', 'nombreMaquina', 'nombre_maquina', 'maquina_nombre', 'nombre', 'equipo', 'maq', 'linea']),
    ['nombre', 'maquina', 'name', 'codigo']
  );
  const codigoMaquina = leerTextoCampo(
    pickField(r, ['codigoMaquina', 'codigo_maquina', 'codMaquina', 'cod_maq', 'codigo']),
    ['codigo', 'cod']
  );
  const op = leerTextoCampo(
    pickField(r, [
      'op',
      'opActual',
      'op_actual',
      'odt',
      'odtCod',
      'orden',
      'numeroOp',
      'nroOp',
      'op_numero',
      'numero_op',
      'nro_op',
      'codigoOp',
      'codigo_op',
      'ordenProduccion',
      'orden_produccion',
      'ordenActual',
      'orden_actual',
      'opAsignada',
      'op_asignada',
      'ultimaOp',
      'ultima_op',
    ]),
    ['op', 'numero', 'codigo']
  );
  if ((!maquina && !codigoMaquina) || !op) return null;

  const objetivoVal = parsearCantidad(pickField(r, ['objetivo', 'meta', 'cantidadObjetivo', 'cantidad_objetivo', 'programado']));

  return {
    maquina: maquina || codigoMaquina,
    codigoMaquina,
    op,
    modelo: limpiarTexto(pickField(r, ['modelo', 'nombreModelo', 'nombre_modelo', 'modeloNombre', 'modelo_nombre', 'variante', 'color'])),
    descripcion: limpiarTexto(pickField(r, ['descripcion', 'producto', 'detalle'])),
    sap: limpiarTexto(pickField(r, ['sap', 'codigoSap', 'codSap', 'codPtSap'])),
    pliego: limpiarTexto(pickField(r, ['pliego', 'tiraRetira'])),
    personal: limpiarTexto(pickField(r, ['personal', 'operario', 'operarios', 'trabajador'])).toLocaleUpperCase('es-PE'),
    objetivo: objetivoVal > 0 ? objetivoVal : null,
    motivoParada: limpiarTexto(pickField(r, ['motivoParada', 'motivo_parada', 'parada'])),
    observaciones: limpiarTexto(pickField(r, ['observaciones', 'observacion', 'obs'])),
  };
}

function parseProduccionRow(rawItem: any): TareoProduccionImport | null {
  const r = unwrapDataField(rawItem);
  if (!r || typeof r !== 'object') return null;
  const maquina = leerTextoCampo(
    pickField(r, ['maquina', 'maquinaNombre', 'nombreMaquina', 'nombre_maquina', 'maquina_nombre', 'nombre', 'equipo', 'maq', 'linea']),
    ['nombre', 'maquina', 'name', 'codigo']
  );
  const codigoMaquina = leerTextoCampo(
    pickField(r, ['codigoMaquina', 'codigo_maquina', 'codMaquina', 'cod_maq', 'codigo']),
    ['codigo', 'cod']
  );
  const op = leerTextoCampo(
    pickField(r, [
      'op',
      'opActual',
      'op_actual',
      'odt',
      'odtCod',
      'orden',
      'numeroOp',
      'nroOp',
      'op_numero',
      'numero_op',
      'nro_op',
      'codigoOp',
      'codigo_op',
      'ordenProduccion',
      'orden_produccion',
      'ordenActual',
      'orden_actual',
      'opAsignada',
      'op_asignada',
      'ultimaOp',
      'ultima_op',
    ]),
    ['op', 'numero', 'codigo']
  );

  const cantidad = parsearCantidad(
    pickField(r, [
      'cantidad',
      'realizado',
      'realizadas',
      'cantidadRealizada',
      'cantidad_realizada',
      'cantRealizada',
      'cant_realizada',
      'cantidadProducida',
      'cantidad_producida',
      'cantProducida',
      'cant_producida',
      'unidadesProducidas',
      'unidades_producidas',
      'total_producido',
      'totalProducido',
      'cantidad_buena',
      'cant_buena',
      'buenas_unidades',
      'cantidad_ok',
      'cantidadOk',
      'prod_total',
      'prodTotal',
      'producido',
      'produccion',
      'total',
      'buenas',
      'unidades',
      'avance',
      'ok',
    ])
  );
  const merma = parsearCantidad(pickField(r, ['merma', 'desperdicio', 'scrap', 'mermas', 'rechazo']));

  if (!maquina && !codigoMaquina) return null;
  if (!op && cantidad <= 0 && merma <= 0) return null;
  if (cantidad <= 0 && merma <= 0) return null;

  return {
    maquina: maquina || codigoMaquina,
    codigoMaquina,
    op,
    modelo: limpiarTexto(pickField(r, ['modelo', 'nombreModelo', 'nombre_modelo', 'modeloNombre', 'modelo_nombre', 'variante', 'color'])),
    descripcion: limpiarTexto(pickField(r, ['descripcion', 'producto', 'detalle'])),
    sap: limpiarTexto(pickField(r, ['sap', 'codigoSap', 'codSap', 'codPtSap'])),
    pliego: limpiarTexto(pickField(r, ['pliego', 'tiraRetira'])),
    cantidad: Math.max(0, cantidad),
    merma: Math.max(0, merma),
    observacion: limpiarTexto(pickField(r, ['observacion', 'observaciones', 'obs', 'nota'])),
    personal: limpiarTexto(pickField(r, ['personal', 'operario', 'operarios', 'trabajador'])).toLocaleUpperCase('es-PE'),
    fecha: limpiarTexto(pickField(r, ['fechaHora', 'fecha_registro', 'fecha', 'created_at', 'timestamp'])),
  };
}

export function normalizarPayloadTareo(raw: any): TareoPayloadNormalizado {
  let obj = raw;
  if (typeof raw === 'string') {
    obj = JSON.parse(raw);
  }
  if (obj && typeof obj === 'object' && !Array.isArray(obj) && obj.data && typeof obj.data === 'object') {
    obj = obj.data;
  }

  const maquinasMap = new Map<string, TareoMaquinaImport>();
  const ordenesList: TareoOrdenImport[] = [];
  const produccionesList: TareoProduccionImport[] = [];

  let fecha = '';
  let turno: 'dia' | 'noche' | '' = '';

  const registrarMaquina = (m: TareoMaquinaImport | null) => {
    if (!m) return;
    const key = normalizarClave(m.codigo || m.nombre);
    if (!key) return;
    const prev = maquinasMap.get(key);
    if (!prev) {
      maquinasMap.set(key, m);
    } else {
      maquinasMap.set(key, {
        ...prev,
        ...m,
        area: m.area || prev.area,
        tipoProducto: m.tipoProducto || prev.tipoProducto,
        codigo: m.codigo || prev.codigo,
        personal: m.personal || prev.personal,
        op: m.op || prev.op,
      });
    }
  };

  if (Array.isArray(obj)) {
    obj.forEach((row) => {
      const m = parseMaquinaRow(row);
      if (m) registrarMaquina(m);
      const o = parseOrdenRow(row);
      if (o) ordenesList.push(o);
      const p = parseProduccionRow(row);
      if (p) produccionesList.push(p);
    });
  } else if (obj && typeof obj === 'object') {
    fecha = normalizarFechaISO(pickField(obj, ['fecha', 'fechaTurno', 'fecha_turno']));
    turno = normalizarTurnoTipo(pickField(obj, ['turno', 'tipoTurno', 'tipo_turno', 'tipo']));

    const arrMaq = pickField(obj, ['maquinas', 'machines', 'equipos']);
    const arrOrd = pickField(obj, ['ordenes', 'orders', 'ops', 'opEnProduccion', 'op_en_produccion', 'asignaciones']);
    const arrProd = pickField(obj, ['producciones', 'productions', 'avances', 'registros', 'cantidades', 'items', 'filas', 'rows', 'tareos']);

    if (Array.isArray(arrMaq)) {
      arrMaq.forEach((row) => {
        registrarMaquina(parseMaquinaRow(row));
        if (!Array.isArray(arrOrd)) {
          const o = parseOrdenRow(row);
          if (o) ordenesList.push(o);
        }
        if (!Array.isArray(arrProd)) {
          const p = parseProduccionRow(row);
          if (p) produccionesList.push(p);
        }
      });
    }
    if (Array.isArray(arrOrd)) {
      arrOrd.forEach((row) => {
        const o = parseOrdenRow(row);
        if (o) {
          ordenesList.push(o);
          registrarMaquina(parseMaquinaRow(row));
        }
      });
    }
    if (Array.isArray(arrProd)) {
      arrProd.forEach((row) => {
        const p = parseProduccionRow(row);
        if (p) {
          produccionesList.push(p);
        }
        registrarMaquina(parseMaquinaRow(row));
        const o = parseOrdenRow(row);
        if (o) ordenesList.push(o);
      });
    }

    // Fallback if a custom object has direct machine/order/prod fields without wrapper arrays
    if (!Array.isArray(arrMaq) && !Array.isArray(arrOrd) && !Array.isArray(arrProd)) {
      const m = parseMaquinaRow(obj);
      if (m) registrarMaquina(m);
      const o = parseOrdenRow(obj);
      if (o) ordenesList.push(o);
      const p = parseProduccionRow(obj);
      if (p) produccionesList.push(p);
    }
  }

  return {
    fecha,
    turno,
    maquinas: Array.from(maquinasMap.values()),
    ordenes: ordenesList,
    producciones: produccionesList,
  };
}

export function parsearWorkbookTareo(wb: XLSX.WorkBook): TareoPayloadNormalizado {
  const maquinasMap = new Map<string, TareoMaquinaImport>();
  const ordenes: TareoOrdenImport[] = [];
  const producciones: TareoProduccionImport[] = [];

  const registrarMaq = (m: TareoMaquinaImport | null) => {
    if (!m) return;
    const key = normalizarClave(m.codigo || m.nombre);
    if (!key) return;
    const prev = maquinasMap.get(key);
    maquinasMap.set(key, prev ? { ...prev, ...m, area: m.area || prev.area, tipoProducto: m.tipoProducto || prev.tipoProducto } : m);
  };

  wb.SheetNames.forEach((sheetName) => {
    const ws = wb.Sheets[sheetName];
    if (!ws) return;
    const rows = XLSX.utils.sheet_to_json<Record<string, any>>(ws, { defval: '' });
    if (!rows.length) return;
    const sNorm = normalizar(sheetName);
    const esHojaMaq = sNorm.includes('maquina') || sNorm.includes('equipo');
    const esHojaOrd = sNorm.includes('orden') || sNorm === 'op' || sNorm === 'ops';
    const esHojaProd = sNorm.includes('prod') || sNorm.includes('avance') || sNorm.includes('tareo');

    rows.forEach((r) => {
      const m = parseMaquinaRow(r);
      const o = parseOrdenRow(r);
      const p = parseProduccionRow(r);

      if (esHojaMaq) {
        if (m) registrarMaq(m);
      } else if (esHojaOrd) {
        if (o) ordenes.push(o);
        if (m) registrarMaq(m);
      } else if (esHojaProd) {
        if (p) producciones.push(p);
        if (o) ordenes.push(o);
        if (m) registrarMaq(m);
      } else {
        if (m) registrarMaq(m);
        if (o) ordenes.push(o);
        if (p) producciones.push(p);
      }
    });
  });

  return {
    maquinas: Array.from(maquinasMap.values()),
    ordenes,
    producciones,
  };
}

async function fetchJsonOExcel(url: string, apiKey?: string): Promise<TareoPayloadNormalizado> {
  const cleanUrl = url.trim();
  const headers: Record<string, string> = {};
  if (apiKey && apiKey.trim()) {
    headers['apikey'] = apiKey.trim();
    headers['Authorization'] = `Bearer ${apiKey.trim()}`;
  }
  const resp = await fetch(cleanUrl, {
    method: 'GET',
    headers,
    cache: 'no-store',
  });
  if (!resp.ok) {
    const msg = await resp.text().catch(() => '');
    throw new Error(`Error HTTP ${resp.status}${msg ? `: ${msg.slice(0, 120)}` : ''}`);
  }
  const contentType = (resp.headers.get('content-type') || '').toLowerCase();
  const text = await resp.text();
  if (
    contentType.includes('csv') ||
    cleanUrl.includes('output=csv') ||
    (!text.trim().startsWith('{') && !text.trim().startsWith('['))
  ) {
    const wb = XLSX.read(text, { type: 'string' });
    return parsearWorkbookTareo(wb);
  }
  return normalizarPayloadTareo(JSON.parse(text));
}

export async function consultarMonitorTareoPorConfig(cfg: TareoFuenteConfig): Promise<TareoPayloadNormalizado> {
  if (cfg.modo === 'url_unica') {
    if (!cfg.urlPrincipal.trim()) {
      throw new Error('Ingresa la URL del Monitor de Tareo');
    }
    return fetchJsonOExcel(cfg.urlPrincipal, cfg.apiKey);
  }

  // URLs separadas (permite traer máquinas, órdenes y producciones desde tablas/endpoints distintos)
  const hayAlguna = cfg.urlMaquinas.trim() || cfg.urlOrdenes.trim() || cfg.urlProducciones.trim();
  if (!hayAlguna) {
    throw new Error('Ingresa al menos una URL (Máquinas, Órdenes o Producciones)');
  }

  const vacio: TareoPayloadNormalizado = { maquinas: [], ordenes: [], producciones: [] };
  const [maqNorm, ordNorm, prodNorm] = await Promise.all([
    cfg.urlMaquinas.trim() ? fetchJsonOExcel(cfg.urlMaquinas, cfg.apiKey) : Promise.resolve(vacio),
    cfg.urlOrdenes.trim() ? fetchJsonOExcel(cfg.urlOrdenes, cfg.apiKey) : Promise.resolve(vacio),
    cfg.urlProducciones.trim() ? fetchJsonOExcel(cfg.urlProducciones, cfg.apiKey) : Promise.resolve(vacio),
  ]);

  const maqMap = new Map<string, TareoMaquinaImport>();
  [...maqNorm.maquinas, ...ordNorm.maquinas, ...prodNorm.maquinas].forEach((m) => {
    const k = normalizarClave(m.codigo || m.nombre);
    if (!k) return;
    const prev = maqMap.get(k);
    maqMap.set(k, prev ? { ...prev, ...m, area: m.area || prev.area, tipoProducto: m.tipoProducto || prev.tipoProducto } : m);
  });

  return {
    fecha: prodNorm.fecha || ordNorm.fecha || maqNorm.fecha || '',
    turno: prodNorm.turno || ordNorm.turno || maqNorm.turno || '',
    maquinas: Array.from(maqMap.values()),
    ordenes: [...ordNorm.ordenes, ...prodNorm.ordenes],
    producciones: prodNorm.producciones,
  };
}

function encontrarMaquinaExistente(
  maquinas: Maquina[],
  nombre?: string,
  codigo?: string
): Maquina | undefined {
  const codNorm = normalizarClave(codigo);
  if (codNorm) {
    const byCode = maquinas.find((m) => m.codigo && normalizarClave(m.codigo) === codNorm);
    if (byCode) return byCode;
  }
  const nomNorm = normalizarClave(nombre);
  if (nomNorm) {
    const exact = maquinas.find((m) => normalizarClave(m.nombre) === nomNorm);
    if (exact) return exact;
    const sinGuiones = nomNorm.replace(/[-\s]/g, '');
    return maquinas.find((m) => normalizarClave(m.nombre).replace(/[-\s]/g, '') === sinGuiones);
  }
  return undefined;
}

function esTextoModeloGenerico(sNorm: string): boolean {
  if (!sNorm) return true;
  if (
    sNorm === '-' ||
    sNorm === 'na' ||
    sNorm === 'n/a' ||
    sNorm === 'todos' ||
    sNorm === 'todo' ||
    sNorm === 'varios' ||
    sNorm.startsWith('varios modelos') ||
    sNorm === 'sin modelo' ||
    sNorm === 'sin especificar' ||
    sNorm === 'multiple' ||
    sNorm === 'multiples' ||
    sNorm === 'general' ||
    sNorm === 'ninguno'
  ) {
    return true;
  }
  return false;
}

function resolverModeloIndiceSinFiltroTipo(
  match: CatalogoItem | null,
  modeloTexto?: string,
  descripcionTexto?: string,
  sapTexto?: string
): number {
  if (!match || !match.modelos || match.modelos.length <= 1) return -1;

  const sapNorm = limpiarTexto(sapTexto).toLowerCase();
  if (sapNorm) {
    const sapMatches = match.modelos
      .map((mo, idx) => (limpiarTexto(mo.sap).toLowerCase() === sapNorm ? idx : -1))
      .filter((i) => i >= 0);
    if (sapMatches.length === 1) return sapMatches[0];
  }

  const modNorm = normalizar(modeloTexto || '');
  if (modNorm && !esTextoModeloGenerico(modNorm)) {
    const exactModMatches = match.modelos
      .map((mo, idx) =>
        normalizar(mo.modelo || '') === modNorm || normalizar(mo.descripcion || '') === modNorm ? idx : -1
      )
      .filter((i) => i >= 0);
    if (exactModMatches.length === 1) return exactModMatches[0];

    const partialModMatches = match.modelos
      .map((mo, idx) =>
        normalizar(mo.modelo || '').includes(modNorm) || normalizar(mo.descripcion || '').includes(modNorm) ? idx : -1
      )
      .filter((i) => i >= 0);
    if (partialModMatches.length === 1) return partialModMatches[0];
  }

  const descNorm = normalizar(descripcionTexto || '');
  if (descNorm && !esTextoModeloGenerico(descNorm)) {
    // Avoid matching model 0 merely because Tareo sent the OP's descripcionBase without model/SAP
    const baseNorm = normalizar(match.descripcionBase || '');
    const esIgualABase = baseNorm && descNorm === baseNorm;
    if (!esIgualABase || modNorm || sapNorm) {
      const descMatches = match.modelos
        .map((mo, idx) => (normalizar(mo.descripcion || '') === descNorm ? idx : -1))
        .filter((i) => i >= 0);
      if (descMatches.length === 1) return descMatches[0];
    }
  }

  return -1;
}

function resolverModeloIndice(
  match: CatalogoItem | null,
  maquina: Maquina,
  modeloTexto?: string,
  descripcionTexto?: string,
  sapTexto?: string
): number {
  if (maquina.tipoProducto === 'pp') return -1;
  return resolverModeloIndiceSinFiltroTipo(match, modeloTexto, descripcionTexto, sapTexto);
}

function normalizarOpComparacion(opRaw: string, catalogo: CatalogoItem[]): string {
  const s = limpiarTexto(opRaw);
  if (!s) return '';
  const match = buscarEnCatalogo(catalogo, s);
  if (match) return match.op.trim().toLowerCase();
  return s.replace(/^0+/, '').toLowerCase() || s.toLowerCase();
}

function extraerOpcionesModelos(match: CatalogoItem | null): ModeloCatalogoOpcion[] {
  if (!match || !match.modelos || match.modelos.length <= 1) return [];
  return match.modelos.map((mo, idx) => ({
    modeloIdx: idx,
    nombre: limpiarTexto(mo.modelo) || limpiarTexto(mo.descripcion) || `Modelo ${idx + 1}`,
    descripcion: limpiarTexto(mo.descripcion) || limpiarTexto(mo.modelo) || `Modelo ${idx + 1}`,
    sap: limpiarTexto(mo.sap),
    cantidadTotal: parsearCantidad(mo.cantidadTotal),
  }));
}

export function distribuirMermaProporcional(
  distribucionCant: { modeloIdx: number; cantidad: number }[],
  mermaTotal: number
): Record<number, number> {
  const resultado: Record<number, number> = {};
  const mTotal = Math.max(0, Math.round(mermaTotal || 0));
  if (mTotal <= 0) {
    distribucionCant.forEach((d) => {
      resultado[d.modeloIdx] = 0;
    });
    return resultado;
  }

  const conCant = distribucionCant.filter((d) => d.cantidad > 0);
  const sumaCant = conCant.reduce((a, d) => a + d.cantidad, 0);
  if (sumaCant <= 0) {
    distribucionCant.forEach((d, idx) => {
      resultado[d.modeloIdx] = idx === 0 ? mTotal : 0;
    });
    return resultado;
  }

  let asignado = 0;
  const restos = conCant.map((d) => {
    const exacto = (d.cantidad / sumaCant) * mTotal;
    const piso = Math.floor(exacto);
    asignado += piso;
    resultado[d.modeloIdx] = piso;
    return { modeloIdx: d.modeloIdx, frac: exacto - piso };
  });

  let faltante = mTotal - asignado;
  restos.sort((a, b) => b.frac - a.frac);
  for (let i = 0; i < restos.length && faltante > 0; i++) {
    resultado[restos[i].modeloIdx] = (resultado[restos[i].modeloIdx] || 0) + 1;
    faltante--;
  }

  distribucionCant.forEach((d) => {
    if (resultado[d.modeloIdx] === undefined) resultado[d.modeloIdx] = 0;
  });
  return resultado;
}

export function analizarTareoContraTurno(params: {
  payload: TareoPayloadNormalizado;
  maquinasActuales: Maquina[];
  turnoActual: TurnoMaquina[];
  catalogo: CatalogoItem[];
}): AnalisisTareoResultado {
  const { payload, maquinasActuales, turnoActual, catalogo } = params;

  const prodPorGrupo = new Map<
    string,
    {
      key: string;
      maquinaNombre: string;
      codigoMaquina: string;
      maqExistente?: Maquina;
      tareoMeta?: TareoMaquinaImport;
      op: string;
      opCatalogo: string;
      catMatch: CatalogoItem | null;
      modeloTexto: string;
      modeloIdxTareo: number;
      pliego: string | number;
      personal: string;
      observacion: string;
      fecha: string;
      tareoCantidad: number;
      tareoMerma: number;
    }
  >();

  const findTareoMaq = (nombre?: string, codigo?: string) => {
    const ck = normalizarClave(codigo);
    const nk = normalizarClave(nombre);
    return payload.maquinas.find(
      (tm) => (ck && normalizarClave(tm.codigo) === ck) || (nk && normalizarClave(tm.nombre) === nk)
    );
  };

  payload.producciones.forEach((prod) => {
    const maq = encontrarMaquinaExistente(maquinasActuales, prod.maquina, prod.codigoMaquina);
    const tMeta = findTareoMaq(prod.maquina, prod.codigoMaquina);
    const catMatch = prod.op ? buscarEnCatalogo(catalogo, prod.op) : null;
    const opCatalogo = catMatch ? catMatch.op : prod.op || '';
    const opNorm = normalizarOpComparacion(opCatalogo, catalogo);
    const tipoMaq = maq?.tipoProducto || tMeta?.tipoProducto || '';

    const modeloIdxTareo =
      tipoMaq === 'pp'
        ? -1
        : resolverModeloIndiceSinFiltroTipo(catMatch, prod.modelo, prod.descripcion, prod.sap);

    const maqKey = normalizarClave(maq?.codigo || prod.codigoMaquina || maq?.nombre || prod.maquina);
    const modKey = modeloIdxTareo >= 0 ? `m${modeloIdxTareo}` : 'sin_mod';
    const key = `${maqKey}||${opNorm}||${modKey}`;

    const prev = prodPorGrupo.get(key);
    if (!prev) {
      prodPorGrupo.set(key, {
        key,
        maquinaNombre: maq?.nombre || prod.maquina || prod.codigoMaquina,
        codigoMaquina: maq?.codigo || prod.codigoMaquina || '',
        maqExistente: maq,
        tareoMeta: tMeta,
        op: prod.op || opCatalogo,
        opCatalogo,
        catMatch,
        modeloTexto: prod.modelo || (modeloIdxTareo >= 0 && catMatch ? catMatch.modelos[modeloIdxTareo]?.modelo || catMatch.modelos[modeloIdxTareo]?.descripcion || '' : ''),
        modeloIdxTareo,
        pliego: prod.pliego || '',
        personal: prod.personal || tMeta?.personal || '',
        observacion: prod.observacion || '',
        fecha: prod.fecha || '',
        tareoCantidad: prod.cantidad || 0,
        tareoMerma: prod.merma || 0,
      });
    } else {
      prev.tareoCantidad += prod.cantidad || 0;
      prev.tareoMerma += prod.merma || 0;
      if (prod.observacion && !prev.observacion.includes(prod.observacion)) {
        prev.observacion = prev.observacion ? `${prev.observacion} / ${prod.observacion}` : prod.observacion;
      }
      if (!prev.personal && prod.personal) prev.personal = prod.personal;
      if (!prev.pliego && prod.pliego) prev.pliego = prod.pliego;
    }
  });

  const produccionesRevisadas: ItemProdTareoRevisado[] = [];
  let nuevos = 0;
  let incrementos = 0;
  let sinCambios = 0;
  let mayoresEnProd = 0;
  let pendientesModelo = 0;

  prodPorGrupo.forEach((g) => {
    const tipoProducto = (g.maqExistente?.tipoProducto || g.tareoMeta?.tipoProducto || '') as 'pp' | 'pt' | '';
    const opNorm = normalizarOpComparacion(g.opCatalogo, catalogo);

    // Measure what is ALREADY in turnoActual for this machine + OP
    let actualCantidad = 0;
    let actualMerma = 0;
    let modeloIdxActual = -1;
    let tieneRegistrosSinModelo = false;
    const detalleMap = new Map<string, DetalleModeloEnTurno>();

    if (g.maqExistente) {
      const tarjetas = turnoActual.filter((t) => t.maquinaId === g.maqExistente!.id);
      tarjetas.forEach((t) => {
        if (normalizarOpComparacion(t.op, catalogo) === opNorm && t.modeloIdx >= 0 && modeloIdxActual < 0) {
          modeloIdxActual = t.modeloIdx;
        }
        (t.registros || []).forEach((r) => {
          const rOpNorm = normalizarOpComparacion(r.op || t.op, catalogo);
          if (opNorm && rOpNorm !== opNorm) return;
          if (!opNorm && rOpNorm) return;

          if (g.catMatch && g.catMatch.modelos.length > 1) {
            const rModIdx = resolverModeloIndiceSinFiltroTipo(g.catMatch, '', r.descripcion, r.sap);
            if (g.modeloIdxTareo >= 0 && rModIdx >= 0 && rModIdx !== g.modeloIdxTareo) return;
            if (rModIdx < 0 && ((r.cantidad || 0) > 0 || (r.merma || 0) > 0)) {
              tieneRegistrosSinModelo = true;
            }
          }

          actualCantidad += r.cantidad || 0;
          actualMerma += r.merma || 0;
          const descKey = limpiarTexto(r.descripcion) || 'Sin detalle';
          const det = detalleMap.get(descKey) || { descripcion: descKey, cantidad: 0, merma: 0 };
          det.cantidad += r.cantidad || 0;
          det.merma += r.merma || 0;
          detalleMap.set(descKey, det);
        });
      });
    }

    let estado: ItemProdTareoRevisado['estado'] = 'nuevo';
    let deltaCantidad = g.tareoCantidad;
    let deltaMerma = g.tareoMerma;

    if (actualCantidad === 0 && actualMerma === 0) {
      estado = 'nuevo';
      nuevos++;
    } else if (actualCantidad === g.tareoCantidad && actualMerma === g.tareoMerma) {
      estado = 'sin_cambios';
      deltaCantidad = 0;
      deltaMerma = 0;
      sinCambios++;
    } else if (g.tareoCantidad >= actualCantidad && g.tareoMerma >= actualMerma) {
      estado = 'incremento';
      deltaCantidad = Math.max(0, g.tareoCantidad - actualCantidad);
      deltaMerma = Math.max(0, g.tareoMerma - actualMerma);
      incrementos++;
    } else {
      estado = 'mayor_en_prod';
      deltaCantidad = Math.max(0, g.tareoCantidad - actualCantidad);
      deltaMerma = Math.max(0, g.tareoMerma - actualMerma);
      mayoresEnProd++;
    }

    const modelosOpciones = extraerOpcionesModelos(g.catMatch);
    const esMultiModelo = modelosOpciones.length > 1;
    const requiereCuadrarModelos = esMultiModelo && g.modeloIdxTareo < 0 && tipoProducto !== 'pp';
    const faltaDesgloseEnProd = requiereCuadrarModelos && actualCantidad > 0 && tieneRegistrosSinModelo;

    if (requiereCuadrarModelos && (estado === 'nuevo' || estado === 'incremento' || faltaDesgloseEnProd)) {
      pendientesModelo++;
    }

    produccionesRevisadas.push({
      key: g.key,
      maquinaNombre: g.maquinaNombre,
      codigoMaquina: g.codigoMaquina,
      maquinaId: g.maqExistente?.id,
      tipoProducto,
      op: g.op,
      opCatalogo: g.opCatalogo,
      modeloTexto: g.modeloTexto,
      modeloIdxTareo: g.modeloIdxTareo,
      modeloIdxActual,
      pliego: g.pliego,
      personal: g.personal,
      observacion: g.observacion,
      fecha: g.fecha,
      tareoCantidad: g.tareoCantidad,
      tareoMerma: g.tareoMerma,
      actualCantidad,
      actualMerma,
      detalleActual: Array.from(detalleMap.values()),
      estado,
      deltaCantidad,
      deltaMerma,
      esMultiModelo,
      enCatalogo: Boolean(g.catMatch),
      requiereCuadrarModelos,
      faltaDesgloseEnProd,
      modelosOpciones,
    });
  });

  // Collect orders (especially ones without production or from payload.ordenes / payload.maquinas)
  const ordenesMap = new Map<string, ItemOrdenTareoRevisado>();
  const agregarOrdenAnalisis = (ord: {
    maquina: string;
    codigoMaquina?: string;
    op: string;
    modelo?: string;
    descripcion?: string;
    sap?: string;
    pliego?: string | number;
    personal?: string;
    objetivo?: number | null;
    motivoParada?: string;
    observaciones?: string;
  }) => {
    if (!ord.op) return;
    const maq = encontrarMaquinaExistente(maquinasActuales, ord.maquina, ord.codigoMaquina);
    const tMeta = findTareoMaq(ord.maquina, ord.codigoMaquina);
    const catMatch = buscarEnCatalogo(catalogo, ord.op);
    const opCatalogo = catMatch ? catMatch.op : ord.op;
    const opNorm = normalizarOpComparacion(opCatalogo, catalogo);
    const maqKey = normalizarClave(maq?.codigo || ord.codigoMaquina || maq?.nombre || ord.maquina);
    const key = `${maqKey}||${opNorm}`;
    if (ordenesMap.has(key)) return;

    const tipoProducto = (maq?.tipoProducto || tMeta?.tipoProducto || '') as 'pp' | 'pt' | '';
    const modeloIdxTareo =
      tipoProducto === 'pp'
        ? -1
        : resolverModeloIndiceSinFiltroTipo(catMatch, ord.modelo, ord.descripcion, ord.sap);

    let yaAsignadaEnTurno = false;
    let modeloIdxActual = -1;
    if (maq) {
      const tarjetaMatch = turnoActual.find(
        (t) => t.maquinaId === maq.id && normalizarOpComparacion(t.op, catalogo) === opNorm
      );
      if (tarjetaMatch) {
        yaAsignadaEnTurno = true;
        modeloIdxActual = typeof tarjetaMatch.modeloIdx === 'number' ? tarjetaMatch.modeloIdx : -1;
      }
    }

    const modelosOpciones = extraerOpcionesModelos(catMatch);
    const esMultiModelo = modelosOpciones.length > 1;
    const tieneProduccionAsociada = produccionesRevisadas.some(
      (p) =>
        normalizarClave(p.codigoMaquina || p.maquinaNombre) === maqKey &&
        normalizarOpComparacion(p.opCatalogo, catalogo) === opNorm &&
        (p.tareoCantidad > 0 || p.tareoMerma > 0)
    );
    const requiereElegirModelo =
      !tieneProduccionAsociada &&
      esMultiModelo &&
      modeloIdxTareo < 0 &&
      tipoProducto !== 'pp';

    if (requiereElegirModelo && modeloIdxActual < 0) {
      pendientesModelo++;
    }

    ordenesMap.set(key, {
      key,
      maquinaNombre: maq?.nombre || ord.maquina || ord.codigoMaquina || '',
      codigoMaquina: maq?.codigo || ord.codigoMaquina || '',
      maquinaId: maq?.id,
      tipoProducto,
      op: ord.op,
      opCatalogo,
      modeloTexto: ord.modelo || '',
      modeloIdxTareo,
      modeloIdxActual,
      pliego: ord.pliego || '',
      personal: ord.personal || tMeta?.personal || '',
      objetivo: ord.objetivo ?? null,
      motivoParada: ord.motivoParada || tMeta?.motivoParada || '',
      observaciones: ord.observaciones || tMeta?.observaciones || '',
      yaAsignadaEnTurno,
      tieneProduccionAsociada,
      esMultiModelo,
      enCatalogo: Boolean(catMatch),
      requiereElegirModelo,
      modelosOpciones,
    });
  };

  payload.ordenes.forEach((o) => agregarOrdenAnalisis(o));
  payload.maquinas.forEach((tm) => {
    if (tm.op) {
      agregarOrdenAnalisis({
        maquina: tm.nombre,
        codigoMaquina: tm.codigo,
        op: tm.op,
        personal: tm.personal,
        motivoParada: tm.motivoParada,
        observaciones: tm.observaciones,
      });
    }
  });

  const ordenesArr = Array.from(ordenesMap.values());
  const maquinasConDetalle = new Set<string>();
  const registrarVistaMaquina = (nombre?: string, codigo?: string, maqId?: string) => {
    if (maqId) maquinasConDetalle.add(`id:${maqId}`);
    const ck = normalizarClave(codigo);
    const nk = normalizarClave(nombre);
    if (ck) maquinasConDetalle.add(`c:${ck}`);
    if (nk) maquinasConDetalle.add(`n:${nk}`);
  };

  produccionesRevisadas.forEach((p) => registrarVistaMaquina(p.maquinaNombre, p.codigoMaquina, p.maquinaId));
  ordenesArr.forEach((o) => registrarVistaMaquina(o.maquinaNombre, o.codigoMaquina, o.maquinaId));

  const maquinasSinOp = payload.maquinas.filter((tm) => {
    const maq = encontrarMaquinaExistente(maquinasActuales, tm.nombre, tm.codigo);
    if (maq && maquinasConDetalle.has(`id:${maq.id}`)) return false;
    const ck = normalizarClave(tm.codigo);
    const nk = normalizarClave(tm.nombre);
    if (ck && maquinasConDetalle.has(`c:${ck}`)) return false;
    if (nk && maquinasConDetalle.has(`n:${nk}`)) return false;
    return true;
  });

  return {
    producciones: produccionesRevisadas,
    ordenes: ordenesArr,
    maquinasSinOp,
    resumen: {
      nuevos,
      incrementos,
      sinCambios,
      mayoresEnProd,
      pendientesModelo,
    },
  };
}

export function aplicarDatosTareoATurno(params: {
  payload: TareoPayloadNormalizado;
  opciones: AplicarTareoOpciones;
  maquinasActuales: Maquina[];
  turnoActual: TurnoMaquina[];
  catalogo: CatalogoItem[];
  decisiones?: TareoDecisionUsuario;
}): {
  maquinasSiguientes: Maquina[];
  turnoSiguiente: TurnoMaquina[];
  resumen: AplicarTareoResultado;
} {
  const { payload, opciones, maquinasActuales, turnoActual, catalogo, decisiones } = params;

  const maquinasSiguientes: Maquina[] = maquinasActuales.map((m) => ({ ...m }));
  const resumen: AplicarTareoResultado = {
    maquinasCreadas: 0,
    maquinasActivadas: 0,
    ordenesAsignadas: 0,
    registrosCargados: 0,
    totalCantidad: 0,
    totalMerma: 0,
  };

  const idsMaquinasEnTareo = new Set<string>();

  const asegurarMaquina = (
    nombre: string,
    codigo?: string,
    extra?: Partial<TareoMaquinaImport>,
    activarSiempre = false
  ): Maquina | null => {
    const limpiaNombre = limpiarTexto(nombre || codigo);
    const limpiaCod = limpiarTexto(codigo);
    if (!limpiaNombre && !limpiaCod) return null;

    let existente = encontrarMaquinaExistente(maquinasSiguientes, limpiaNombre, limpiaCod);
    if (!existente) {
      if (!opciones.cargarMaquinas) return null;
      const nueva: Maquina = {
        id: `tareo-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
        nombre: limpiaNombre || limpiaCod,
        activa: extra?.activa !== false || activarSiempre,
        area: extra?.area || '',
        codigo: limpiaCod,
        bloqueada: false,
        tipoProducto: extra?.tipoProducto || '',
        ...(extra?.multiOp ? { multiOp: true } : {}),
        ...(extra?.meta ? { meta: extra.meta } : {}),
        ...(extra?.undPorMin ? { undPorMin: extra.undPorMin } : {}),
      };
      maquinasSiguientes.push(nueva);
      resumen.maquinasCreadas++;
      if (nueva.activa) {
        idsMaquinasEnTareo.add(nueva.id);
      }
      return nueva;
    }

    if (opciones.cargarMaquinas) {
      const debeActivar = extra?.activa !== undefined ? extra.activa : activarSiempre;
      if (debeActivar && !existente.activa) {
        existente.activa = true;
        resumen.maquinasActivadas++;
      }
      if (debeActivar) idsMaquinasEnTareo.add(existente.id);
      if (!existente.codigo && limpiaCod) existente.codigo = limpiaCod;
      if (!existente.area && extra?.area) existente.area = extra.area;
      if (!existente.tipoProducto && extra?.tipoProducto) existente.tipoProducto = extra.tipoProducto;
      if (!existente.meta && extra?.meta) existente.meta = extra.meta;
      if (!existente.undPorMin && extra?.undPorMin) existente.undPorMin = extra.undPorMin;
    }

    return existente;
  };

  if (opciones.cargarMaquinas) {
    payload.maquinas.forEach((tm) => {
      asegurarMaquina(tm.nombre, tm.codigo, tm, tm.activa !== false);
    });
  }

  if (opciones.cargarOrdenes) {
    payload.ordenes.forEach((ord) => {
      asegurarMaquina(ord.maquina, ord.codigoMaquina, undefined, true);
    });
  }
  if (opciones.cargarProducciones) {
    payload.producciones.forEach((prod) => {
      asegurarMaquina(prod.maquina, prod.codigoMaquina, undefined, true);
    });
  }

  if (opciones.cargarMaquinas && opciones.soloActivarImportadas && idsMaquinasEnTareo.size > 0) {
    maquinasSiguientes.forEach((m) => {
      if (!idsMaquinasEnTareo.has(m.id)) {
        m.activa = false;
      }
    });
  }

  const turnoSiguiente: TurnoMaquina[] = turnoActual.map((t) => ({
    ...t,
    registros: [...(t.registros || [])],
  }));

  const getOrCreateTarjeta = (maq: Maquina, instancia = 1): TurnoMaquina => {
    let t = turnoSiguiente.find((x) => x.maquinaId === maq.id && (x.instancia || 1) === instancia);
    if (!t) {
      t = {
        maquinaId: maq.id,
        instancia,
        op: '',
        objetivo: null,
        motivoParada: '',
        observaciones: '',
        personal: '',
        modeloIdx: -1,
        pliego: '',
        registros: [],
      };
      turnoSiguiente.push(t);
    }
    return t;
  };

  const tarjetasObsLimpiadas = new Set<string>();
  const limpiarObsSiReemplazo = (tarjeta: TurnoMaquina) => {
    if (opciones.modoProducciones !== 'reemplazar') return;
    const key = `${tarjeta.maquinaId}#${tarjeta.instancia || 1}`;
    if (!tarjetasObsLimpiadas.has(key)) {
      tarjeta.observaciones = '';
      tarjetasObsLimpiadas.add(key);
    }
  };

  // Apply machine-level OP / personal / parada from maquinas array if present and cargarOrdenes is enabled
  if (opciones.cargarOrdenes) {
    payload.maquinas.forEach((tm) => {
      if (!tm.op && !tm.personal && !tm.motivoParada && !tm.observaciones && opciones.modoProducciones !== 'reemplazar') return;
      const maq = encontrarMaquinaExistente(maquinasSiguientes, tm.nombre, tm.codigo);
      if (!maq) return;
      const tarjeta = getOrCreateTarjeta(maq, 1);
      limpiarObsSiReemplazo(tarjeta);

      const maqAntes = encontrarMaquinaExistente(maquinasActuales, tm.nombre, tm.codigo);
      const opNormTm = normalizarOpComparacion(tm.op || '', catalogo);
      const ordenKey = `${normalizarClave(maqAntes?.codigo || tm.codigo || maqAntes?.nombre || tm.nombre)}||${opNormTm}`;
      const decOrden = decisiones?.soloOrdenesPorClave?.[ordenKey];
      if (decOrden && !decOrden.incluir) return;

      if (tm.op) {
        const catMatch = buscarEnCatalogo(catalogo, tm.op);
        const opFinal = catMatch ? catMatch.op : tm.op;
        const mismaOpQueYaEstaba = normalizarOpComparacion(tarjeta.op, catalogo) === normalizarOpComparacion(opFinal, catalogo);
        tarjeta.op = opFinal;
        if (decOrden && decOrden.modeloIdx >= 0) {
          tarjeta.modeloIdx = decOrden.modeloIdx;
        } else if (!mismaOpQueYaEstaba) {
          tarjeta.modeloIdx = -1;
        }
        resumen.ordenesAsignadas++;
      }
      if (tm.personal) tarjeta.personal = tm.personal.toLocaleUpperCase('es-PE');
      if (tm.motivoParada) tarjeta.motivoParada = tm.motivoParada;
      else if (opciones.modoProducciones === 'reemplazar' && tm.op) tarjeta.motivoParada = '';
      if (tm.observaciones) tarjeta.observaciones = tm.observaciones;
    });

    // Group orders per machine so Multi-OP machines can assign instancia 1, 2...
    const ordenesPorMaq = new Map<string, TareoOrdenImport[]>();
    payload.ordenes.forEach((ord) => {
      const maq = encontrarMaquinaExistente(maquinasSiguientes, ord.maquina, ord.codigoMaquina);
      if (!maq) return;
      const arr = ordenesPorMaq.get(maq.id) || [];
      const yaExiste = arr.some(
        (x) =>
          x.op.toLowerCase() === ord.op.toLowerCase() &&
          normalizar(x.modelo || '') === normalizar(ord.modelo || '')
      );
      if (!yaExiste) arr.push(ord);
      ordenesPorMaq.set(maq.id, arr);
    });

    ordenesPorMaq.forEach((listaOrd, maqId) => {
      const maq = maquinasSiguientes.find((m) => m.id === maqId);
      if (!maq) return;
      listaOrd.forEach((ord, idx) => {
        const inst = maq.multiOp ? idx + 1 : 1;
        const tarjeta = getOrCreateTarjeta(maq, inst);
        limpiarObsSiReemplazo(tarjeta);

        const catMatch = buscarEnCatalogo(catalogo, ord.op);
        const opFinal = catMatch ? catMatch.op : ord.op;
        const maqAntes = encontrarMaquinaExistente(maquinasActuales, ord.maquina, ord.codigoMaquina);
        const opNorm = normalizarOpComparacion(opFinal, catalogo);
        const ordenKey = `${normalizarClave(maqAntes?.codigo || ord.codigoMaquina || maqAntes?.nombre || ord.maquina)}||${opNorm}`;
        const decOrden = decisiones?.soloOrdenesPorClave?.[ordenKey];
        if (decOrden && !decOrden.incluir) return;

        const mismaOpActual = normalizarOpComparacion(tarjeta.op, catalogo) === opNorm;
        const modeloIdxTareo = resolverModeloIndice(catMatch, maq, ord.modelo, ord.descripcion, ord.sap);

        let modeloIdxFinal = tarjeta.modeloIdx;
        if (decOrden && decOrden.modeloIdx >= 0) {
          modeloIdxFinal = decOrden.modeloIdx;
        } else if (maq.tipoProducto === 'pp') {
          modeloIdxFinal = -1;
        } else if (modeloIdxTareo >= 0) {
          modeloIdxFinal = modeloIdxTareo;
        } else if (!mismaOpActual) {
          modeloIdxFinal = -1;
        }

        tarjeta.op = opFinal;
        tarjeta.modeloIdx = modeloIdxFinal;
        if (ord.pliego !== undefined && ord.pliego !== '') tarjeta.pliego = ord.pliego;
        if (ord.personal) tarjeta.personal = ord.personal.toLocaleUpperCase('es-PE');
        if (ord.objetivo && ord.objetivo > 0) tarjeta.objetivo = ord.objetivo;
        if (ord.motivoParada) tarjeta.motivoParada = ord.motivoParada;
        if (ord.observaciones) {
          const actualObs = (tarjeta.observaciones || '').trim();
          const partes = actualObs ? actualObs.split(/\s*\/\s*/).map((s) => s.trim()).filter(Boolean) : [];
          if (!partes.some((p) => p.toLowerCase() === ord.observaciones!.trim().toLowerCase())) {
            partes.push(ord.observaciones.trim());
          }
          tarjeta.observaciones = partes.join(' / ');
        }
        resumen.ordenesAsignadas++;
      });
    });
  }

  if (opciones.cargarProducciones) {
    // If interactive decisions were provided (from CargarTareoModal's verify & split UI), apply them per grouped item
    if (decisiones?.produccionesPorClave) {
      const analisis = analizarTareoContraTurno({
        payload,
        maquinasActuales,
        turnoActual,
        catalogo,
      });

      analisis.producciones.forEach((item) => {
        const dec = decisiones.produccionesPorClave?.[item.key];
        if (!dec || !dec.incluir) return;
        if (dec.cantidadObjetivo <= 0 && dec.mermaObjetivo <= 0) return;

        const maq = encontrarMaquinaExistente(maquinasSiguientes, item.maquinaNombre, item.codigoMaquina);
        if (!maq) return;

        let tarjeta = getOrCreateTarjeta(maq, 1);
        if (maq.multiOp && item.opCatalogo) {
          const encontradas = turnoSiguiente.filter((t) => t.maquinaId === maq.id);
          const matchOp = encontradas.find(
            (t) => normalizarOpComparacion(t.op, catalogo) === normalizarOpComparacion(item.opCatalogo, catalogo)
          );
          if (matchOp) tarjeta = matchOp;
        }

        const opNormItem = normalizarOpComparacion(item.opCatalogo, catalogo);

        if (dec.accion === 'reemplazar') {
          tarjeta.registros = (tarjeta.registros || []).filter(
            (r) => normalizarOpComparacion(r.op || tarjeta.op, catalogo) !== opNormItem
          );
          if (item.observacion) {
            tarjeta.observaciones = item.observacion;
          }
        }

        const catMatch = item.opCatalogo ? buscarEnCatalogo(catalogo, item.opCatalogo) : null;
        const opFinal = catMatch ? catMatch.op : item.opCatalogo || tarjeta.op;

        if (!tarjeta.op && opFinal) {
          tarjeta.op = opFinal;
        }
        if (!tarjeta.personal && item.personal) {
          tarjeta.personal = item.personal.toLocaleUpperCase('es-PE');
        }
        if (!tarjeta.pliego && item.pliego !== '') {
          tarjeta.pliego = item.pliego;
        }

        const obsProd = limpiarTexto(item.observacion);
        if (obsProd) {
          const actualObs = (tarjeta.observaciones || '').trim();
          const partes = actualObs ? actualObs.split(/\s*\/\s*/).map((s) => s.trim()).filter(Boolean) : [];
          if (!partes.some((p) => p.toLowerCase() === obsProd.toLowerCase())) {
            partes.push(obsProd);
          }
          tarjeta.observaciones = partes.join(' / ');
        }

        const tieneSplitModelos =
          dec.distribucionModelos &&
          dec.distribucionModelos.some((d) => d.cantidad > 0 || d.merma > 0);

        if (tieneSplitModelos && dec.distribucionModelos) {
          let primerModeloElegido = -1;
          dec.distribucionModelos.forEach((d, idxD) => {
            if (d.cantidad <= 0 && d.merma <= 0) return;
            if (primerModeloElegido < 0 && d.modeloIdx >= 0) {
              primerModeloElegido = d.modeloIdx;
            }
            const modeloRes = resolverModelo(catMatch, d.modeloIdx);
            const nuevoReg: RegistroTurno = {
              id: `tareo-${Date.now()}-${idxD}-${Math.random().toString(36).slice(2, 7)}`,
              op: opFinal,
              descripcion: modeloRes.descripcion,
              sap: modeloRes.sap || '',
              pliego: item.pliego !== '' ? item.pliego : tarjeta.pliego || '',
              cantidad: d.cantidad,
              merma: d.merma,
              observacion: obsProd,
              fecha: item.fecha || new Date().toISOString(),
            };
            tarjeta.registros = [nuevoReg, ...(tarjeta.registros || [])];
            resumen.registrosCargados++;
            resumen.totalCantidad += d.cantidad;
            resumen.totalMerma += d.merma;
          });
          if (primerModeloElegido >= 0 && maq.tipoProducto !== 'pp') {
            tarjeta.modeloIdx = primerModeloElegido;
          }
        } else {
          const modeloIdxUso =
            maq.tipoProducto === 'pp'
              ? -1
              : item.modeloIdxTareo >= 0
              ? item.modeloIdxTareo
              : tarjeta.modeloIdx;
          if (modeloIdxUso >= 0 && tarjeta.modeloIdx < 0) {
            tarjeta.modeloIdx = modeloIdxUso;
          }
          const modeloRes = resolverModelo(catMatch, maq.tipoProducto === 'pp' ? -1 : modeloIdxUso);
          const nuevoReg: RegistroTurno = {
            id: `tareo-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
            op: opFinal,
            descripcion: modeloRes.descripcion,
            sap: modeloRes.sap || '',
            pliego: item.pliego !== '' ? item.pliego : tarjeta.pliego || '',
            cantidad: dec.cantidadObjetivo,
            merma: dec.mermaObjetivo,
            observacion: obsProd,
            fecha: item.fecha || new Date().toISOString(),
          };
          tarjeta.registros = [nuevoReg, ...(tarjeta.registros || [])];
          resumen.registrosCargados++;
          resumen.totalCantidad += dec.cantidadObjetivo;
          resumen.totalMerma += dec.mermaObjetivo;
        }
      });
    } else {
      // Legacy / non-interactive fallback
      const maquinasLimpiadasParaReemplazo = new Set<string>();

      payload.producciones.forEach((prod) => {
        const maq = encontrarMaquinaExistente(maquinasSiguientes, prod.maquina, prod.codigoMaquina);
        if (!maq) return;

        let tarjeta = getOrCreateTarjeta(maq, 1);
        if (maq.multiOp && prod.op) {
          const encontradas = turnoSiguiente.filter((t) => t.maquinaId === maq.id);
          const matchOp = encontradas.find(
            (t) => t.op && t.op.toLowerCase() === prod.op.toLowerCase()
          );
          if (matchOp) {
            tarjeta = matchOp;
          }
        }

        if (opciones.modoProducciones === 'reemplazar') {
          const replaceKey = `${maq.id}#${tarjeta.instancia || 1}`;
          if (!maquinasLimpiadasParaReemplazo.has(replaceKey)) {
            tarjeta.registros = [];
            limpiarObsSiReemplazo(tarjeta);
            maquinasLimpiadasParaReemplazo.add(replaceKey);
          }
        }

        const catMatch = prod.op ? buscarEnCatalogo(catalogo, prod.op) : null;
        const opFinal = catMatch ? catMatch.op : prod.op || tarjeta.op;
        const modeloIdx =
          catMatch && opFinal
            ? resolverModeloIndice(catMatch, maq, prod.modelo, prod.descripcion, prod.sap)
            : tarjeta.modeloIdx;

        if (!tarjeta.op && opFinal) {
          tarjeta.op = opFinal;
          tarjeta.modeloIdx = modeloIdx;
        }
        if (!tarjeta.personal && prod.personal) {
          tarjeta.personal = prod.personal.toLocaleUpperCase('es-PE');
        }

        const modeloResuelto = resolverModelo(catMatch, maq.tipoProducto === 'pp' ? -1 : modeloIdx);
        const descFinal =
          limpiarTexto(prod.descripcion) ||
          modeloResuelto.descripcion ||
          limpiarTexto(prod.modelo);
        const sapFinal = limpiarTexto(prod.sap) || modeloResuelto.sap || '';
        const obsProd = limpiarTexto(prod.observacion);

        if (obsProd) {
          const actualObs = (tarjeta.observaciones || '').trim();
          const partes = actualObs ? actualObs.split(/\s*\/\s*/).map((s) => s.trim()).filter(Boolean) : [];
          if (!partes.some((p) => p.toLowerCase() === obsProd.toLowerCase())) {
            partes.push(obsProd);
          }
          tarjeta.observaciones = partes.join(' / ');
        }

        const nuevoReg: RegistroTurno = {
          id: `tareo-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
          op: opFinal,
          descripcion: descFinal,
          sap: sapFinal,
          pliego: prod.pliego !== undefined && prod.pliego !== '' ? prod.pliego : tarjeta.pliego || '',
          cantidad: prod.cantidad,
          merma: prod.merma,
          observacion: obsProd,
          fecha: prod.fecha || new Date().toISOString(),
        };

        tarjeta.registros = [nuevoReg, ...(tarjeta.registros || [])];
        resumen.registrosCargados++;
        resumen.totalCantidad += prod.cantidad;
        resumen.totalMerma += prod.merma;
      });
    }
  }

  return {
    maquinasSiguientes,
    turnoSiguiente,
    resumen,
  };
}

