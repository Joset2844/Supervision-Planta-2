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
  modoProducciones: 'reemplazar' | 'agregar';
}

export interface AplicarTareoResultado {
  maquinasCreadas: number;
  maquinasActivadas: number;
  ordenesAsignadas: number;
  registrosCargados: number;
  totalCantidad: number;
  totalMerma: number;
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
  if (s === 'pp' || s.includes('proceso')) return 'pp';
  if (s === 'pt' || s.includes('terminado')) return 'pt';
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
  if (item.datos && typeof item.datos === 'object' && !Array.isArray(item.datos)) {
    return { ...item, ...item.datos };
  }
  if (item.payload && typeof item.payload === 'object' && !Array.isArray(item.payload)) {
    return { ...item, ...item.payload };
  }
  return item;
}

function parseMaquinaRow(rawItem: any): TareoMaquinaImport | null {
  const r = unwrapDataField(rawItem);
  if (!r || typeof r !== 'object') return null;
  const nombre = limpiarTexto(
    pickField(r, ['nombre', 'maquina', 'maquinaNombre', 'nombreMaquina', 'nombre_maquina', 'equipo', 'linea'])
  );
  const codigo = limpiarTexto(
    pickField(r, ['codigo', 'codigoMaquina', 'codigo_maquina', 'codMaquina', 'cod_maq', 'cod'])
  );
  if (!nombre && !codigo) return null;

  const op = limpiarTexto(pickField(r, ['op', 'opActual', 'op_actual', 'odt', 'odtCod', 'orden']));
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
    tipoProducto: normalizarTipoProd(pickField(r, ['tipoProducto', 'tipo_producto', 'tipo', 'proceso'])),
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
  const maquina = limpiarTexto(
    pickField(r, ['maquina', 'maquinaNombre', 'nombreMaquina', 'nombre_maquina', 'nombre', 'equipo'])
  );
  const codigoMaquina = limpiarTexto(
    pickField(r, ['codigoMaquina', 'codigo_maquina', 'codMaquina', 'cod_maq', 'codigo'])
  );
  const op = limpiarTexto(pickField(r, ['op', 'odt', 'odtCod', 'orden', 'numeroOp', 'nroOp']));
  if ((!maquina && !codigoMaquina) || !op) return null;

  const objetivoVal = parsearCantidad(pickField(r, ['objetivo', 'meta', 'cantidadObjetivo', 'cantidad_objetivo', 'programado']));

  return {
    maquina: maquina || codigoMaquina,
    codigoMaquina,
    op,
    modelo: limpiarTexto(pickField(r, ['modelo', 'variante', 'color'])),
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
  const maquina = limpiarTexto(
    pickField(r, ['maquina', 'maquinaNombre', 'nombreMaquina', 'nombre_maquina', 'nombre', 'equipo'])
  );
  const codigoMaquina = limpiarTexto(
    pickField(r, ['codigoMaquina', 'codigo_maquina', 'codMaquina', 'cod_maq', 'codigo'])
  );
  const op = limpiarTexto(pickField(r, ['op', 'odt', 'odtCod', 'orden', 'numeroOp', 'nroOp']));

  const cantidad = parsearCantidad(
    pickField(r, [
      'cantidad',
      'realizado',
      'cantidadRealizada',
      'cantidad_realizada',
      'cantRealizada',
      'producido',
      'total',
      'buenas',
      'unidades',
      'avance',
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
    modelo: limpiarTexto(pickField(r, ['modelo', 'variante', 'color'])),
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
    const arrProd = pickField(obj, ['producciones', 'productions', 'avances', 'registros', 'cantidades', 'items', 'filas']);

    if (Array.isArray(arrMaq)) {
      arrMaq.forEach((row) => registrarMaquina(parseMaquinaRow(row)));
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
          registrarMaquina(parseMaquinaRow(row));
          if (p.op) {
            const o = parseOrdenRow(row);
            if (o) ordenesList.push(o);
          }
        }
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

function resolverModeloIndice(
  match: CatalogoItem | null,
  maquina: Maquina,
  modeloTexto?: string,
  descripcionTexto?: string,
  sapTexto?: string
): number {
  if (!match || !match.modelos || match.modelos.length <= 1) return -1;
  if (maquina.tipoProducto === 'pp') return -1;

  const sapNorm = limpiarTexto(sapTexto).toLowerCase();
  if (sapNorm) {
    const idxSap = match.modelos.findIndex((mo) => limpiarTexto(mo.sap).toLowerCase() === sapNorm);
    if (idxSap >= 0) return idxSap;
  }

  const modNorm = normalizar(modeloTexto || '');
  if (modNorm) {
    const idxMod = match.modelos.findIndex(
      (mo) =>
        normalizar(mo.modelo || '') === modNorm ||
        normalizar(mo.descripcion || '').includes(modNorm)
    );
    if (idxMod >= 0) return idxMod;
  }

  const descNorm = normalizar(descripcionTexto || '');
  if (descNorm) {
    const idxDesc = match.modelos.findIndex((mo) => normalizar(mo.descripcion || '') === descNorm);
    if (idxDesc >= 0) return idxDesc;
  }

  return -1;
}

export function aplicarDatosTareoATurno(params: {
  payload: TareoPayloadNormalizado;
  opciones: AplicarTareoOpciones;
  maquinasActuales: Maquina[];
  turnoActual: TurnoMaquina[];
  catalogo: CatalogoItem[];
}): {
  maquinasSiguientes: Maquina[];
  turnoSiguiente: TurnoMaquina[];
  resumen: AplicarTareoResultado;
} {
  const { payload, opciones, maquinasActuales, turnoActual, catalogo } = params;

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

  // Ensure machines referenced in orders/productions are also resolved/activated if cargarMaquinas is on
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
      if (tm.op) {
        const catMatch = buscarEnCatalogo(catalogo, tm.op);
        tarjeta.op = catMatch ? catMatch.op : tm.op;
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
      // Avoid duplicate exact OP+modelo in the same machine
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
        const modeloIdx = resolverModeloIndice(catMatch, maq, ord.modelo, ord.descripcion, ord.sap);

        tarjeta.op = opFinal;
        tarjeta.modeloIdx = modeloIdx;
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
    const maquinasLimpiadasParaReemplazo = new Set<string>();

    payload.producciones.forEach((prod) => {
      const maq = encontrarMaquinaExistente(maquinasSiguientes, prod.maquina, prod.codigoMaquina);
      if (!maq) return;

      // Pick target tarjeta matching OP if multiOp, else instancia 1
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

  return {
    maquinasSiguientes,
    turnoSiguiente,
    resumen,
  };
}
