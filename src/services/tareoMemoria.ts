import { STORAGE_KEYS } from './storage';

export interface MemoriaModeloTareo {
  opKey: string;
  maqKey: string;
  proporciones?: Record<number, number>;
  ultimasCantidades?: Record<number, number>;
  ultimoModeloIdx?: number;
  actualizadoEn: string;
}

const MAX_ENTRADAS = 100;

function normalizarOpKey(op: string): string {
  let s = String(op || '').trim().toUpperCase();
  if (!s) return '';
  s = s.replace(/^(?:O\.?\s*P\.?|ODT|N[°º.]?|#)\s*[-:#.]?\s*/i, '').trim();
  if (/^\d+$/.test(s)) {
    s = s.replace(/^0+/, '') || '0';
  }
  return s;
}

function normalizarMaqKey(maquinaNombre: string, codigoMaquina?: string): string {
  return String(codigoMaquina || maquinaNombre || '').trim().toLowerCase();
}

export function cargarMemoriaModelosTareo(): Record<string, MemoriaModeloTareo> {
  try {
    const raw = localStorage.getItem(STORAGE_KEYS.TAREO_MODELOS_MEMORIA);
    if (!raw) return {};
    const parsed = JSON.parse(raw);
    return parsed && typeof parsed === 'object' ? parsed : {};
  } catch {
    return {};
  }
}

function persistirMemoria(mapa: Record<string, MemoriaModeloTareo>) {
  try {
    const entries = Object.entries(mapa);
    if (entries.length > MAX_ENTRADAS) {
      entries.sort((a, b) => String(b[1].actualizadoEn || '').localeCompare(String(a[1].actualizadoEn || '')));
      const recortado: Record<string, MemoriaModeloTareo> = {};
      entries.slice(0, MAX_ENTRADAS).forEach(([k, v]) => {
        recortado[k] = v;
      });
      localStorage.setItem(STORAGE_KEYS.TAREO_MODELOS_MEMORIA, JSON.stringify(recortado));
    } else {
      localStorage.setItem(STORAGE_KEYS.TAREO_MODELOS_MEMORIA, JSON.stringify(mapa));
    }
  } catch {}
}

export function guardarDistribucionModelosTareo(
  mapa: Record<string, MemoriaModeloTareo>,
  params: {
    maquinaNombre: string;
    codigoMaquina?: string;
    op: string;
    cantPorModelo: Record<number, number>;
  }
) {
  const opKey = normalizarOpKey(params.op);
  const maqKey = normalizarMaqKey(params.maquinaNombre, params.codigoMaquina);
  if (!opKey) return;

  const total = Object.values(params.cantPorModelo).reduce((s, v) => s + (v > 0 ? v : 0), 0);
  if (total <= 0) return;

  const proporciones: Record<number, number> = {};
  const ultimasCantidades: Record<number, number> = {};
  let dominanteIdx = -1;
  let dominanteVal = -1;

  Object.entries(params.cantPorModelo).forEach(([idxStr, val]) => {
    const idx = Number(idxStr);
    if (!isNaN(idx) && val > 0) {
      ultimasCantidades[idx] = val;
      proporciones[idx] = val / total;
      if (val > dominanteVal) {
        dominanteVal = val;
        dominanteIdx = idx;
      }
    }
  });

  const clave = `${maqKey}||${opKey}`;
  const existente = mapa[clave];
  mapa[clave] = {
    opKey,
    maqKey,
    proporciones,
    ultimasCantidades,
    ultimoModeloIdx:
      Object.keys(ultimasCantidades).length === 1 ? dominanteIdx : existente?.ultimoModeloIdx,
    actualizadoEn: new Date().toISOString(),
  };
}

export function guardarModeloUnicoTareo(
  mapa: Record<string, MemoriaModeloTareo>,
  params: {
    maquinaNombre: string;
    codigoMaquina?: string;
    op: string;
    modeloIdx: number;
  }
) {
  const opKey = normalizarOpKey(params.op);
  const maqKey = normalizarMaqKey(params.maquinaNombre, params.codigoMaquina);
  if (!opKey || params.modeloIdx < 0) return;

  const clave = `${maqKey}||${opKey}`;
  const existente = mapa[clave];
  mapa[clave] = {
    ...existente,
    opKey,
    maqKey,
    ultimoModeloIdx: params.modeloIdx,
    actualizadoEn: new Date().toISOString(),
  };
}

export function guardarMemoriaCompleta(mapa: Record<string, MemoriaModeloTareo>) {
  persistirMemoria(mapa);
}

export function buscarMemoriaModelosTareo(
  mapa: Record<string, MemoriaModeloTareo>,
  maquinaNombre: string,
  codigoMaquina: string | undefined,
  op: string
): MemoriaModeloTareo | null {
  const opKey = normalizarOpKey(op);
  const maqKey = normalizarMaqKey(maquinaNombre, codigoMaquina);
  if (!opKey) return null;

  const exacta = mapa[`${maqKey}||${opKey}`];
  if (exacta) return exacta;

  // Fallback: most recent record for the same OP across machines
  let mejor: MemoriaModeloTareo | null = null;
  Object.values(mapa).forEach((entry) => {
    if (entry.opKey !== opKey) return;
    if (!mejor || String(entry.actualizadoEn || '') > String(mejor.actualizadoEn || '')) {
      mejor = entry;
    }
  });
  return mejor;
}

/**
 * Splits `cantidadObjetivo` across valid `modelosOpciones` using saved proportions
 * with largest-remainder integer rounding so the sum equals `cantidadObjetivo` exactly.
 */
export function calcularRepartoSugerido(
  memoria: MemoriaModeloTareo | null,
  modelosIndicesValidos: number[],
  cantidadObjetivo: number
): Record<number, number> | null {
  if (!memoria || !memoria.proporciones || cantidadObjetivo <= 0 || modelosIndicesValidos.length === 0) {
    return null;
  }

  const validSet = new Set(modelosIndicesValidos);
  const pesos: Array<{ idx: number; peso: number }> = [];
  let sumaPesos = 0;

  Object.entries(memoria.proporciones).forEach(([idxStr, peso]) => {
    const idx = Number(idxStr);
    if (!isNaN(idx) && validSet.has(idx) && peso > 0) {
      pesos.push({ idx, peso });
      sumaPesos += peso;
    }
  });

  if (pesos.length === 0 || sumaPesos <= 0) return null;

  const raw = pesos.map((p) => {
    const exacto = (cantidadObjetivo * p.peso) / sumaPesos;
    const base = Math.floor(exacto);
    return { idx: p.idx, base, frac: exacto - base };
  });

  const sumaBase = raw.reduce((s, r) => s + r.base, 0);
  let restante = Math.max(0, Math.round(cantidadObjetivo) - sumaBase);

  raw.sort((a, b) => b.frac - a.frac);
  for (let i = 0; i < raw.length && restante > 0; i++) {
    raw[i].base += 1;
    restante--;
  }

  const resultado: Record<number, number> = {};
  modelosIndicesValidos.forEach((idx) => {
    resultado[idx] = 0;
  });
  raw.forEach((r) => {
    resultado[r.idx] = r.base;
  });

  return resultado;
}
