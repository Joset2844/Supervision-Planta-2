import { CatalogoItem, FilaTurnoExcel, Maquina, RegistroTurno, TurnoMaquina } from '../types';
import { buscarEnCatalogo, normalizar, resolverModelo } from './excel';

export interface FuenteTurnoHistorial {
  fecha?: string;
  tipo?: string;
  filas?: FilaTurnoExcel[];
  turno?: TurnoMaquina[] | null;
}

export interface CopiarTurnoHistorialOpciones {
  soloActivarDelTurno: boolean;
  incluirAvances: boolean;
}

export interface ResumenPrevioHistorial {
  maquinasNomes: string[];
  maquinasCount: number;
  registrosCount: number;
  totalUnidades: number;
  totalMerma: number;
}

export interface ResultadoCopiaHistorial {
  maquinasSiguientes: Maquina[];
  turnoSiguiente: TurnoMaquina[];
  resumen: {
    maquinasActivas: number;
    maquinasCreadas: number;
    registrosCargados: number;
    totalUnidades: number;
    totalMerma: number;
  };
}

function normClave(v: any): string {
  return normalizar(String(v ?? '').replace(/\s+/g, ' '));
}

function normCodigo(v: any): string {
  return String(v ?? '').trim().toLowerCase().replace(/[^a-z0-9]/g, '');
}

function normalizarArea(raw: any): 'vasos_envases' | 'papel_carton' | '' {
  const s = normalizar(raw);
  if (!s) return '';
  if (s.includes('vaso') || s.includes('envase')) return 'vasos_envases';
  if (s.includes('papel') || s.includes('carton')) return 'papel_carton';
  return '';
}

function normalizarTipoProd(raw: any): 'pp' | 'pt' | '' {
  const s = normalizar(raw);
  if (s === 'pp') return 'pp';
  if (s === 'pt') return 'pt';
  return '';
}

function parsearObservacionesFila(raw: string): {
  pliego: number | string;
  motivoParada: string;
  observacion: string;
} {
  let pliego: number | string = '';
  let motivoParada = '';
  const obsRestantes: string[] = [];

  const partes = String(raw || '')
    .split(/\s*\|\s*/)
    .map((p) => p.trim())
    .filter(Boolean);

  partes.forEach((p) => {
    if (/^tira$/i.test(p)) {
      pliego = 'Tira';
      return;
    }
    if (/^retira$/i.test(p)) {
      pliego = 'Retira';
      return;
    }
    const mPliego = p.match(/^pliego\s+(\d+)$/i);
    if (mPliego) {
      pliego = parseInt(mPliego[1], 10);
      return;
    }
    const mParada = p.match(/^detenida:\s*(.+)$/i);
    if (mParada) {
      motivoParada = mParada[1].trim();
      return;
    }
    obsRestantes.push(p);
  });

  return {
    pliego,
    motivoParada,
    observacion: obsRestantes.join(' | '),
  };
}

function resolverModeloIdxDesdeFila(
  catMatch: CatalogoItem | null,
  maq: Maquina,
  sap: string,
  producto: string
): number {
  if (!catMatch || !catMatch.modelos || catMatch.modelos.length === 0) return -1;
  if (maq.tipoProducto === 'pp' && catMatch.modelos.length > 1) {
    // Check if fila matches a specific model in PP or "Todos"
    const prodSinPliego = String(producto || '').replace(/\s*-\s*(Tira|Retira|Pliego \d+)$/i, '').trim();
    if (!sap && prodSinPliego === resolverModelo(catMatch, -1).descripcion) {
      return -1;
    }
  }
  const sapClean = String(sap || '').trim().toLowerCase();
  if (sapClean) {
    const idxSap = catMatch.modelos.findIndex(
      (mo) => String(mo.sap || '').trim().toLowerCase() === sapClean
    );
    if (idxSap >= 0) return idxSap;
  }
  const prodNorm = normClave(String(producto || '').replace(/\s*-\s*(Tira|Retira|Pliego \d+)$/i, ''));
  if (prodNorm) {
    const idxDesc = catMatch.modelos.findIndex(
      (mo) =>
        normClave(mo.descripcion) === prodNorm ||
        (mo.modelo && prodNorm.includes(normClave(mo.modelo)))
    );
    if (idxDesc >= 0) return idxDesc;
  }
  return catMatch.modelos.length === 1 ? 0 : -1;
}

function encontrarMaquinaEnLista(
  lista: Maquina[],
  nombre?: string,
  codigo?: string,
  preferId?: string
): Maquina | undefined {
  if (preferId) {
    const porId = lista.find((m) => m.id === preferId);
    if (porId) return porId;
  }
  const cod = normCodigo(codigo);
  if (cod) {
    const porCod = lista.find((m) => normCodigo(m.codigo) === cod);
    if (porCod) return porCod;
  }
  const nom = normClave(nombre);
  if (nom) {
    const porNom = lista.find((m) => normClave(m.nombre) === nom);
    if (porNom) return porNom;
  }
  return undefined;
}

export function resumenPrevioTurnoHistorial(
  fuente: FuenteTurnoHistorial,
  maquinasActuales: Maquina[]
): ResumenPrevioHistorial {
  const filas = Array.isArray(fuente.filas) ? fuente.filas : [];
  const turnoRaw = Array.isArray(fuente.turno) ? fuente.turno : [];

  const nombresSet = new Map<string, string>();
  filas.forEach((f) => {
    const key = normCodigo(f.codigoMaquina) || normClave(f.maquina);
    if (key && !nombresSet.has(key)) {
      nombresSet.set(key, f.maquina || f.codigoMaquina);
    }
  });

  if (nombresSet.size === 0 && turnoRaw.length > 0) {
    turnoRaw.forEach((t) => {
      const m = maquinasActuales.find((x) => x.id === t.maquinaId);
      if (m) {
        const key = normCodigo(m.codigo) || normClave(m.nombre) || m.id;
        if (!nombresSet.has(key)) nombresSet.set(key, m.nombre);
      }
    });
  }

  const totalFilas = filas.reduce((a, f) => a + (Number(f.total) || 0), 0);
  const mermaFilas = filas.reduce((a, f) => a + (Number(f.merma) || 0), 0);

  let registrosCount = 0;
  let totalTurno = 0;
  let mermaTurno = 0;
  turnoRaw.forEach((t) => {
    (t.registros || []).forEach((r) => {
      registrosCount++;
      totalTurno += Number(r.cantidad) || 0;
      mermaTurno += Number(r.merma) || 0;
    });
  });

  const filasConMovimiento = filas.filter((f) => (f.total || 0) > 0 || (f.merma || 0) > 0).length;

  return {
    maquinasNomes: Array.from(nombresSet.values()),
    maquinasCount: nombresSet.size,
    registrosCount:
      turnoRaw.length > 0 && totalTurno === totalFilas && mermaTurno === mermaFilas
        ? registrosCount
        : filasConMovimiento,
    totalUnidades: filas.length > 0 ? totalFilas : totalTurno,
    totalMerma: filas.length > 0 ? mermaFilas : mermaTurno,
  };
}

export function prepararCopiaTurnoDesdeHistorial(params: {
  fuente: FuenteTurnoHistorial;
  maquinasActuales: Maquina[];
  catalogo: CatalogoItem[];
  opciones: CopiarTurnoHistorialOpciones;
}): ResultadoCopiaHistorial {
  const { fuente, maquinasActuales, catalogo, opciones } = params;
  const filas = Array.isArray(fuente.filas) ? fuente.filas : [];
  const turnoRaw = Array.isArray(fuente.turno) ? fuente.turno : [];

  const maquinasSiguientes: Maquina[] = maquinasActuales.map((m) => ({ ...m }));
  const idsActivasShift = new Set<string>();
  let maquinasCreadas = 0;

  const asegurarMaquinaDeFila = (f: FilaTurnoExcel): Maquina => {
    let maq = encontrarMaquinaEnLista(maquinasSiguientes, f.maquina, f.codigoMaquina);
    if (!maq) {
      maq = {
        id: `maq-hist-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
        nombre: String(f.maquina || f.codigoMaquina || 'Máquina').trim(),
        activa: true,
        area: normalizarArea(f.area),
        codigo: String(f.codigoMaquina || '').trim(),
        bloqueada: false,
        tipoProducto: normalizarTipoProd(f.tipoProducto),
      };
      maquinasSiguientes.push(maq);
      maquinasCreadas++;
    } else {
      maq.activa = true;
      if (!maq.codigo && f.codigoMaquina) maq.codigo = f.codigoMaquina;
      if (!maq.area && f.area) maq.area = normalizarArea(f.area);
      if (!maq.tipoProducto && f.tipoProducto) maq.tipoProducto = normalizarTipoProd(f.tipoProducto);
    }
    idsActivasShift.add(maq.id);
    return maq;
  };

  // Resolve all active machines represented in filas (authoritative list of active machines of the shift)
  filas.forEach((f) => {
    asegurarMaquinaDeFila(f);
  });

  // Fallback: if no filas, activate machines referenced by turnoRaw
  if (filas.length === 0 && turnoRaw.length > 0) {
    turnoRaw.forEach((t) => {
      const maq = maquinasSiguientes.find((m) => m.id === t.maquinaId);
      if (maq) {
        maq.activa = true;
        idsActivasShift.add(maq.id);
      }
    });
  }

  if (opciones.soloActivarDelTurno && idsActivasShift.size > 0) {
    maquinasSiguientes.forEach((m) => {
      if (!idsActivasShift.has(m.id)) {
        m.activa = false;
      }
    });
  }

  // Filter turnoRaw to cards belonging to active machines in this shift
  const cardsTurnoValidas = turnoRaw.filter((t) => {
    const maq = maquinasSiguientes.find((m) => m.id === t.maquinaId);
    return Boolean(maq && idsActivasShift.has(maq.id));
  });

  // Check if turnoRaw matches filas totals & machine/OP coverage (no post-save edits in Historial Editor)
  const totalFilasSum = filas.reduce((a, f) => a + (Number(f.total) || 0), 0);
  const mermaFilasSum = filas.reduce((a, f) => a + (Number(f.merma) || 0), 0);

  let totalTurnoSum = 0;
  let mermaTurnoSum = 0;
  cardsTurnoValidas.forEach((t) => {
    (t.registros || []).forEach((r) => {
      totalTurnoSum += Number(r.cantidad) || 0;
      mermaTurnoSum += Number(r.merma) || 0;
    });
  });

  const opsDeFilas = new Set(
    filas.map((f) => `${normClave(f.maquina)}|${String(f.op || '').trim().toLowerCase()}`)
  );
  const opsDeTurnoCards = new Set<string>();
  cardsTurnoValidas.forEach((t) => {
    const maq = maquinasSiguientes.find((m) => m.id === t.maquinaId);
    const nom = normClave(maq?.nombre || '');
    if (t.op) opsDeTurnoCards.add(`${nom}|${t.op.trim().toLowerCase()}`);
    (t.registros || []).forEach((r) => {
      const rOp = (r.op || t.op || '').trim().toLowerCase();
      opsDeTurnoCards.add(`${nom}|${rOp}`);
    });
    if (!t.op && (!t.registros || t.registros.length === 0)) {
      opsDeTurnoCards.add(`${nom}|`);
    }
  });

  const coincideExactoTurno =
    cardsTurnoValidas.length > 0 &&
    (filas.length === 0 ||
      (totalTurnoSum === totalFilasSum &&
        mermaTurnoSum === mermaFilasSum &&
        Array.from(opsDeFilas).every((k) => opsDeTurnoCards.has(k)) &&
        Array.from(opsDeTurnoCards).every((k) => opsDeFilas.has(k))));

  let turnoSiguiente: TurnoMaquina[] = [];
  let registrosCargados = 0;
  let totalUnidades = 0;
  let totalMerma = 0;
  const baseStamp = Date.now();

  if (coincideExactoTurno) {
    turnoSiguiente = cardsTurnoValidas.map((t, idxT) => {
      const regs: RegistroTurno[] = opciones.incluirAvances
        ? (t.registros || []).map((r, idxR) => {
            const cant = Number(r.cantidad) || 0;
            const merma = Number(r.merma) || 0;
            registrosCargados++;
            totalUnidades += cant;
            totalMerma += merma;
            return {
              ...r,
              id: `hist-${baseStamp}-${idxT}-${idxR}-${Math.random().toString(36).slice(2, 6)}`,
              cantidad: cant,
              merma,
            };
          })
        : [];

      const maqRef = maquinasSiguientes.find((m) => m.id === t.maquinaId);
      if (maqRef && (t.instancia || 1) > 1) {
        maqRef.multiOp = true;
      }

      return {
        ...t,
        instancia: t.instancia || 1,
        op: t.op || '',
        objetivo: typeof t.objetivo === 'number' ? t.objetivo : null,
        motivoParada: t.motivoParada || '',
        observaciones: t.observaciones || '',
        personal: t.personal || '',
        modeloIdx: typeof t.modeloIdx === 'number' ? t.modeloIdx : -1,
        pliego: t.pliego ?? '',
        registros: regs,
      };
    });
  } else {
    // Reconstruct from filas (for older shifts without turno snapshot or edited shifts in Historial)
    // Build metadata map from turnoRaw if available
    const metaPorMaq = new Map<string, TurnoMaquina[]>();
    cardsTurnoValidas.forEach((t) => {
      const arr = metaPorMaq.get(t.maquinaId) || [];
      arr.push(t);
      metaPorMaq.set(t.maquinaId, arr);
    });

    const gruposPorMaqId = new Map<string, { maq: Maquina; filas: FilaTurnoExcel[] }>();
    filas.forEach((f) => {
      const maq = asegurarMaquinaDeFila(f);
      const entry = gruposPorMaqId.get(maq.id) || { maq, filas: [] };
      entry.filas.push(f);
      gruposPorMaqId.set(maq.id, entry);
    });

    const fechaIsoBase = fuente.fecha
      ? `${fuente.fecha}T12:00:00.000Z`
      : new Date().toISOString();

    let seq = 0;
    gruposPorMaqId.forEach(({ maq, filas: filasMaq }) => {
      const tarjetasPrev = metaPorMaq.get(maq.id) || [];
      const esMultiTarjeta = Boolean(maq.multiOp) && filasMaq.length > 1;
      if (esMultiTarjeta) maq.multiOp = true;

      if (esMultiTarjeta) {
        filasMaq.forEach((f, idx) => {
          const parsed = parsearObservacionesFila(f.observaciones);
          const metaCard = tarjetasPrev.find((t) => t.op === f.op) || tarjetasPrev[idx];
          const catMatch = f.op ? buscarEnCatalogo(catalogo, f.op) : null;
          const modeloIdx = resolverModeloIdxDesdeFila(catMatch, maq, f.sap, f.producto);
          const pliegoFinal = parsed.pliego !== '' ? parsed.pliego : metaCard?.pliego ?? '';
          const cant = Number(f.total) || 0;
          const merma = Number(f.merma) || 0;

          const regs: RegistroTurno[] = [];
          if (opciones.incluirAvances && (cant > 0 || merma > 0)) {
            registrosCargados++;
            totalUnidades += cant;
            totalMerma += merma;
            regs.push({
              id: `hist-${baseStamp}-${seq++}-${Math.random().toString(36).slice(2, 6)}`,
              op: f.op || '',
              descripcion: f.producto || '',
              sap: f.sap || '',
              pliego: pliegoFinal,
              cantidad: cant,
              merma,
              observacion: parsed.observacion,
              fecha: fechaIsoBase,
            });
          }

          turnoSiguiente.push({
            maquinaId: maq.id,
            instancia: idx + 1,
            op: f.op || '',
            objetivo: metaCard?.objetivo ?? null,
            motivoParada: parsed.motivoParada || metaCard?.motivoParada || '',
            observaciones: parsed.observacion,
            personal: metaCard?.personal || '',
            modeloIdx,
            pliego: pliegoFinal,
            registros: regs,
          });
        });
      } else {
        const metaCard = tarjetasPrev[0];
        const regs: RegistroTurno[] = [];
        let opFinal = '';
        let modeloIdxFinal = -1;
        let pliegoFinal: number | string = '';
        let motivoParadaFinal = metaCard?.motivoParada || '';
        const obsSet: string[] = [];

        filasMaq.forEach((f) => {
          const parsed = parsearObservacionesFila(f.observaciones);
          if (parsed.motivoParada && !motivoParadaFinal) {
            motivoParadaFinal = parsed.motivoParada;
          }
          if (parsed.observacion && !obsSet.some((x) => x.toLowerCase() === parsed.observacion.toLowerCase())) {
            obsSet.push(parsed.observacion);
          }

          const pliegoRow = parsed.pliego !== '' ? parsed.pliego : metaCard?.pliego ?? '';
          if (f.op) {
            opFinal = f.op;
            const catMatch = buscarEnCatalogo(catalogo, f.op);
            modeloIdxFinal = resolverModeloIdxDesdeFila(catMatch, maq, f.sap, f.producto);
            if (pliegoRow !== '') pliegoFinal = pliegoRow;
          }

          const cant = Number(f.total) || 0;
          const merma = Number(f.merma) || 0;
          if (opciones.incluirAvances && (cant > 0 || merma > 0)) {
            registrosCargados++;
            totalUnidades += cant;
            totalMerma += merma;
            regs.push({
              id: `hist-${baseStamp}-${seq++}-${Math.random().toString(36).slice(2, 6)}`,
              op: f.op || '',
              descripcion: f.producto || '',
              sap: f.sap || '',
              pliego: pliegoRow,
              cantidad: cant,
              merma,
              observacion: parsed.observacion,
              fecha: fechaIsoBase,
            });
          }
        });

        turnoSiguiente.push({
          maquinaId: maq.id,
          instancia: 1,
          op: opFinal,
          objetivo: metaCard?.objetivo ?? null,
          motivoParada: motivoParadaFinal,
          observaciones: obsSet.join(' / '),
          personal: metaCard?.personal || '',
          modeloIdx: modeloIdxFinal,
          pliego: pliegoFinal,
          registros: regs,
        });
      }
    });
  }

  return {
    maquinasSiguientes,
    turnoSiguiente,
    resumen: {
      maquinasActivas: idsActivasShift.size,
      maquinasCreadas,
      registrosCargados,
      totalUnidades,
      totalMerma,
    },
  };
}
