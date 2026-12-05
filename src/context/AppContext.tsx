import React, { createContext, useContext, useState, useEffect, useCallback } from 'react';
import {
  CatalogoItem,
  ListaItem,
  Maquina,
  TurnoMaquina,
  HistorialTurnoLocal,
  PlantillaItem,
  MetaTurno,
  SupabaseSession,
  FilaTurnoExcel,
  TabType,
} from '../types';
import {
  STORAGE_KEYS,
  loadInitialData,
  saveStorageItem,
  getTodayDateString,
} from '../services/storage';
import {
  getSupabaseConfig,
  getStoredSession,
  sbFetch,
  saveSession,
} from '../services/supabase';
import { generarFilasTurno, parsearCodigosMaquinas, normalizarCatalogoItem } from '../services/excel';
import { generarReporteProduccion } from '../services/reports';

export interface ToastMessage {
  id: string;
  type: 'ok' | 'error';
  text: string;
}

interface AppContextType {
  activeTab: TabType;
  setActiveTab: (tab: TabType) => void;
  subTabInventario: 'agregar' | 'consultar';
  setSubTabInventario: (tab: 'agregar' | 'consultar') => void;
  subTabHistorial: 'turnos' | 'buscar_op' | 'buscar_maquina';
  setSubTabHistorial: (tab: 'turnos' | 'buscar_op' | 'buscar_maquina') => void;
  opPreseleccionadaHistorial: string;
  setOpPreseleccionadaHistorial: React.Dispatch<React.SetStateAction<string>>;
  irAHistorialOp: (op: string) => void;

  catalogo: CatalogoItem[];
  setCatalogo: React.Dispatch<React.SetStateAction<CatalogoItem[]>>;
  lista: ListaItem[];
  setLista: React.Dispatch<React.SetStateAction<ListaItem[]>>;
  maquinas: Maquina[];
  setMaquinas: React.Dispatch<React.SetStateAction<Maquina[]>>;
  turno: TurnoMaquina[];
  setTurno: React.Dispatch<React.SetStateAction<TurnoMaquina[]>>;
  historial: HistorialTurnoLocal[];
  setHistorial: React.Dispatch<React.SetStateAction<HistorialTurnoLocal[]>>;
  plantilla: PlantillaItem[];
  setPlantilla: React.Dispatch<React.SetStateAction<PlantillaItem[]>>;
  metaTurno: MetaTurno;
  setMetaTurno: React.Dispatch<React.SetStateAction<MetaTurno>>;
  session: SupabaseSession | null;
  setSession: (s: SupabaseSession | null) => void;

  toasts: ToastMessage[];
  showToast: (type: 'ok' | 'error', text: string) => void;
  removeToast: (id: string) => void;

  sincronizarCatalogoSupabase: (forzarCompleto?: boolean) => Promise<number>;
  subirCatalogoASupabase: (nuevo: CatalogoItem[]) => Promise<void>;
  reiniciarTurno: () => void;
  guardarTurnoDB: (filasPersonalizadas?: FilaTurnoExcel[], forzarReemplazo?: boolean) => Promise<{ requiereConfirmacion?: boolean; existenteInfo?: any } | void>;
}

const AppContext = createContext<AppContextType | null>(null);

function canon(o: any): string {
  if (Array.isArray(o)) return '[' + o.map(canon).join(',') + ']';
  if (o && typeof o === 'object') {
    return (
      '{' +
      Object.keys(o)
        .sort()
        .filter((k) => o[k] !== undefined)
        .map((k) => JSON.stringify(k) + ':' + canon(o[k]))
        .join(',') +
      '}'
    );
  }
  return JSON.stringify(o);
}

export const AppProvider: React.FC<{ children: React.ReactNode }> = ({ children }) => {
  const [activeTab, setActiveTab] = useState<TabType>('inventario');
  const [subTabInventario, setSubTabInventario] = useState<'agregar' | 'consultar'>('agregar');
  const [subTabHistorial, setSubTabHistorial] = useState<'turnos' | 'buscar_op' | 'buscar_maquina'>('turnos');
  const [opPreseleccionadaHistorial, setOpPreseleccionadaHistorial] = useState('');

  const irAHistorialOp = useCallback((op: string) => {
    const limpia = (op || '').trim();
    if (!limpia) return;
    setOpPreseleccionadaHistorial(limpia);
    setSubTabHistorial('buscar_op');
    setActiveTab('historialdb');
  }, []);

  const [catalogo, setCatalogoState] = useState<CatalogoItem[]>([]);
  const catalogoRef = React.useRef<CatalogoItem[]>([]);
  const [lista, setListaState] = useState<ListaItem[]>([]);
  const [maquinas, setMaquinasState] = useState<Maquina[]>([]);
  const [turno, setTurnoState] = useState<TurnoMaquina[]>([]);
  const [historial, setHistorialState] = useState<HistorialTurnoLocal[]>([]);
  const [plantilla, setPlantillaState] = useState<PlantillaItem[]>([]);
  const [metaTurno, setMetaTurnoState] = useState<MetaTurno>({ tipo: 'dia', fecha: getTodayDateString() });
  const [session, setSessionState] = useState<SupabaseSession | null>(null);
  const [toasts, setToasts] = useState<ToastMessage[]>([]);
  const lastToastRef = React.useRef<{ text: string; time: number }>({ text: '', time: 0 });

  const showToast = useCallback((type: 'ok' | 'error', text: string) => {
    const now = Date.now();
    if (lastToastRef.current.text === text && now - lastToastRef.current.time < 800) {
      return;
    }
    lastToastRef.current = { text, time: now };
    const id = now + '-' + Math.random().toString(36).slice(2, 6);
    setToasts((prev) => [...prev, { id, type, text }]);
    setTimeout(() => {
      setToasts((prev) => prev.filter((t) => t.id !== id));
    }, 2800);
  }, []);

  const removeToast = useCallback((id: string) => {
    setToasts((prev) => prev.filter((t) => t.id !== id));
  }, []);

  // Initialize
  useEffect(() => {
    const initial = loadInitialData();
    catalogoRef.current = initial.catalogo;
    setCatalogoState(initial.catalogo);
    setListaState(initial.lista);
    setMaquinasState(initial.maquinas);
    setTurnoState(initial.turno);
    setHistorialState(initial.historial);
    setPlantillaState(initial.plantilla);
    setMetaTurnoState(initial.metaTurno);
    setSessionState(getStoredSession());

    // Request persistent storage
    try {
      if (navigator.storage && navigator.storage.persist) {
        navigator.storage.persist();
      }
    } catch {}

    // Background sync of machines from Sheets to load latest CANTIDAD (meta) and codes
    const sheetsUrl =
      (typeof localStorage !== 'undefined' && localStorage.getItem(STORAGE_KEYS.URL_SHEETS_MAQUINAS)) ||
      'https://docs.google.com/spreadsheets/d/e/2PACX-1vTVxCxG3XBMgSSedTqw7xWb7s7qxbYB3ZavS8MP9bx2lrwkzlK8oNQRSoFLw_sjjY68b1V0vNUaCb7B/pub?gid=770560989&single=true&output=csv';

    if (sheetsUrl) {
      fetch(sheetsUrl, { cache: 'no-store' })
        .then((resp) => {
          if (!resp.ok) throw new Error('HTTP ' + resp.status);
          return resp.text();
        })
        .then(async (csvTexto) => {
          const XLSX = await import('xlsx');
          const wb = XLSX.read(csvTexto, { type: 'string' });
          setMaquinasState((prev) => {
            const res = parsearCodigosMaquinas(wb, prev);
            saveStorageItem(STORAGE_KEYS.MAQUINAS, res.maquinas);
            if (res.maquinas.length) saveStorageItem(STORAGE_KEYS.MAQUINAS_BAK, res.maquinas);
            return res.maquinas;
          });
        })
        .catch(() => {});
    }
  }, []);

  // Save wrappers
  const setCatalogo: React.Dispatch<React.SetStateAction<CatalogoItem[]>> = useCallback((valOrFn) => {
    setCatalogoState((prev) => {
      const next = typeof valOrFn === 'function' ? valOrFn(prev) : valOrFn;
      catalogoRef.current = next;
      saveStorageItem(STORAGE_KEYS.CATALOGO, next);
      return next;
    });
  }, []);

  const setLista: React.Dispatch<React.SetStateAction<ListaItem[]>> = useCallback((valOrFn) => {
    setListaState((prev) => {
      const next = typeof valOrFn === 'function' ? valOrFn(prev) : valOrFn;
      saveStorageItem(STORAGE_KEYS.LISTA, next);
      return next;
    });
  }, []);

  const setMaquinas: React.Dispatch<React.SetStateAction<Maquina[]>> = useCallback((valOrFn) => {
    setMaquinasState((prev) => {
      const next = typeof valOrFn === 'function' ? valOrFn(prev) : valOrFn;
      saveStorageItem(STORAGE_KEYS.MAQUINAS, next);
      if (next.length) saveStorageItem(STORAGE_KEYS.MAQUINAS_BAK, next);
      return next;
    });
  }, []);

  const setTurno: React.Dispatch<React.SetStateAction<TurnoMaquina[]>> = useCallback((valOrFn) => {
    setTurnoState((prev) => {
      const next = typeof valOrFn === 'function' ? valOrFn(prev) : valOrFn;
      saveStorageItem(STORAGE_KEYS.TURNO, next);
      return next;
    });
  }, []);

  const setHistorial: React.Dispatch<React.SetStateAction<HistorialTurnoLocal[]>> = useCallback((valOrFn) => {
    setHistorialState((prev) => {
      const next = typeof valOrFn === 'function' ? valOrFn(prev) : valOrFn;
      saveStorageItem(STORAGE_KEYS.HISTORIAL, next);
      return next;
    });
  }, []);

  const setPlantilla: React.Dispatch<React.SetStateAction<PlantillaItem[]>> = useCallback((valOrFn) => {
    setPlantillaState((prev) => {
      const next = typeof valOrFn === 'function' ? valOrFn(prev) : valOrFn;
      saveStorageItem(STORAGE_KEYS.PLANTILLA, next);
      return next;
    });
  }, []);

  const setMetaTurno: React.Dispatch<React.SetStateAction<MetaTurno>> = useCallback((valOrFn) => {
    setMetaTurnoState((prev) => {
      const next = typeof valOrFn === 'function' ? valOrFn(prev) : valOrFn;
      saveStorageItem(STORAGE_KEYS.META_TURNO, next);
      return next;
    });
  }, []);

  const setSession = useCallback((s: SupabaseSession | null) => {
    setSessionState(s);
    saveSession(s);
  }, []);

  // Supabase Sync Catalogo
  const sincronizarCatalogoSupabase = useCallback(async (forzarCompleto = false): Promise<number> => {
    const cfg = getSupabaseConfig(false);
    if (!cfg) return 0;
    let cursor = localStorage.getItem(STORAGE_KEYS.CAT_CURSOR) || '';
    if (forzarCompleto || !catalogoRef.current.length) cursor = '';
    const filtro = cursor ? '&actualizado_en=gt.' + encodeURIComponent(cursor) : '';
    const PAG = 1000;
    let pagina = 0;
    const recibidas: CatalogoItem[] = [];
    let maxTs = cursor;
    let cambiadas = 0;

    async function pedir(): Promise<void> {
      const rows: any[] = await sbFetch(
        cfg!,
        `catalogo_op?select=datos,actualizado_en&order=actualizado_en.asc,op.asc&limit=${PAG}&offset=${pagina * PAG}${filtro}`,
        undefined,
        session
      );
      if (rows && rows.length) {
        rows.forEach((r) => {
          const itemNorm = normalizarCatalogoItem(r.datos);
          if (itemNorm) recibidas.push(itemNorm);
          if (r.actualizado_en && r.actualizado_en > maxTs) maxTs = r.actualizado_en;
        });
        if (rows.length === PAG) {
          pagina++;
          return pedir();
        }
      }
    }

    await pedir();
    if (!recibidas.length) {
      if (!cursor && catalogoRef.current.length > 0) {
        catalogoRef.current = [];
        try {
          localStorage.removeItem(STORAGE_KEYS.CAT_CURSOR);
        } catch {}
        saveStorageItem(STORAGE_KEYS.CATALOGO, []);
        setCatalogoState([]);
        return 1;
      }
      return 0;
    }

    const currentCatalogo = catalogoRef.current;
    let nuevoCatalogo = currentCatalogo
      .map((c) => normalizarCatalogoItem(c) || c)
      .filter(Boolean);
    if (!cursor) {
      nuevoCatalogo = recibidas;
      cambiadas = recibidas.length;
    } else {
      const indice: Record<string, number> = {};
      nuevoCatalogo.forEach((c, k) => {
        indice[c.op] = k;
      });
      recibidas.forEach((it) => {
        if (indice[it.op] !== undefined) {
          if (canon(nuevoCatalogo[indice[it.op]]) !== canon(it)) {
            nuevoCatalogo[indice[it.op]] = it;
            cambiadas++;
          }
        } else {
          indice[it.op] = nuevoCatalogo.length;
          nuevoCatalogo.push(it);
          cambiadas++;
        }
      });
    }
    nuevoCatalogo.sort((a, b) => String(b.op || '').localeCompare(String(a.op || ''), 'es', { numeric: true }));
    catalogoRef.current = nuevoCatalogo;
    try {
      localStorage.setItem(STORAGE_KEYS.CAT_CURSOR, maxTs);
    } catch {}
    saveStorageItem(STORAGE_KEYS.CATALOGO, nuevoCatalogo);
    setCatalogoState(nuevoCatalogo);

    return cambiadas;
  }, [session]);

  // Upload catalog to Supabase
  const subirCatalogoASupabase = useCallback(
    async (nuevo: CatalogoItem[]) => {
      if (!session) {
        showToast('error', 'Inicia sesión en la pestaña Historial para cargar el catálogo para todos');
        return;
      }
      const cfg = getSupabaseConfig(false);
      if (!cfg) return;

      // Normalizar y deduplicar por OP para evitar conflictos en batch upsert
      const nuevoMap = new Map<string, CatalogoItem>();
      nuevo.forEach((raw) => {
        const norm = normalizarCatalogoItem(raw);
        if (!norm) return;
        const existente = nuevoMap.get(norm.op);
        if (!existente || (norm.modelos?.length || 0) >= (existente.modelos?.length || 0)) {
          nuevoMap.set(norm.op, norm);
        }
      });
      const nuevoNorm = Array.from(nuevoMap.values());

      // Sincronizar catálogo completo desde la nube ANTES de comparar cambios
      await sincronizarCatalogoSupabase(true);
      const cursor = localStorage.getItem(STORAGE_KEYS.CAT_CURSOR);
      const base = cursor ? catalogoRef.current : [];
      const conocidas: Record<string, string> = {};
      base.forEach((c) => {
        const normBase = normalizarCatalogoItem(c) || c;
        conocidas[normBase.op] = canon(normBase);
      });

      const cambios: { op: string; datos: CatalogoItem }[] = [];
      let nuevas = 0;
      let modificadas = 0;
      let iguales = 0;

      nuevoNorm.forEach((it) => {
        const previo = conocidas[it.op];
        if (previo === undefined) {
          nuevas++;
          cambios.push({ op: it.op, datos: it });
        } else if (previo !== canon(it)) {
          modificadas++;
          cambios.push({ op: it.op, datos: it });
        } else {
          iguales++;
        }
      });

      if (!cambios.length) {
        showToast('ok', `Sin cambios: las ${iguales} OP ya están al día en el catálogo`);
        return;
      }

      const confirmed = window.confirm(
        `Catálogo del Excel: ${nuevoNorm.length} OP\n\n• Nuevas: ${nuevas}\n• Modificadas: ${modificadas}\n• Sin cambios: ${iguales}\n\nSe subirán ${cambios.length} OP para todos (no se borra ninguna).\n¿Confirmas?`
      );
      if (!confirmed) return;

      const LOTE = 500;
      let k = 0;
      async function subirLote(): Promise<void> {
        if (k >= cambios.length) return;
        const lote = cambios.slice(k, k + LOTE);
        k += LOTE;
        await sbFetch(
          cfg!,
          'catalogo_op?on_conflict=op',
          { method: 'POST', json: lote, prefer: 'resolution=merge-duplicates,return=minimal' },
          session
        );
        return subirLote();
      }

      await subirLote();
      await sincronizarCatalogoSupabase(true);
      showToast('ok', `Catálogo actualizado para todos: ${nuevas} nuevas, ${modificadas} modificadas`);
    },
    [session, sincronizarCatalogoSupabase, showToast]
  );

  // Auto sync on open/mount, focus/visibility, reconnect, and every 2 hours
  useEffect(() => {
    let lastCheck = 0;
    let bootDone = false;
    const DOS_HORAS_MS = 2 * 60 * 60 * 1000;

    const intentarSync = (notificarSiHayCambios = false) => {
      if (!navigator.onLine) return;
      const now = Date.now();
      if (now - lastCheck < 60_000) return;
      lastCheck = now;
      sincronizarCatalogoSupabase()
        .then((n) => {
          if (notificarSiHayCambios && bootDone && n > 0) {
            showToast('ok', `Catálogo actualizado (${n} OP nuevas o modificadas)`);
          }
          bootDone = true;
        })
        .catch(() => {
          bootDone = true;
        });
    };

    const timer = setTimeout(() => {
      intentarSync(true);
    }, 350);

    const interval = setInterval(() => {
      if (document.visibilityState === 'visible') {
        intentarSync(true);
      }
    }, DOS_HORAS_MS);

    const onFocusOrOnline = () => {
      intentarSync(true);
    };

    const onVisible = () => {
      if (document.visibilityState === 'visible') {
        intentarSync(true);
      }
    };

    window.addEventListener('online', onFocusOrOnline);
    window.addEventListener('focus', onFocusOrOnline);
    document.addEventListener('visibilitychange', onVisible);

    return () => {
      clearTimeout(timer);
      clearInterval(interval);
      window.removeEventListener('online', onFocusOrOnline);
      window.removeEventListener('focus', onFocusOrOnline);
      document.removeEventListener('visibilitychange', onVisible);
    };
  }, [sincronizarCatalogoSupabase, showToast]);

  // Restart shift
  const reiniciarTurno = useCallback(() => {
    if (turno.length === 0) return;
    const totalActual = turno.reduce(
      (acc, t) => acc + (t.registros || []).reduce((rAcc, r) => rAcc + (r.cantidad || 0), 0),
      0
    );
    const confirmed = window.confirm(
      `¿Reiniciar el turno?\n\nEsto borra lo registrado en pantalla (${totalActual} u en total).\n\nSe guardará una copia en Historial (dentro de esta pestaña) antes de borrar, pero no se sube a Supabase ni a Sheets automáticamente.\n\n¿Confirmas?`
    );
    if (!confirmed) return;

    const filas = generarFilasTurno(maquinas, turno, catalogo);
    const nuevoHistorial = [
      {
        id: Date.now() + '-' + Math.random().toString(36).slice(2, 7),
        fecha: new Date().toISOString(),
        fechaTurno: metaTurno.fecha,
        tipoTurno: metaTurno.tipo,
        resumen: generarReporteProduccion(maquinas, turno, catalogo),
        filas,
        turno: JSON.parse(JSON.stringify(turno)),
      },
      ...historial,
    ].slice(0, 30);

    setHistorial(nuevoHistorial);
    setTurno([]);
    const hRe = new Date();
    const hoyStr = `${hRe.getFullYear()}-${String(hRe.getMonth() + 1).padStart(2, '0')}-${String(hRe.getDate()).padStart(2, '0')}`;
    setMetaTurno({ fecha: hoyStr, tipo: '' });
    showToast('ok', 'Turno reiniciado. Elige fecha y turno (Día/Noche)');
  }, [turno, maquinas, catalogo, historial, setHistorial, setTurno, setMetaTurno, showToast]);

  // Save active shift to Supabase
  const guardarTurnoDB = useCallback(
    async (filasPersonalizadas?: FilaTurnoExcel[], forzarReemplazo = false): Promise<{ requiereConfirmacion?: boolean; existenteInfo?: any } | void> => {
      if (!session) {
        showToast('error', 'Inicia sesión para subir los datos a la nube');
        return;
      }
      const fecha = metaTurno.fecha || getTodayDateString();
      const tipo = metaTurno.tipo || 'dia';

      const cfg = getSupabaseConfig(false);
      if (!cfg) {
        showToast('error', 'Falta configuración de Supabase');
        return;
      }

      const filas = filasPersonalizadas || generarFilasTurno(maquinas, turno, catalogo);
      if (filas.length === 0) {
        showToast('error', 'No hay máquinas activas para guardar');
        return;
      }

      const totalFilas = (fs: FilaTurnoExcel[]) => fs.reduce((a, f) => a + (f.total || 0), 0);
      const formatearFecha = (d: string) => {
        const p = d.split('-');
        return p.length === 3 ? `${p[2]}/${p[1]}/${p[0]}` : d;
      };
      const etiqueta = `${formatearFecha(fecha)} - ${tipo === 'noche' ? 'Turno Noche' : 'Turno Día'}`;
      const ahora = new Date().toISOString();

      try {
        const ex: any[] = await sbFetch(cfg, `turnos?select=*&fecha=eq.${fecha}&tipo=eq.${tipo}`, undefined, session);
        const existente = ex && ex[0];
        if (existente && !forzarReemplazo) {
          const esAdmin = session.usuario === 'admin';
          const duenio = !!existente.created_by_email && existente.created_by_email === session.email;
          if (!esAdmin && !duenio) {
            showToast('error', 'Ese turno pertenece a otro usuario; solo el admin puede reemplazarlo.');
            return;
          }
          const horas = (Date.now() - new Date(existente.creado_en || existente.updated_at || 0).getTime()) / 3600000;
          if (!esAdmin && (isNaN(horas) || horas > 24)) {
            showToast('error', `Pasaron más de 24 h desde que se guardó ${etiqueta}. Puedes editarlo en Historial.`);
            return;
          }

          // Return notice so UI displays custom modal instead of failing native window.confirm
          return {
            requiereConfirmacion: true,
            existenteInfo: {
              fecha,
              tipo,
              etiqueta,
              totalExistente: totalFilas(existente.filas || []),
              totalNuevo: totalFilas(filas),
              filasCount: filas.length,
            },
          };
        }

        if (existente && forzarReemplazo) {
          await sbFetch(
            cfg,
            `turnos?fecha=eq.${fecha}&tipo=eq.${tipo}`,
            { method: 'PATCH', json: { filas, turno, updated_at: ahora }, prefer: 'return=minimal' },
            session
          );

          const copiaLocal: HistorialTurnoLocal = {
            id: Date.now() + '-' + Math.random().toString(36).slice(2, 7),
            fecha: ahora,
            fechaTurno: metaTurno.fecha,
            tipoTurno: metaTurno.tipo,
            resumen: generarReporteProduccion(maquinas, turno, catalogo),
            filas,
            turno: JSON.parse(JSON.stringify(turno)),
          };
          setHistorial((prev) => [copiaLocal, ...prev].slice(0, 30));

          showToast('ok', `Turno actualizado en BD: ${etiqueta} (${totalFilas(filas)} u)`);
          return;
        }

        // New record insert
        await sbFetch(
          cfg,
          'turnos',
          {
            method: 'POST',
            json: [
              {
                fecha,
                tipo,
                filas,
                turno,
                created_by: session.user_id,
                created_by_email: session.email,
                updated_at: ahora,
              },
            ],
            prefer: 'return=minimal',
          },
          session
        );

        // Also add to local history so it is immediately visible
        const copiaLocal: HistorialTurnoLocal = {
          id: Date.now() + '-' + Math.random().toString(36).slice(2, 7),
          fecha: ahora,
          fechaTurno: metaTurno.fecha,
          tipoTurno: metaTurno.tipo,
          resumen: generarReporteProduccion(maquinas, turno, catalogo),
          filas,
          turno: JSON.parse(JSON.stringify(turno)),
        };
        setHistorial((prev) => [copiaLocal, ...prev].slice(0, 30));

        showToast('ok', `Guardado en base de datos: ${etiqueta} (${totalFilas(filas)} u)`);
      } catch (err: any) {
        console.error('Error al guardar en Supabase:', err);
        if (err.message && (err.message.includes('401') || err.message.includes('Sesión vencida') || err.message.includes('JWT') || err.message.includes('row-level security'))) {
          setSession(null);
          showToast('error', 'Sesión vencida o no autorizada. Por favor inicia sesión nuevamente.');
          return;
        }
        const msg = /HTTP 409|duplicate|23505/.test(err.message)
          ? 'Ese turno ya existe; no se sobrescribió'
          : 'No se pudo guardar: ' + (err.message || '').slice(0, 80);
        showToast('error', msg);
      }
    },
    [session, metaTurno, maquinas, turno, catalogo, setHistorial, showToast, setSession]
  );

  return (
    <AppContext.Provider
      value={{
        activeTab,
        setActiveTab,
        subTabInventario,
        setSubTabInventario,
        subTabHistorial,
        setSubTabHistorial,
        opPreseleccionadaHistorial,
        setOpPreseleccionadaHistorial,
        irAHistorialOp,
        catalogo,
        setCatalogo,
        lista,
        setLista,
        maquinas,
        setMaquinas,
        turno,
        setTurno,
        historial,
        setHistorial,
        plantilla,
        setPlantilla,
        metaTurno,
        setMetaTurno,
        session,
        setSession,
        toasts,
        showToast,
        removeToast,
        sincronizarCatalogoSupabase,
        subirCatalogoASupabase,
        reiniciarTurno,
        guardarTurnoDB,
      }}
    >
      {children}
    </AppContext.Provider>
  );
};

export const useApp = () => {
  const context = useContext(AppContext);
  if (!context) throw new Error('useApp must be used within an AppProvider');
  return context;
};
