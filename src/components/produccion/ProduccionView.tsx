import React, { useState, useMemo, useEffect } from 'react';
import { useApp } from '../../context/AppContext';
import { Odometer } from '../common/Odometer';
import {
  TrendingUp,
  History,
  RotateCcw,
  Save,
  Download,
  Calendar,
  ChevronDown,
  ChevronUp,
  Plus,
  Trash2,
  Copy,
  Printer,
  FileSpreadsheet,
  Sun,
  Moon,
  Share2,
  SlidersHorizontal,
  X,
  RefreshCw,
  LayoutGrid,
  Table2,
  Upload,
} from 'lucide-react';
import {
  buscarEnCatalogo,
  resolverModelo,
  descripcionCorta,
  etiquetaPliego,
  generarFilasTurno,
  exportarTurnoExcel,
  imprimirTurnoFormatoExcel,
  exportarMigracion,
  exportarActivacionExcel,
  imprimirActivacion,
  turnosDeMaquina,
  claveTarjeta,
  nombreTarjeta,
  filasActivacion,
} from '../../services/excel';
import {
  formatearFechaTurno,
  etiquetaTurno,
  generarReporteProduccion,
  generarReporteActivacion,
  copiarAlPortapapeles,
} from '../../services/reports';
import { getSupabaseConfig, sbLogin } from '../../services/supabase';
import { Maquina, TurnoMaquina, RegistroTurno, TurnoDBRow } from '../../types';
import {
  cargarTurnosNubeSnapshot,
  calcularAvanceOpEnTarjeta,
} from '../../services/opHistory';
import { HistorialOpModal } from './HistorialOpModal';
import { HistorialMaquinaModal } from './HistorialMaquinaModal';
import { CargarTareoModal } from './CargarTareoModal';
import {
  prepararCopiaTurnoDesdeHistorial,
  resumenPrevioTurnoHistorial,
  ResumenPrevioHistorial,
} from '../../services/historialRestore';
import { HistorialTurnoLocal } from '../../types';

const MOTIVOS_PARADA = ['Mantenimiento', 'Falta de personal', 'Desglose', 'Calibración'];

export const ProduccionView: React.FC = () => {
  const {
    maquinas,
    setMaquinas,
    turno,
    setTurno,
    catalogo,
    metaTurno,
    setMetaTurno,
    plantilla,
    setPlantilla,
    historial,
    setHistorial,
    session,
    setSession,
    showToast,
    reiniciarTurno,
    guardarTurnoDB,
    sincronizarCatalogoSupabase,
  } = useApp();

  const [sincronizandoCat, setSincronizandoCat] = useState(false);

  const [expandidos, setExpandidos] = useState<Record<string, boolean>>({});
  const [panelLoginOpen, setPanelLoginOpen] = useState(false);
  const [panelHistorialOpen, setPanelHistorialOpen] = useState(false);
  const [panelRespaldoOpen, setPanelRespaldoOpen] = useState(false);
  const [panelRestaurarOpen, setPanelRestaurarOpen] = useState(false);
  const [textoRespaldo, setTextoRespaldo] = useState('');
  const [textoRestaurar, setTextoRestaurar] = useState('');
  const [reportesAbiertosMobile, setReportesAbiertosMobile] = useState(false);
  const [opHistorialAbierta, setOpHistorialAbierta] = useState<{ op: string; modeloIdx?: number } | null>(null);
  const [maquinaHistorialAbierta, setMaquinaHistorialAbierta] = useState<Maquina | null>(null);
  const [modalCargarTareoOpen, setModalCargarTareoOpen] = useState(false);
  const [modalCopiarLocalProd, setModalCopiarLocalProd] = useState<{
    item: HistorialTurnoLocal;
    etiqueta: string;
    resumen: ResumenPrevioHistorial;
    soloActivarDelTurno: boolean;
    incluirAvances: boolean;
  } | null>(null);

  // DB save & auth states
  const [guardandoDB, setGuardandoDB] = useState(false);
  const [confirmarReemplazoData, setConfirmarReemplazoData] = useState<{
    fecha: string;
    tipo: string;
    etiqueta: string;
    totalExistente: number;
    totalNuevo: number;
    filasCount: number;
  } | null>(null);

  // Login form
  const [loginEmail, setLoginEmail] = useState('');
  const [loginPass, setLoginPass] = useState('');
  const [loginError, setLoginError] = useState('');

  // Temporary inputs per machine card for adding records
  const [cantInputs, setCantInputs] = useState<Record<string, string>>({});
  const [undInputs, setUndInputs] = useState<Record<string, string>>({});
  const [cajasInputs, setCajasInputs] = useState<Record<string, string>>({});
  const [mermaInputs, setMermaInputs] = useState<Record<string, string>>({});
  const [modoCantidadMap, setModoCantidadMap] = useState<Record<string, 'total' | 'caja'>>({});
  const [opSuggestMap, setOpSuggestMap] = useState<Record<string, string>>({});
  const opSuggestMapRef = React.useRef<Record<string, string>>({});
  const qtyInputRefs = React.useRef<Record<string, HTMLInputElement | null>>({});
  const [showSuggestMap, setShowSuggestMap] = useState<Record<string, boolean>>({});
  const [turnosNubeSnap, setTurnosNubeSnap] = useState<{
    dbRows: TurnoDBRow[];
    nubeDisponible: boolean;
  }>({ dbRows: [], nubeDisponible: false });

  const [vistaModo, setVistaModo] = useState<'tarjetas' | 'compacto'>(() => {
    try {
      const saved = localStorage.getItem('prod_vista_modo');
      return saved === 'compacto' ? 'compacto' : 'tarjetas';
    } catch {
      return 'tarjetas';
    }
  });
  const [filtroArea, setFiltroArea] = useState<'todas' | 'vasos_envases' | 'papel_carton'>('todas');
  const [compactDetallesMap, setCompactDetallesMap] = useState<Record<string, boolean>>({});

  const cambiarVistaModo = (modo: 'tarjetas' | 'compacto') => {
    setVistaModo(modo);
    try {
      localStorage.setItem('prod_vista_modo', modo);
    } catch {}
  };

  const toggleCompactDetalle = (cardKey: string) => {
    setCompactDetallesMap((prev) => ({ ...prev, [cardKey]: !prev[cardKey] }));
  };

  const enfocarInputCantidad = (cardKey: string) => {
    const input = qtyInputRefs.current[cardKey];
    if (input) {
      try {
        input.focus({ preventScroll: true });
      } catch {
        input.focus();
      }
    }
  };

  useEffect(() => {
    let cancelado = false;
    cargarTurnosNubeSnapshot(session).then((snap) => {
      if (!cancelado) setTurnosNubeSnap(snap);
    });
    return () => {
      cancelado = true;
    };
  }, [session?.access_token]);

  const activas = useMemo(() => {
    const getR = (area: string) => (area === 'vasos_envases' ? 0 : area === 'papel_carton' ? 1 : 2);
    return maquinas
      .filter((m) => m.activa)
      .sort((a, b) => {
        const ra = getR(a.area);
        const rb = getR(b.area);
        if (ra !== rb) return ra - rb;
        return a.nombre.localeCompare(b.nombre, 'es', { sensitivity: 'base' });
      });
  }, [maquinas]);

  const activasFiltradas = useMemo(() => {
    if (filtroArea === 'todas') return activas;
    return activas.filter((m) => m.area === filtroArea);
  }, [activas, filtroArea]);

  const totalProducidoGeneral = useMemo(() => {
    return turno.reduce((acc, t) => {
      const sumaReg = (t.registros || []).reduce((rAcc, r) => rAcc + (r.cantidad || 0), 0);
      return acc + sumaReg;
    }, 0);
  }, [turno]);

  // Turno helper for each machine & instance
  const getTurnoMaquina = (maquinaId: string, inst = 1): TurnoMaquina => {
    let t = turno.find((x) => x.maquinaId === maquinaId && (x.instancia || 1) === inst);
    if (!t) {
      t = {
        maquinaId,
        instancia: inst,
        op: '',
        objetivo: null,
        motivoParada: '',
        observaciones: '',
        personal: '',
        modeloIdx: -1,
        pliego: '',
        registros: [],
      };
    }
    return t;
  };

  const updateTurnoMaquina = (maquinaId: string, inst = 1, updates: Partial<TurnoMaquina>) => {
    setTurno((prev) => {
      const idx = prev.findIndex((x) => x.maquinaId === maquinaId && (x.instancia || 1) === inst);
      if (idx === -1) {
        const nuevo: TurnoMaquina = {
          maquinaId,
          instancia: inst,
          op: '',
          objetivo: null,
          motivoParada: '',
          observaciones: '',
          personal: '',
          modeloIdx: -1,
          pliego: '',
          registros: [],
          ...updates,
        };
        return [...prev, nuevo];
      }
      const copia = [...prev];
      copia[idx] = { ...copia[idx], ...updates };
      return copia;
    });
  };

  const updateOpSuggest = (cardKey: string, val: string) => {
    opSuggestMapRef.current[cardKey] = val;
    setOpSuggestMap((prev) => ({ ...prev, [cardKey]: val }));
  };

  const assignOpIfEmpty = (maquinaId: string, inst = 1, op: string) => {
    setTurno((prev) => {
      const idx = prev.findIndex((x) => x.maquinaId === maquinaId && (x.instancia || 1) === inst);
      if (idx === -1) {
        return [
          ...prev,
          {
            maquinaId,
            instancia: inst,
            op,
            objetivo: null,
            motivoParada: '',
            observaciones: '',
            personal: '',
            modeloIdx: -1,
            pliego: '',
            registros: [],
          },
        ];
      }
      if (prev[idx].op) return prev;
      const copia = [...prev];
      copia[idx] = { ...copia[idx], op, modeloIdx: -1 };
      return copia;
    });
  };

  const toggleExpand = (clave: string) => {
    setExpandidos((prev) => (prev[clave] ? {} : { [clave]: true }));
  };

  // Add production record to a machine instance
  const handleRegistrarProduccion = (m: Maquina, inst = 1) => {
    const cardKey = claveTarjeta(m, inst);
    const t = getTurnoMaquina(m.id, inst);
    const esVasos = m.area === 'vasos_envases';
    const modo = modoCantidadMap[cardKey] || 'total';

    // Si el usuario escribió la OP en el buscador pero aún no la fijó, resolverla si coincide
    let currentOp = t.op || '';
    const pendingSuggest = opSuggestMapRef.current[cardKey] ?? opSuggestMap[cardKey] ?? '';
    if (!currentOp && pendingSuggest) {
      const typedDigits = pendingSuggest.replace(/\D/g, '').trim();
      if (typedDigits) {
        const autoMatch = buscarEnCatalogo(catalogo, typedDigits);
        currentOp = autoMatch ? autoMatch.op : typedDigits;
        updateTurnoMaquina(m.id, inst, { op: currentOp, modeloIdx: -1 });
        updateOpSuggest(cardKey, '');
        setShowSuggestMap((prev) => ({ ...prev, [cardKey]: false }));
        if (m.tipoProducto === 'pt' && autoMatch && autoMatch.modelos && autoMatch.modelos.length > 1) {
          showToast('error', 'OP asignada: selecciona primero el modelo específico para PT');
          return;
        }
      }
    }

    let cantidad = 0;
    if (esVasos && modo === 'caja') {
      const u = parseInt(undInputs[cardKey] || '', 10);
      const c = parseInt(cajasInputs[cardKey] || '', 10);
      if (!undInputs[cardKey] || !cajasInputs[cardKey] || isNaN(u) || isNaN(c) || u <= 0 || c <= 0) {
        showToast('error', 'Completa unidades x caja y cantidad de cajas');
        enfocarInputCantidad(cardKey);
        return;
      }
      cantidad = u * c;
    } else {
      cantidad = parseInt(cantInputs[cardKey] || '', 10);
      if (!cantInputs[cardKey] || isNaN(cantidad) || cantidad <= 0) {
        showToast('error', 'Ingresa una cantidad válida');
        enfocarInputCantidad(cardKey);
        return;
      }
    }

    let merma = parseInt(mermaInputs[cardKey] || '0', 10);
    if (isNaN(merma) || merma < 0) merma = 0;

    const match = buscarEnCatalogo(catalogo, currentOp);
    const modeloIdxEfectivo = m.tipoProducto === 'pp' ? -1 : t.modeloIdx;
    const tieneMultiModelos = Boolean(match && match.modelos && match.modelos.length > 1);
    if (m.tipoProducto === 'pt' && tieneMultiModelos && (modeloIdxEfectivo < 0 || !match?.modelos[modeloIdxEfectivo])) {
      showToast('error', 'Selecciona el modelo específico de la OP antes de agregar en PT');
      return;
    }
    const modeloElegido = resolverModelo(match, modeloIdxEfectivo);

    const nuevoRegistro: RegistroTurno = {
      id: Date.now() + '-' + Math.random().toString(36).slice(2, 7),
      op: currentOp,
      descripcion: modeloElegido.descripcion,
      sap: modeloElegido.sap || '',
      pliego: t.pliego || '',
      cantidad,
      merma,
      observacion: t.observaciones || '',
      fecha: new Date().toISOString(),
    };

    updateTurnoMaquina(m.id, inst, {
      registros: [nuevoRegistro, ...(t.registros || [])],
      observaciones: '',
    });

    // Reset inputs and keep keyboard open on quantity field
    setCantInputs((prev) => ({ ...prev, [cardKey]: '' }));
    setUndInputs((prev) => ({ ...prev, [cardKey]: '' }));
    setCajasInputs((prev) => ({ ...prev, [cardKey]: '' }));
    setMermaInputs((prev) => ({ ...prev, [cardKey]: '' }));
    enfocarInputCantidad(cardKey);
    showToast('ok', 'Producción registrada');
  };

  const handleEliminarRegistro = (maquinaId: string, inst = 1, regId: string) => {
    const t = getTurnoMaquina(maquinaId, inst);
    updateTurnoMaquina(maquinaId, inst, {
      registros: (t.registros || []).filter((r) => r.id !== regId),
    });
  };

  const handleActualizarObservaciones = (maquinaId: string, inst = 1, nuevaObs: string) => {
    setTurno((prev) => {
      const idx = prev.findIndex((x) => x.maquinaId === maquinaId && (x.instancia || 1) === inst);
      if (idx === -1) {
        return [
          ...prev,
          {
            maquinaId,
            instancia: inst,
            op: '',
            objetivo: null,
            motivoParada: '',
            observaciones: nuevaObs,
            personal: '',
            modeloIdx: -1,
            pliego: '',
            registros: [],
          },
        ];
      }
      const actual = prev[idx];
      const prevObs = (actual.observaciones || '').trim();
      let registrosActualizados = actual.registros || [];

      if (nuevaObs.trim() === '' && registrosActualizados.some((r) => Boolean(r.observacion?.trim()))) {
        const piezasPrev = prevObs
          ? prevObs
              .split(/\s*\/\s*/)
              .map((s) => s.trim().toLowerCase())
              .filter(Boolean)
          : [];
        registrosActualizados = registrosActualizados.map((r) => {
          const ro = (r.observacion || '').trim();
          if (!ro) return r;
          if (!prevObs || ro.toLowerCase() === prevObs.toLowerCase() || piezasPrev.includes(ro.toLowerCase())) {
            return { ...r, observacion: '' };
          }
          return r;
        });
      }

      const copia = [...prev];
      copia[idx] = {
        ...actual,
        observaciones: nuevaObs,
        registros: registrosActualizados,
      };
      return copia;
    });
  };

  const handleLimpiarTodasObservaciones = (maquinaId: string, inst = 1) => {
    setTurno((prev) => {
      const idx = prev.findIndex((x) => x.maquinaId === maquinaId && (x.instancia || 1) === inst);
      if (idx === -1) return prev;
      const actual = prev[idx];
      const copia = [...prev];
      copia[idx] = {
        ...actual,
        observaciones: '',
        registros: (actual.registros || []).map((r) => (r.observacion ? { ...r, observacion: '' } : r)),
      };
      return copia;
    });
  };

  const handleLimpiarObservacionRegistro = (maquinaId: string, inst = 1, regId: string) => {
    setTurno((prev) => {
      const idx = prev.findIndex((x) => x.maquinaId === maquinaId && (x.instancia || 1) === inst);
      if (idx === -1) return prev;
      const actual = prev[idx];
      const regTarget = (actual.registros || []).find((r) => r.id === regId);
      const obsBorrada = (regTarget?.observacion || '').trim();
      const registrosActualizados = (actual.registros || []).map((r) =>
        r.id === regId ? { ...r, observacion: '' } : r
      );

      let obsCardSiguiente = actual.observaciones || '';
      if (obsBorrada && obsCardSiguiente.trim()) {
        const sigueEnOtroReg = registrosActualizados.some(
          (r) => (r.observacion || '').trim().toLowerCase() === obsBorrada.toLowerCase()
        );
        if (!sigueEnOtroReg) {
          const piezas = obsCardSiguiente
            .split(/\s*\/\s*/)
            .map((s) => s.trim())
            .filter((s) => s && s.toLowerCase() !== obsBorrada.toLowerCase());
          obsCardSiguiente = piezas.join(' / ');
        }
      }

      const copia = [...prev];
      copia[idx] = {
        ...actual,
        observaciones: obsCardSiguiente,
        registros: registrosActualizados,
      };
      return copia;
    });
  };

  const handleAgregarInstancia = (m: Maquina) => {
    const instancias = turnosDeMaquina(m, turno);
    const sig = instancias.reduce((mx, x) => Math.max(mx, x.instancia || 1), 0) + 1;
    const nuevaClave = claveTarjeta(m, sig);
    setTurno((prev) => [
      ...prev,
      {
        maquinaId: m.id,
        instancia: sig,
        op: '',
        objetivo: null,
        motivoParada: '',
        observaciones: '',
        personal: '',
        modeloIdx: -1,
        pliego: '',
        registros: [],
      },
    ]);
    setExpandidos({ [nuevaClave]: true });
    showToast('ok', `Nueva tarjeta ${m.nombre}(${sig}) agregada`);
  };

  const handleEliminarInstancia = (m: Maquina, inst: number) => {
    const t = getTurnoMaquina(m.id, inst);
    const n = (t.registros || []).length;
    if (n > 0) {
      try {
        if (typeof window !== 'undefined' && typeof window.confirm === 'function') {
          const ok = window.confirm(
            `¿Quitar la tarjeta ${nombreTarjeta(m, inst)}?\n\nTiene ${n} registro(s) de producción que se ELIMINARÁN.`
          );
          if (!ok) return;
        }
      } catch {
        // Ignored in sandboxed environments
      }
    }
    setTurno((prev) => {
      let filtered = prev.filter((x) => !(x.maquinaId === m.id && (x.instancia || 1) === inst));
      filtered = filtered.map((x) => {
        if (x.maquinaId === m.id && (x.instancia || 1) > inst) {
          return { ...x, instancia: (x.instancia || 1) - 1 };
        }
        return x;
      });
      return filtered;
    });
    showToast('ok', `Tarjeta ${nombreTarjeta(m, inst)} eliminada`);
  };

  // Export Turno Excel
  const handleExportarExcelTurno = () => {
    const filas = generarFilasTurno(maquinas, turno, catalogo);
    if (filas.length === 0) {
      showToast('error', 'No hay máquinas activas para exportar');
      return;
    }
    const fechaTxt = formatearFechaTurno(metaTurno.fecha);
    const tipoTxt = metaTurno.tipo ? `TURNO ${etiquetaTurno(metaTurno.tipo).toUpperCase()} ` : '';
    const titulo = `PRODUCCION ${tipoTxt}${fechaTxt}`.trim();
    const nombreBase = `turno_${metaTurno.fecha || 'sin-fecha'}_${metaTurno.tipo || 'sin-turno'}`;
    exportarTurnoExcel(filas, titulo, nombreBase, metaTurno.fecha, metaTurno.tipo);
    showToast('ok', 'Excel exportado');
  };

  // Printable PDF report matching Historial's Imprimir button
  const handleImprimirTurno = () => {
    const filas = generarFilasTurno(maquinas, turno, catalogo);
    if (filas.length === 0) {
      showToast('error', 'No hay máquinas activas para imprimir');
      return;
    }
    const fechaTxt = formatearFechaTurno(metaTurno.fecha);
    const tipoLabel = metaTurno.tipo === 'noche' ? 'NOCHE' : 'DÍA';
    const titulo = `PRODUCCIÓN TURNO ${tipoLabel} ${fechaTxt}`;
    const subtitulo = `${fechaTxt} · Turno ${metaTurno.tipo === 'noche' ? 'Noche' : 'Día'}${
      session?.usuario ? ` · ${session.usuario}` : ''
    }`;
    const nombreBase = `turno_${metaTurno.fecha || 'sin-fecha'}_${metaTurno.tipo || 'dia'}`;
    const archivo = imprimirTurnoFormatoExcel(filas, titulo, subtitulo, maquinas, nombreBase);
    showToast('ok', `PDF generado: ${archivo}`);
  };

  // Export Migracion
  const handleExportarMigracion = () => {
    try {
      const filas = generarFilasTurno(maquinas, turno, catalogo);
      exportarMigracion(filas, metaTurno.fecha, metaTurno.tipo, maquinas, catalogo);
      showToast('ok', 'Excel de migración exportado');
    } catch (err: any) {
      showToast('error', err.message || 'Error al exportar migración');
    }
  };

  // Activación Excel & PDF
  const handleActivacionExcel = () => {
    const filas = filasActivacion(maquinas, turno, catalogo);
    if (filas.length === 0) {
      showToast('error', 'No hay máquinas activas');
      return;
    }
    const titulo = `ACTIVACION DE MAQUINAS ${formatearFechaTurno(metaTurno.fecha)} - ${etiquetaTurno(
      metaTurno.tipo
    ).toUpperCase()}`;
    const nombre = `activacion_${metaTurno.fecha || 'sin-fecha'}_${metaTurno.tipo || 'sin-turno'}`;
    exportarActivacionExcel(filas, titulo, nombre);
    showToast('ok', 'Activación exportada a Excel');
  };

  const handleActivacionPdf = () => {
    const filas = filasActivacion(maquinas, turno, catalogo);
    if (filas.length === 0) {
      showToast('error', 'No hay máquinas activas');
      return;
    }
    const fecha = formatearFechaTurno(metaTurno.fecha);
    const tipo = metaTurno.tipo ? etiquetaTurno(metaTurno.tipo) : '';
    const nombre = `activacion_${metaTurno.fecha || 'sin-fecha'}_${metaTurno.tipo || 'sin-turno'}`;
    imprimirActivacion(filas, fecha, tipo, nombre);
    showToast('ok', `PDF de activación descargado: ${nombre}.pdf`);
  };

  const handleCopiarReporteWsp = async () => {
    if (maquinas.length === 0) {
      showToast('error', 'No hay máquinas registradas');
      return;
    }
    const txt = generarReporteProduccion(maquinas, turno, catalogo);
    const ok = await copiarAlPortapapeles(txt);
    showToast(ok ? 'ok' : 'error', ok ? 'Reporte copiado' : 'No se pudo copiar');
  };

  const handleEnviarActivacionWsp = () => {
    if (maquinas.length === 0) {
      showToast('error', 'No hay máquinas registradas');
      return;
    }
    const texto = generarReporteActivacion(maquinas, turno, catalogo, metaTurno.fecha, metaTurno.tipo);
    const url = 'https://wa.me/?text=' + encodeURIComponent(texto);
    window.open(url, '_blank', 'noopener');
  };

  // Guardar en Base de Datos Supabase
  const handleGuardarDBClick = async (forzar = false) => {
    if (!session) {
      setPanelLoginOpen(true);
      showToast('error', 'Inicia sesión para subir los datos a la nube');
      return;
    }
    setGuardandoDB(true);
    try {
      const res = await guardarTurnoDB(undefined, forzar);
      if (res && res.requiereConfirmacion && res.existenteInfo) {
        setConfirmarReemplazoData(res.existenteInfo);
      } else {
        setConfirmarReemplazoData(null);
      }
    } catch (err: any) {
      console.error('Error al ejecutar guardarTurnoDB:', err);
    } finally {
      setGuardandoDB(false);
    }
  };

  // Login handler
  const handleConfirmLogin = async () => {
    const cfg = getSupabaseConfig(false);
    if (!cfg) return;
    setLoginError('');
    if (!loginEmail || !loginPass) {
      setLoginError('Ingresa usuario o correo y contraseña');
      return;
    }
    try {
      const s = await sbLogin(cfg, loginEmail, loginPass);
      showToast('ok', 'Sesión iniciada');
      setSession(s);
      setPanelLoginOpen(false);
      setLoginPass('');
    } catch (err: any) {
      setLoginError(err.message || 'Error de autenticación');
    }
  };

  // Turno backup / restore
  const handleAbrirRespaldoProd = () => {
    if (turno.length === 0) {
      showToast('error', 'No hay datos de turno que respaldar');
      return;
    }
    setPanelRestaurarOpen(false);
    setTextoRespaldo(JSON.stringify(turno));
    setPanelRespaldoOpen(true);
  };

  const handleConfirmarRestaurarProd = () => {
    const texto = textoRestaurar.trim();
    if (!texto) {
      showToast('error', 'Pega el texto de respaldo primero');
      return;
    }
    try {
      const datos = JSON.parse(texto);
      if (!Array.isArray(datos)) {
        showToast('error', 'El formato no corresponde a datos de turno');
        return;
      }
      if (turno.length > 0 && !window.confirm('Esto reemplazará el turno actual registrado. ¿Continuar?')) return;
      setTurno(datos);
      setPanelRestaurarOpen(false);
      showToast('ok', 'Turno restaurado');
    } catch {
      showToast('error', 'Ese texto no es válido');
    }
  };

  return (
    <div className="space-y-3 sm:space-y-4">
      {/* Sleek, Space-Efficient Top Controls Strip */}
      <div className="bg-[#1A202C] border border-[#2D3748] rounded-xl p-2.5 sm:p-3.5 shadow-sm space-y-2.5">
        {/* Row 1: Turno switch, Date picker, and session actions */}
        <div className="flex flex-wrap items-center justify-between gap-2">
          {/* Turno Día / Noche switch */}
          <div className="flex items-center gap-2">
            <div className="inline-flex p-0.5 bg-[#232A38] rounded-lg border border-[#4A5568]">
              <button
                type="button"
                onClick={() => setMetaTurno((prev) => ({ ...prev, tipo: 'dia' }))}
                className={`flex items-center gap-1.5 py-1 px-2.5 rounded-md text-xs font-bold font-['Oswald',sans-serif] uppercase tracking-wide cursor-pointer transition-all ${
                  metaTurno.tipo === 'dia'
                    ? 'bg-[#F2A93B] text-[#12161F] shadow-sm'
                    : 'text-[#CBD5E0] hover:text-white'
                }`}
              >
                <Sun size={13} />
                <span>Día</span>
              </button>
              <button
                type="button"
                onClick={() => setMetaTurno((prev) => ({ ...prev, tipo: 'noche' }))}
                className={`flex items-center gap-1.5 py-1 px-2.5 rounded-md text-xs font-bold font-['Oswald',sans-serif] uppercase tracking-wide cursor-pointer transition-all ${
                  metaTurno.tipo === 'noche'
                    ? 'bg-[#63B3ED] text-[#12161F] shadow-sm'
                    : 'text-[#CBD5E0] hover:text-white'
                }`}
              >
                <Moon size={13} />
                <span>Noche</span>
              </button>
            </div>

            <input
              type="date"
              value={metaTurno.fecha}
              onChange={(e) => setMetaTurno((prev) => ({ ...prev, fecha: e.target.value }))}
              className="py-1 px-2 rounded-lg border border-[#4A5568] text-xs font-semibold font-['IBM_Plex_Mono',monospace] bg-[#232A38] text-white outline-none"
            />
          </div>

          {/* Quick utility links */}
          <div className="flex items-center gap-2">
            <button
              type="button"
              disabled={sincronizandoCat}
              onClick={async () => {
                setSincronizandoCat(true);
                try {
                  const n = await sincronizarCatalogoSupabase(true);
                  showToast('ok', n ? `Catálogo actualizado (${n} OP)` : 'Catálogo al día');
                } catch {
                  showToast('error', 'No se pudo actualizar el catálogo');
                } finally {
                  setSincronizandoCat(false);
                }
              }}
              className="text-xs text-[#CBD5E0] hover:text-white py-1 px-2 rounded-lg bg-[#232A38] border border-[#4A5568] cursor-pointer flex items-center gap-1 disabled:opacity-60"
              title="Actualizar catálogo de OP y modelos desde la nube"
            >
              <RefreshCw size={12} className={sincronizandoCat ? 'animate-spin' : ''} />
              <span className="hidden sm:inline">Catálogo</span>
            </button>
            <button
              type="button"
              onClick={() => setPanelHistorialOpen((prev) => !prev)}
              className="text-xs text-[#CBD5E0] hover:text-white py-1 px-2 rounded-lg bg-[#232A38] border border-[#4A5568] cursor-pointer flex items-center gap-1"
            >
              <History size={12} />
              <span className="hidden sm:inline">Guardados</span>
            </button>
            <button
              type="button"
              onClick={() => {
                if (session) {
                  if (window.confirm(`¿Cerrar sesión de ${session.usuario}?`)) setSession(null);
                } else {
                  setPanelLoginOpen(true);
                }
              }}
              className={`text-xs font-semibold py-1 px-2 rounded-lg cursor-pointer border ${
                session
                  ? 'bg-[#1F7A45]/20 text-[#38A169] border-[#38A169]/40'
                  : 'bg-[#232A38] text-[#F6AD55] border-[#F2A93B]/40'
              }`}
            >
              {session ? session.usuario : 'Login'}
            </button>
            <button
              type="button"
              onClick={reiniciarTurno}
              className="text-xs text-[#E53E3E] hover:bg-[#E53E3E]/20 py-1 px-2 rounded-lg border border-[#E53E3E]/30 cursor-pointer flex items-center gap-1"
              title="Reiniciar turno"
            >
              <RotateCcw size={12} />
              <span className="hidden sm:inline">Reiniciar</span>
            </button>
          </div>
        </div>

        {/* Row 2: Compact operational action bar */}
        <div className="pt-2 border-t border-[#2D3748] flex items-center gap-1.5 overflow-x-auto pb-0.5 no-scrollbar">
          <button
            type="button"
            disabled={guardandoDB}
            onClick={() => handleGuardarDBClick(false)}
            className={`flex items-center gap-1.5 bg-[#F2A93B] text-[#12161F] py-1.5 px-3 rounded-lg text-xs font-bold uppercase font-['Oswald',sans-serif] tracking-wider whitespace-nowrap hover:brightness-105 active:scale-95 transition-all shadow-sm shrink-0 ${
              guardandoDB ? 'opacity-75 cursor-wait' : 'cursor-pointer'
            }`}
          >
            <Save size={13} className={guardandoDB ? 'animate-bounce' : ''} />
            <span>{guardandoDB ? 'Guardando...' : 'Guardar DB'}</span>
          </button>
          <button
            type="button"
            onClick={handleExportarExcelTurno}
            className="flex items-center gap-1 bg-[#232A38] border border-[#4A5568] text-[#CBD5E0] hover:text-white py-1.5 px-2.5 rounded-lg text-xs font-semibold whitespace-nowrap shrink-0 hover:border-[#F2A93B]/60 transition-colors cursor-pointer"
          >
            <Download size={12} />
            <span>Excel</span>
          </button>
          <button
            type="button"
            onClick={handleImprimirTurno}
            className="flex items-center gap-1 bg-[#232A38] border border-[#93C5FD]/40 text-[#93C5FD] hover:bg-[#232A38]/60 hover:text-white py-1.5 px-2.5 rounded-lg text-xs font-semibold whitespace-nowrap shrink-0 transition-colors cursor-pointer"
            title="Generar PDF imprimible en formato Excel del turno actual"
          >
            <Printer size={12} />
            <span>Imprimir</span>
          </button>
          <button
            type="button"
            onClick={handleExportarMigracion}
            className="flex items-center gap-1 bg-[#232A38] border border-[#F2A93B]/40 text-[#F6AD55] hover:bg-[#3A2E1B] py-1.5 px-2.5 rounded-lg text-xs font-semibold whitespace-nowrap shrink-0 transition-colors cursor-pointer"
          >
            <Download size={12} />
            <span>Migración</span>
          </button>
          <button
            type="button"
            onClick={() => setModalCargarTareoOpen(true)}
            className="flex items-center gap-1.5 bg-[#2B6CB0]/25 border border-[#63B3ED]/50 text-[#93C5FD] hover:bg-[#2B6CB0]/45 hover:text-white py-1.5 px-2.5 rounded-lg text-xs font-bold whitespace-nowrap shrink-0 transition-colors cursor-pointer"
            title="Cargar máquinas activas, OP en producción, cantidades realizadas y merma desde Monitor de Tareo"
          >
            <Upload size={12} />
            <span>Cargar Tareo</span>
          </button>
          <button
            type="button"
            onClick={handleAbrirRespaldoProd}
            className="flex items-center gap-1 text-[#A0AEC0] hover:text-white py-1.5 px-2 text-xs whitespace-nowrap shrink-0 ml-auto cursor-pointer"
            title="Respaldar datos del turno"
          >
            <Copy size={12} />
            <span>Respaldar</span>
          </button>
        </div>
      </div>

      {/* Supabase Login Modal */}
      {panelLoginOpen && (
        <div className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-black/70 backdrop-blur-xs">
          <div className="bg-[#1A202C] border border-[#2D3748] rounded-2xl p-5 max-w-sm w-full shadow-2xl space-y-4 animate-in fade-in zoom-in-95 duration-150">
            <div className="flex items-center justify-between border-b border-[#2D3748] pb-2.5">
              <div className="flex items-center gap-2">
                <span className="w-2.5 h-2.5 rounded-full bg-[#F2A93B]" />
                <h3 className="text-sm font-bold m-0 text-white uppercase font-['Oswald',sans-serif] tracking-wider">
                  Iniciar Sesión en Supabase
                </h3>
              </div>
              <button
                type="button"
                onClick={() => setPanelLoginOpen(false)}
                className="text-[#A0AEC0] hover:text-white p-1 rounded-lg cursor-pointer"
              >
                <X size={16} />
              </button>
            </div>

            <div className="space-y-2.5">
              <div>
                <label className="block text-[11px] font-semibold text-[#CBD5E0] mb-1 uppercase tracking-wide">
                  Usuario o Correo
                </label>
                <input
                  type="text"
                  value={loginEmail}
                  onChange={(e) => setLoginEmail(e.target.value)}
                  placeholder="ej: supervisor1 o usuario@correo.com"
                  className="w-full py-2.5 px-3 rounded-xl border border-[#4A5568] text-xs bg-[#232A38] text-white outline-none focus:border-[#F2A93B]"
                />
              </div>
              <div>
                <label className="block text-[11px] font-semibold text-[#CBD5E0] mb-1 uppercase tracking-wide">
                  Contraseña
                </label>
                <input
                  type="password"
                  value={loginPass}
                  onChange={(e) => setLoginPass(e.target.value)}
                  placeholder="Tu contraseña"
                  className="w-full py-2.5 px-3 rounded-xl border border-[#4A5568] text-xs bg-[#232A38] text-white outline-none focus:border-[#F2A93B]"
                />
              </div>
            </div>

            {loginError && (
              <p className="text-[#E53E3E] text-xs m-0 bg-[#E53E3E]/10 p-2.5 rounded-lg border border-[#E53E3E]/30 leading-snug">
                {loginError}
              </p>
            )}

            <p className="text-[11px] text-[#A0AEC0] m-0 leading-normal">
              Para registrar una nueva cuenta o solicitar acceso, contacta al Administrador de Planta.
            </p>

            <div className="flex gap-2 pt-1">
              <button
                type="button"
                onClick={handleConfirmLogin}
                className="flex-1 bg-[#F2A93B] text-[#12161F] py-2.5 px-3 rounded-xl text-xs font-bold uppercase font-['Oswald',sans-serif] tracking-wider cursor-pointer hover:brightness-105 active:scale-95 transition-all shadow-sm"
              >
                Iniciar Sesión
              </button>
              <button
                type="button"
                onClick={() => setPanelLoginOpen(false)}
                className="border border-[#4A5568] text-[#CBD5E0] hover:text-white py-2.5 px-4 rounded-xl text-xs font-semibold cursor-pointer"
              >
                Cerrar
              </button>
            </div>
          </div>
        </div>
      )}

      {/* In-app Replace Confirmation Modal */}
      {confirmarReemplazoData && (
        <div className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-black/75 backdrop-blur-xs">
          <div className="bg-[#1A202C] border border-[#2D3748] rounded-2xl p-5 max-w-md w-full shadow-2xl space-y-4 animate-in fade-in zoom-in-95 duration-150">
            <div className="flex items-center gap-2.5">
              <div className="w-8 h-8 rounded-lg bg-[#F2A93B]/20 flex items-center justify-center text-[#F2A93B] shrink-0">
                <Save size={18} />
              </div>
              <h3 className="font-['Oswald',sans-serif] text-base font-bold text-white uppercase tracking-wide">
                Turno ya registrado en la BD
              </h3>
            </div>

            <div className="text-xs text-[#CBD5E0] space-y-2 leading-relaxed">
              <p>
                Ya existe un registro para <strong className="text-white">{confirmarReemplazoData.etiqueta}</strong> con{' '}
                <strong className="text-[#F6AD55] font-['IBM_Plex_Mono',monospace]">
                  {confirmarReemplazoData.totalExistente.toLocaleString('es-PE')} u
                </strong>.
              </p>
              <p>
                ¿Deseas reemplazarlo con la producción actual ({confirmarReemplazoData.filasCount} máquinas/registros,{' '}
                <strong className="text-[#38A169] font-['IBM_Plex_Mono',monospace]">
                  {confirmarReemplazoData.totalNuevo.toLocaleString('es-PE')} u
                </strong>)?
              </p>
            </div>

            <div className="flex gap-2 pt-2">
              <button
                type="button"
                disabled={guardandoDB}
                onClick={() => {
                  setConfirmarReemplazoData(null);
                  handleGuardarDBClick(true);
                }}
                className="flex-1 bg-[#F2A93B] text-[#12161F] py-2.5 px-3 rounded-xl text-xs font-bold uppercase font-['Oswald',sans-serif] tracking-wider cursor-pointer hover:brightness-105 active:scale-95 transition-all shadow-sm"
              >
                {guardandoDB ? 'Reemplazando...' : 'Sí, Reemplazar'}
              </button>
              <button
                type="button"
                disabled={guardandoDB}
                onClick={() => setConfirmarReemplazoData(null)}
                className="py-2.5 px-4 rounded-xl border border-[#4A5568] text-[#CBD5E0] hover:text-white text-xs font-semibold cursor-pointer"
              >
                Cancelar
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Local Shifts History Drawer */}
      {panelHistorialOpen && (
        <div className="bg-[#1A202C] border border-[#2D3748] rounded-xl p-3 shadow-xl">
          <div className="flex items-center justify-between mb-2 pb-1 border-b border-[#2D3748]">
            <span className="text-xs font-bold text-white uppercase font-['Oswald',sans-serif]">
              Turnos Guardados en este dispositivo
            </span>
            <button
              type="button"
              onClick={() => setPanelHistorialOpen(false)}
              className="border border-[#4A5568] text-white py-0.5 px-2 rounded text-xs"
            >
              Cerrar
            </button>
          </div>
          <div className="max-h-60 overflow-y-auto space-y-2">
            {historial.length === 0 ? (
              <p className="text-xs text-[#CBD5E0] text-center py-3">Aún no hay turnos guardados localmente.</p>
            ) : (
              historial.map((h) => {
                const f = new Date(h.fecha);
                const fTxt =
                  f.toLocaleDateString('es-PE', { day: '2-digit', month: '2-digit', year: 'numeric' }) +
                  ' ' +
                  f.toLocaleTimeString('es-PE', { hour: '2-digit', minute: '2-digit' });

                const etiquetaHist = h.fechaTurno
                  ? `${formatearFechaTurno(h.fechaTurno)}${h.tipoTurno ? ` · ${h.tipoTurno.toUpperCase()}` : ''}`
                  : fTxt;
                const nombreExport = `turno_${h.fechaTurno || h.fecha.slice(0, 10)}${h.tipoTurno ? `_${h.tipoTurno}` : ''}`;
                const tituloExport = h.fechaTurno
                  ? `PRODUCCION ${h.tipoTurno ? `TURNO ${h.tipoTurno.toUpperCase()} ` : ''}${formatearFechaTurno(h.fechaTurno)}`
                  : `PRODUCCION TURNO ${fTxt}`;

                return (
                  <div key={h.id} className="border border-[#2D3748] rounded-lg p-2 bg-[#232A38] text-xs">
                    <div className="flex items-center justify-between mb-1">
                      <span className="font-['IBM_Plex_Mono',monospace] font-bold text-[#F6AD55]">
                        {etiquetaHist}
                      </span>
                      <div className="flex gap-1">
                        <button
                          type="button"
                          onClick={() => {
                            const resumen = resumenPrevioTurnoHistorial(
                              {
                                fecha: h.fechaTurno,
                                tipo: h.tipoTurno,
                                filas: h.filas,
                                turno: h.turno,
                              },
                              maquinas
                            );
                            if (resumen.maquinasCount === 0) {
                              showToast('error', 'Este turno guardado no tiene máquinas para copiar');
                              return;
                            }
                            setModalCopiarLocalProd({
                              item: h,
                              etiqueta: etiquetaHist,
                              resumen,
                              soloActivarDelTurno: true,
                              incluirAvances: true,
                            });
                          }}
                          className="bg-[#2B6CB0] hover:bg-[#3182CE] text-white py-0.5 px-2 rounded text-[11px] font-bold cursor-pointer"
                          title="Traer máquinas activas y lo registrado de este turno a Producción"
                        >
                          A Prod.
                        </button>
                        <button
                          type="button"
                          onClick={() => {
                            copiarAlPortapapeles(h.resumen);
                            showToast('ok', 'Copiado');
                          }}
                          className="bg-[#F2A93B] text-[#12161F] py-0.5 px-2 rounded text-[11px] font-bold cursor-pointer"
                        >
                          Copiar
                        </button>
                        <button
                          type="button"
                          onClick={() => {
                            if (h.filas && h.filas.length) {
                              exportarTurnoExcel(h.filas, tituloExport, nombreExport, h.fechaTurno || h.fecha, h.tipoTurno);
                            }
                          }}
                          className="bg-[#1F7A45] text-white py-0.5 px-2 rounded text-[11px] font-bold cursor-pointer"
                        >
                          Excel
                        </button>
                        <button
                          type="button"
                          onClick={() => {
                            if (h.filas && h.filas.length) {
                              const fechaMostrar = h.fechaTurno ? formatearFechaTurno(h.fechaTurno) : fTxt;
                              const tipoLbl = h.tipoTurno === 'noche' ? 'NOCHE' : 'DÍA';
                              const tituloPdf = h.fechaTurno
                                ? `PRODUCCIÓN TURNO ${tipoLbl} ${fechaMostrar}`
                                : `PRODUCCIÓN TURNO ${fTxt}`;
                              const subtituloPdf = `${fechaMostrar}${h.tipoTurno ? ` · Turno ${h.tipoTurno === 'noche' ? 'Noche' : 'Día'}` : ''} · Guardado local`;
                              const archivo = imprimirTurnoFormatoExcel(h.filas, tituloPdf, subtituloPdf, maquinas, nombreExport);
                              showToast('ok', `PDF generado: ${archivo}`);
                            }
                          }}
                          className="bg-[#232A38] text-[#93C5FD] border border-[#93C5FD]/40 py-0.5 px-2 rounded text-[11px] font-bold cursor-pointer"
                          title="Generar PDF imprimible de este turno guardado"
                        >
                          Imprimir
                        </button>
                        <button
                          type="button"
                          onClick={() => setHistorial((prev) => prev.filter((x) => x.id !== h.id))}
                          className="text-[#E53E3E] p-1"
                        >
                          <Trash2 size={12} />
                        </button>
                      </div>
                    </div>
                  </div>
                );
              })
            )}
          </div>
        </div>
      )}

      {modalCopiarLocalProd && (
        <div className="fixed inset-0 z-50 bg-black/75 flex items-center justify-center p-3 sm:p-4 backdrop-blur-xs">
          <div className="bg-[#1A202C] border border-[#63B3ED]/50 rounded-2xl p-5 max-w-md w-full shadow-2xl space-y-3.5">
            <div className="flex items-center justify-between border-b border-[#2D3748] pb-2.5">
              <div>
                <h3 className="text-white font-['Oswald',sans-serif] text-base font-bold tracking-wide uppercase m-0">
                  Copiar Turno a Producción
                </h3>
                <span className="text-xs font-['IBM_Plex_Mono',monospace] text-[#F6AD55] font-bold">
                  {modalCopiarLocalProd.etiqueta}
                </span>
              </div>
              <button
                type="button"
                onClick={() => setModalCopiarLocalProd(null)}
                className="text-[#A0AEC0] hover:text-white p-1 rounded-lg cursor-pointer"
              >
                <X size={18} />
              </button>
            </div>

            <div className="bg-[#12161F] border border-[#2D3748] rounded-xl p-3 space-y-1.5 text-xs">
              <div className="flex justify-between">
                <span className="text-[#A0AEC0]">Máquinas activas:</span>
                <span className="font-['IBM_Plex_Mono',monospace] font-bold text-white">
                  {modalCopiarLocalProd.resumen.maquinasCount}
                </span>
              </div>
              <div className="flex justify-between">
                <span className="text-[#A0AEC0]">Registros / avances:</span>
                <span className="font-['IBM_Plex_Mono',monospace] font-bold text-[#63B3ED]">
                  {modalCopiarLocalProd.resumen.registrosCount}
                </span>
              </div>
              <div className="flex justify-between">
                <span className="text-[#A0AEC0]">Total producido:</span>
                <span className="font-['IBM_Plex_Mono',monospace] font-bold text-[#F2A93B]">
                  {modalCopiarLocalProd.resumen.totalUnidades.toLocaleString('es-PE')} u
                </span>
              </div>
            </div>

            <div className="space-y-2 text-xs text-[#CBD5E0]">
              <label className="flex items-center gap-2 cursor-pointer">
                <input
                  type="checkbox"
                  checked={modalCopiarLocalProd.incluirAvances}
                  onChange={(e) =>
                    setModalCopiarLocalProd({ ...modalCopiarLocalProd, incluirAvances: e.target.checked })
                  }
                  className="w-4 h-4 accent-[#F2A93B]"
                />
                <span>Incluir avances, cantidades y merma registrados</span>
              </label>
              <label className="flex items-center gap-2 cursor-pointer">
                <input
                  type="checkbox"
                  checked={modalCopiarLocalProd.soloActivarDelTurno}
                  onChange={(e) =>
                    setModalCopiarLocalProd({ ...modalCopiarLocalProd, soloActivarDelTurno: e.target.checked })
                  }
                  className="w-4 h-4 accent-[#F2A93B]"
                />
                <span>Activar solo las máquinas de este turno</span>
              </label>
            </div>

            <div className="flex items-center gap-2.5 pt-1">
              <button
                type="button"
                onClick={() => setModalCopiarLocalProd(null)}
                className="flex-1 bg-[#232A38] text-[#CBD5E0] hover:text-white py-2 px-3 rounded-xl text-xs font-semibold border border-[#4A5568] cursor-pointer"
              >
                Cancelar
              </button>
              <button
                type="button"
                onClick={() => {
                  const res = prepararCopiaTurnoDesdeHistorial({
                    fuente: {
                      fecha: modalCopiarLocalProd.item.fechaTurno,
                      tipo: modalCopiarLocalProd.item.tipoTurno,
                      filas: modalCopiarLocalProd.item.filas,
                      turno: modalCopiarLocalProd.item.turno,
                    },
                    maquinasActuales: maquinas,
                    catalogo,
                    opciones: {
                      soloActivarDelTurno: modalCopiarLocalProd.soloActivarDelTurno,
                      incluirAvances: modalCopiarLocalProd.incluirAvances,
                    },
                  });
                  setMaquinas(res.maquinasSiguientes);
                  setTurno(res.turnoSiguiente);
                  setModalCopiarLocalProd(null);
                  setPanelHistorialOpen(false);
                  showToast(
                    'ok',
                    `Copiado a Producción: ${res.resumen.maquinasActivas} máq. · ${res.resumen.totalUnidades.toLocaleString('es-PE')} u`
                  );
                }}
                className="flex-1 bg-[#F2A93B] text-[#12161F] py-2 px-3 rounded-xl text-xs font-bold uppercase font-['Oswald',sans-serif] tracking-wider cursor-pointer hover:brightness-105"
              >
                Confirmar Copia
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Turno Odometer */}
      <div>
        <Odometer label="Total Producido (Turno Activo)" value={totalProducidoGeneral} />
      </div>

      {/* View Mode Switch (Tarjetas vs Compacto/Tabla) & Area Filter */}
      {activas.length > 0 && (
        <div className="flex flex-wrap items-center justify-between gap-2 bg-[#1A202C] border border-[#2D3748] rounded-xl px-2.5 py-2 shadow-sm">
          <div className="flex items-center gap-1.5 flex-wrap">
            <div className="inline-flex p-0.5 bg-[#232A38] rounded-lg border border-[#4A5568]">
              <button
                type="button"
                onClick={() => cambiarVistaModo('tarjetas')}
                className={`flex items-center gap-1.5 py-1 px-2.5 rounded-md text-xs font-bold uppercase font-['Oswald',sans-serif] tracking-wide cursor-pointer transition-all ${
                  vistaModo === 'tarjetas'
                    ? 'bg-[#F2A93B] text-[#12161F] shadow-sm'
                    : 'text-[#CBD5E0] hover:text-white'
                }`}
              >
                <LayoutGrid size={13} />
                <span>Tarjetas</span>
              </button>
              <button
                type="button"
                onClick={() => cambiarVistaModo('compacto')}
                className={`flex items-center gap-1.5 py-1 px-2.5 rounded-md text-xs font-bold uppercase font-['Oswald',sans-serif] tracking-wide cursor-pointer transition-all ${
                  vistaModo === 'compacto'
                    ? 'bg-[#F2A93B] text-[#12161F] shadow-sm'
                    : 'text-[#CBD5E0] hover:text-white'
                }`}
              >
                <Table2 size={13} />
                <span>Compacto / Tabla</span>
              </button>
            </div>

            <span className="text-[11px] font-['IBM_Plex_Mono',monospace] text-[#A0AEC0] hidden sm:inline">
              {activasFiltradas.length} máq.
            </span>
          </div>

          <div className="flex items-center gap-1 overflow-x-auto no-scrollbar">
            {[
              { id: 'todas' as const, label: 'Todas' },
              { id: 'vasos_envases' as const, label: 'Vasos' },
              { id: 'papel_carton' as const, label: 'Papel' },
            ].map((f) => (
              <button
                key={f.id}
                type="button"
                onClick={() => setFiltroArea(f.id)}
                className={`py-1 px-2 rounded-md text-[11px] font-semibold cursor-pointer border transition-colors whitespace-nowrap ${
                  filtroArea === f.id
                    ? 'bg-[#2D3748] text-[#F6AD55] border-[#F2A93B]/60'
                    : 'bg-[#232A38] text-[#A0AEC0] border-[#4A5568]/60 hover:text-white'
                }`}
              >
                {f.label}
              </button>
            ))}
          </div>
        </div>
      )}

      {/* Active Machines: Card Mode or Compact/Table Mode */}
      {activas.length === 0 ? (
        <div className="border border-dashed border-[#4A5568] rounded-xl p-6 text-center text-xs sm:text-sm text-[#CBD5E0] bg-[#1A202C] space-y-3">
          <div>
            No hay máquinas activas en este turno. Ve a la pestaña <strong>Máquinas</strong> y activa las necesarias, o migra los datos desde el Monitor de Tareo.
          </div>
          <button
            type="button"
            onClick={() => setModalCargarTareoOpen(true)}
            className="inline-flex items-center gap-1.5 bg-[#2B6CB0]/30 border border-[#63B3ED]/50 text-[#93C5FD] hover:bg-[#2B6CB0]/50 hover:text-white py-2 px-3.5 rounded-xl text-xs font-bold cursor-pointer transition-colors"
          >
            <Upload size={14} />
            <span>Cargar desde Monitor de Tareo</span>
          </button>
        </div>
      ) : vistaModo === 'compacto' ? (
        <div className="bg-[#1A202C] border border-[#2D3748] rounded-xl divide-y divide-[#2D3748] shadow-sm">
          {/* Desktop Table Header */}
          <div className="hidden md:grid md:grid-cols-[minmax(150px,1.05fr)_minmax(210px,1.55fr)_minmax(230px,1.4fr)_150px] gap-2 px-3 py-2 bg-[#232A38] text-[10px] font-bold uppercase tracking-wider text-[#CBD5E0] rounded-t-xl border-b border-[#2D3748]">
            <div>Máquina</div>
            <div>OP / Modelo / Pliego</div>
            <div>Cantidad · Merma</div>
            <div className="text-right">Turno / Acciones</div>
          </div>

          {activasFiltradas.length === 0 ? (
            <div className="p-6 text-center text-xs text-[#A0AEC0]">
              No hay máquinas activas en esta área.
            </div>
          ) : (
            activasFiltradas.map((m) => {
              const instancias = turnosDeMaquina(m, turno);

              return (
                <React.Fragment key={m.id}>
                  {instancias.map((t) => {
                    const inst = t.instancia || 1;
                    const cardKey = claveTarjeta(m, inst);
                    const cardNombre = nombreTarjeta(m, inst);
                    const sumaProducido = (t.registros || []).reduce((acc, r) => acc + (r.cantidad || 0), 0);
                    const sumaMerma = (t.registros || []).reduce((acc, r) => acc + (r.merma || 0), 0);
                    const modeloIdxEfectivo = m.tipoProducto === 'pp' ? -1 : t.modeloIdx;
                    const currentMatch = buscarEnCatalogo(catalogo, t.op);
                    const multiPtSinModelo =
                      m.tipoProducto === 'pt' &&
                      Boolean(currentMatch && currentMatch.modelos && currentMatch.modelos.length > 1) &&
                      modeloIdxEfectivo < 0;
                    const esVasos = m.area === 'vasos_envases';
                    const modo = modoCantidadMap[cardKey] || 'total';
                    const detalleAbierto = !!compactDetallesMap[cardKey];

                    const queryOp = (opSuggestMap[cardKey] || '').trim();
                    const queryLower = queryOp.toLowerCase();
                    const queryDigits = queryOp.replace(/\D/g, '');
                    const matchingSuggs = queryOp
                      ? catalogo
                          .filter((c) => {
                            const cDigits = c.op.replace(/\D/g, '');
                            return (queryDigits && cDigits.includes(queryDigits)) || c.op.toLowerCase().includes(queryLower);
                          })
                          .sort((a, b) => {
                            const aLower = a.op.trim().toLowerCase();
                            const bLower = b.op.trim().toLowerCase();
                            const aExactStr = aLower === queryLower;
                            const bExactStr = bLower === queryLower;
                            if (aExactStr && !bExactStr) return -1;
                            if (!aExactStr && bExactStr) return 1;

                            const aDigits = a.op.replace(/\D/g, '');
                            const bDigits = b.op.replace(/\D/g, '');
                            const aExactDig = Boolean(queryDigits && aDigits === queryDigits);
                            const bExactDig = Boolean(queryDigits && bDigits === queryDigits);
                            if (aExactDig && !bExactDig) return -1;
                            if (!aExactDig && bExactDig) return 1;

                            const aStarts = queryDigits ? aDigits.startsWith(queryDigits) : aLower.startsWith(queryLower);
                            const bStarts = queryDigits ? bDigits.startsWith(queryDigits) : bLower.startsWith(queryLower);
                            if (aStarts && !bStarts) return -1;
                            if (!aStarts && bStarts) return 1;
                            return a.op.length - b.op.length;
                          })
                          .slice(0, 8)
                      : [];

                    const avanceOp =
                      t.op && m.tipoProducto !== 'pp'
                        ? calcularAvanceOpEnTarjeta({
                            op: t.op,
                            modeloIdx: modeloIdxEfectivo,
                            maquina: m,
                            catalogMatch: currentMatch,
                            dbRows: turnosNubeSnap.dbRows,
                            nubeDisponible: turnosNubeSnap.nubeDisponible,
                            historial,
                            turno,
                            metaTurno,
                            maquinas,
                          })
                        : null;

                    const uVal = parseInt(undInputs[cardKey] || '', 10) || 0;
                    const cVal = parseInt(cajasInputs[cardKey] || '', 10) || 0;
                    const totalCajasCalculado = uVal * cVal;

                    return (
                      <div
                        key={cardKey}
                        className={`px-2.5 py-2 md:px-3 md:py-2 transition-colors last:rounded-b-xl ${
                          t.motivoParada ? 'bg-[#E53E3E]/[0.06]' : 'hover:bg-[#232A38]/40'
                        }`}
                      >
                        <div className="grid grid-cols-1 md:grid-cols-[minmax(150px,1.05fr)_minmax(210px,1.55fr)_minmax(230px,1.4fr)_150px] gap-1.5 md:gap-2 items-start md:items-center">
                          {/* Col 1: Machine Name + Badges (+ mobile summary/actions) */}
                          <div className="flex items-center justify-between gap-1.5 min-w-0">
                            <div className="flex items-center gap-1 flex-wrap min-w-0">
                              <span className="font-['IBM_Plex_Mono',monospace] font-bold text-xs sm:text-sm text-white truncate">
                                {cardNombre}
                              </span>
                              {m.tipoProducto && (
                                <span
                                  className={`text-[9px] font-bold px-1 py-0.2 rounded ${
                                    m.tipoProducto === 'pp'
                                      ? 'bg-[#F2A93B]/20 text-[#F6AD55]'
                                      : 'bg-[#63B3ED]/20 text-[#63B3ED]'
                                  }`}
                                >
                                  {m.tipoProducto.toUpperCase()}
                                </span>
                              )}
                              {t.motivoParada && (
                                <span
                                  className="text-[9px] font-bold px-1 py-0.2 rounded bg-[#E53E3E]/25 text-[#FC8181] border border-[#E53E3E]/40 truncate max-w-[100px]"
                                  title={t.motivoParada}
                                >
                                  ⏸ {t.motivoParada}
                                </span>
                              )}
                              {avanceOp && (
                                <span
                                  className={`text-[9px] font-bold px-1 py-0.2 rounded font-['IBM_Plex_Mono',monospace] border ${
                                    avanceOp.pct > 105
                                      ? 'bg-[#E53E3E]/20 text-[#FC8181] border-[#E53E3E]/50'
                                      : avanceOp.pct >= 100
                                      ? 'bg-[#38A169]/20 text-[#48BB78] border-[#38A169]/50'
                                      : 'bg-[#232A38] text-[#CBD5E0] border-[#4A5568]/60'
                                  }`}
                                  title={`OP ${t.op}: ${avanceOp.acumulado.toLocaleString('es-PE')} / ${avanceOp.meta.toLocaleString('es-PE')} u`}
                                >
                                  {avanceOp.pct.toFixed(0)}%
                                </span>
                              )}
                              {m.multiOp && inst === 1 && (
                                <button
                                  type="button"
                                  onClick={() => handleAgregarInstancia(m)}
                                  className="text-[9.5px] font-bold px-1.5 py-0.2 rounded bg-[#232A38] hover:bg-[#2D3748] text-[#F6AD55] border border-[#F2A93B]/40 cursor-pointer"
                                  title={`Agregar otra OP a ${m.nombre}`}
                                >
                                  +OP
                                </button>
                              )}
                              {m.multiOp && instancias.length > 1 && (
                                <button
                                  type="button"
                                  onClick={() => handleEliminarInstancia(m, inst)}
                                  className="text-[9.5px] font-bold px-1 py-0.2 rounded text-[#FC8181] hover:bg-[#E53E3E]/20 border border-[#E53E3E]/30 cursor-pointer"
                                  title={`Quitar ${cardNombre}`}
                                >
                                  ✕
                                </button>
                              )}
                            </div>

                            {/* Mobile right summary + quick drawer controls */}
                            <div className="flex md:hidden items-center gap-1.5 shrink-0">
                              <span className="font-['IBM_Plex_Mono',monospace] text-xs font-bold text-[#F2A93B] tabular-nums">
                                {sumaProducido.toLocaleString('es-PE')} u
                              </span>
                              {sumaMerma > 0 && (
                                <span className="text-[9.5px] text-[#FC8181] font-mono">-{sumaMerma}</span>
                              )}
                              <button
                                type="button"
                                onClick={() => setMaquinaHistorialAbierta(m)}
                                className="p-1 rounded bg-[#232A38] border border-[#63B3ED]/40 text-[#93C5FD] cursor-pointer"
                                title={`Historial de ${m.nombre}`}
                              >
                                <History size={12} />
                              </button>
                              <button
                                type="button"
                                onClick={() => toggleCompactDetalle(cardKey)}
                                className={`flex items-center gap-1 px-1.5 py-1 rounded border text-[10px] font-semibold cursor-pointer transition-colors ${
                                  detalleAbierto || t.personal || t.motivoParada || (t.registros && t.registros.length > 0)
                                    ? 'bg-[#2D3748] border-[#F2A93B]/50 text-[#F6AD55]'
                                    : 'bg-[#232A38] border-[#4A5568] text-[#CBD5E0]'
                                }`}
                                title="Personal, parada, observaciones y avances registrados"
                              >
                                <SlidersHorizontal size={11} />
                                {t.registros && t.registros.length > 0 && (
                                  <span className="font-mono font-bold">{t.registros.length}</span>
                                )}
                              </button>
                            </div>
                          </div>

                          {/* Col 2: OP Assignment + Model Chips (if not PP) + Pliego (if PP) */}
                          <div className="min-w-0 space-y-1">
                            {t.op ? (
                              <div className="space-y-1">
                                <div className="flex items-center gap-1.5 min-w-0 bg-[#232A38] border border-[#4A5568]/80 rounded-lg px-2 py-1">
                                  <span className="font-['IBM_Plex_Mono',monospace] font-bold text-xs text-[#F6AD55] shrink-0">
                                    {t.op}
                                  </span>
                                  <span className="text-[11px] truncate flex-1 text-[#CBD5E0]">
                                    {multiPtSinModelo ? (
                                      <span className="text-[#F6AD55] font-semibold">Elige modelo ↓</span>
                                    ) : currentMatch ? (
                                      resolverModelo(currentMatch, modeloIdxEfectivo).descripcion
                                    ) : (
                                      <span className="text-[#A0AEC0]">OP manual</span>
                                    )}
                                  </span>
                                  {m.tipoProducto === 'pp' && (
                                    <select
                                      value={t.pliego === '' || t.pliego === undefined ? '' : String(t.pliego)}
                                      onChange={(e) => {
                                        const v = e.target.value;
                                        updateTurnoMaquina(m.id, inst, {
                                          pliego: v === '' ? '' : v === 'Tira' || v === 'Retira' ? v : Number(v),
                                        });
                                      }}
                                      aria-label="Pliego PP"
                                      className="bg-[#1A202C] border border-[#4A5568] rounded px-1 py-0.5 text-[10px] font-bold text-[#F6AD55] outline-none shrink-0"
                                    >
                                      <option value="">Único</option>
                                      <option value="Tira">Tira</option>
                                      <option value="Retira">Retira</option>
                                      {[1, 2, 3, 4, 5, 6, 7, 8, 9, 10].map((pn) => (
                                        <option key={pn} value={String(pn)}>
                                          P{pn}
                                        </option>
                                      ))}
                                    </select>
                                  )}
                                  <button
                                    type="button"
                                    onClick={() =>
                                      setOpHistorialAbierta({
                                        op: t.op,
                                        modeloIdx: modeloIdxEfectivo >= 0 ? modeloIdxEfectivo : -1,
                                      })
                                    }
                                    className="text-[#93C5FD] hover:text-white p-0.5 cursor-pointer shrink-0"
                                    title="Turnos anteriores de esta OP"
                                  >
                                    <History size={12} />
                                  </button>
                                  <button
                                    type="button"
                                    onClick={() => updateTurnoMaquina(m.id, inst, { op: '', modeloIdx: -1 })}
                                    className="text-[#E53E3E] hover:text-[#FC8181] text-xs font-bold px-0.5 cursor-pointer shrink-0"
                                    title="Cambiar OP"
                                  >
                                    ✕
                                  </button>
                                </div>

                                {m.tipoProducto !== 'pp' &&
                                  currentMatch &&
                                  currentMatch.modelos &&
                                  currentMatch.modelos.length > 1 && (
                                    <div className="flex gap-1 flex-wrap">
                                      {m.tipoProducto !== 'pt' && (
                                        <button
                                          type="button"
                                          onClick={() => updateTurnoMaquina(m.id, inst, { modeloIdx: -1 })}
                                          className={`py-0.5 px-1.5 rounded text-[10px] font-semibold cursor-pointer border ${
                                            modeloIdxEfectivo === -1
                                              ? 'bg-[#F2A93B] text-[#12161F] border-[#F2A93B] font-bold'
                                              : 'bg-[#232A38] text-[#CBD5E0] border-[#4A5568]'
                                          }`}
                                        >
                                          Todos
                                        </button>
                                      )}
                                      {currentMatch.modelos.map((mo, i) => (
                                        <button
                                          key={i}
                                          type="button"
                                          onClick={() => updateTurnoMaquina(m.id, inst, { modeloIdx: i })}
                                          className={`py-0.5 px-1.5 rounded text-[10px] font-semibold cursor-pointer border ${
                                            modeloIdxEfectivo === i
                                              ? 'bg-[#F2A93B] text-[#12161F] border-[#F2A93B] font-bold'
                                              : 'bg-[#232A38] text-[#CBD5E0] border-[#4A5568]'
                                          }`}
                                        >
                                          {mo.modelo || mo.descripcion || `Mod ${i + 1}`}
                                        </button>
                                      ))}
                                    </div>
                                  )}
                              </div>
                            ) : (
                              <div className="relative flex items-center gap-1">
                                <div className="relative flex-1 min-w-0">
                                  <input
                                    type="text"
                                    inputMode="numeric"
                                    pattern="[0-9]*"
                                    value={opSuggestMap[cardKey] || ''}
                                    onChange={(e) => {
                                      const val = e.target.value.replace(/\D/g, '');
                                      updateOpSuggest(cardKey, val);
                                      setShowSuggestMap((prev) => ({ ...prev, [cardKey]: true }));
                                    }}
                                    onFocus={() => setShowSuggestMap((prev) => ({ ...prev, [cardKey]: true }))}
                                    onBlur={() => {
                                      setTimeout(() => {
                                        setShowSuggestMap((prev) => ({ ...prev, [cardKey]: false }));
                                        const typed = (opSuggestMapRef.current[cardKey] || '').replace(/\D/g, '').trim();
                                        if (typed) {
                                          const exact = buscarEnCatalogo(catalogo, typed);
                                          if (exact) {
                                            assignOpIfEmpty(m.id, inst, exact.op);
                                            updateOpSuggest(cardKey, '');
                                          }
                                        }
                                      }, 200);
                                    }}
                                    onKeyDown={(e) => {
                                      const allowed = [
                                        'Backspace',
                                        'Delete',
                                        'Tab',
                                        'ArrowLeft',
                                        'ArrowRight',
                                        'ArrowUp',
                                        'ArrowDown',
                                        'Enter',
                                        'Escape',
                                      ];
                                      if (allowed.includes(e.key) || e.ctrlKey || e.metaKey) {
                                        if (e.key === 'Enter') {
                                          e.preventDefault();
                                          const typed = (opSuggestMapRef.current[cardKey] || '').replace(/\D/g, '').trim();
                                          if (typed) {
                                            const exact = buscarEnCatalogo(catalogo, typed);
                                            const selected = exact
                                              ? exact.op
                                              : matchingSuggs.length > 0
                                              ? matchingSuggs[0].op
                                              : typed;
                                            updateTurnoMaquina(m.id, inst, { op: selected, modeloIdx: -1 });
                                            updateOpSuggest(cardKey, '');
                                            setShowSuggestMap((prev) => ({ ...prev, [cardKey]: false }));
                                          }
                                        }
                                        return;
                                      }
                                      if (!/[0-9]/.test(e.key)) {
                                        e.preventDefault();
                                      }
                                    }}
                                    placeholder="OP (ej. 261937)..."
                                    autoComplete="off"
                                    className="w-full py-1 px-2 pr-6 rounded-lg border border-[#4A5568] text-xs font-['IBM_Plex_Mono',monospace] bg-[#232A38] text-white outline-none focus:border-[#F2A93B]"
                                  />
                                  {opSuggestMap[cardKey] && (
                                    <button
                                      type="button"
                                      onClick={() => {
                                        updateOpSuggest(cardKey, '');
                                        setShowSuggestMap((prev) => ({ ...prev, [cardKey]: false }));
                                      }}
                                      className="absolute right-1.5 top-1/2 -translate-y-1/2 text-[#A0AEC0] hover:text-white p-0.5"
                                    >
                                      <X size={11} />
                                    </button>
                                  )}
                                </div>

                                {m.tipoProducto === 'pp' && (
                                  <select
                                    value={t.pliego === '' || t.pliego === undefined ? '' : String(t.pliego)}
                                    onChange={(e) => {
                                      const v = e.target.value;
                                      updateTurnoMaquina(m.id, inst, {
                                        pliego: v === '' ? '' : v === 'Tira' || v === 'Retira' ? v : Number(v),
                                      });
                                    }}
                                    aria-label="Pliego PP"
                                    className="bg-[#232A38] border border-[#4A5568] rounded-lg px-1.5 py-1 text-[10px] font-bold text-[#CBD5E0] outline-none shrink-0"
                                  >
                                    <option value="">Único</option>
                                    <option value="Tira">Tira</option>
                                    <option value="Retira">Retira</option>
                                    {[1, 2, 3, 4, 5, 6, 7, 8, 9, 10].map((pn) => (
                                      <option key={pn} value={String(pn)}>
                                        P{pn}
                                      </option>
                                    ))}
                                  </select>
                                )}

                                {showSuggestMap[cardKey] && queryDigits !== '' && (
                                  <div className="absolute z-40 left-0 right-0 top-full mt-1 bg-[#1A202C] border border-[#4A5568] rounded-xl max-h-52 overflow-y-auto shadow-2xl divide-y divide-[#2D3748]">
                                    {matchingSuggs.length > 0 ? (
                                      matchingSuggs.map((item) => (
                                        <button
                                          key={item.op}
                                          type="button"
                                          onMouseDown={(e) => {
                                            e.preventDefault();
                                            updateTurnoMaquina(m.id, inst, { op: item.op, modeloIdx: -1 });
                                            updateOpSuggest(cardKey, '');
                                            setShowSuggestMap((prev) => ({ ...prev, [cardKey]: false }));
                                          }}
                                          onClick={() => {
                                            if (!(opSuggestMapRef.current[cardKey] || '')) return;
                                            updateTurnoMaquina(m.id, inst, { op: item.op, modeloIdx: -1 });
                                            updateOpSuggest(cardKey, '');
                                            setShowSuggestMap((prev) => ({ ...prev, [cardKey]: false }));
                                          }}
                                          className="w-full text-left py-1.5 px-2.5 hover:bg-[#232A38] text-xs block text-white cursor-pointer"
                                        >
                                          <div className="flex items-center justify-between gap-1.5">
                                            <span className="font-bold text-[#F2A93B] font-['IBM_Plex_Mono',monospace]">
                                              {item.op}
                                            </span>
                                            {item.modelos && item.modelos.length > 1 && (
                                              <span className="text-[9px] px-1 rounded bg-[#F2A93B]/20 text-[#F6AD55] font-bold">
                                                {item.modelos.length} mod.
                                              </span>
                                            )}
                                          </div>
                                          <div className="text-[10.5px] text-[#CBD5E0] truncate">
                                            {descripcionCorta(item)}
                                          </div>
                                        </button>
                                      ))
                                    ) : (
                                      <button
                                        type="button"
                                        onMouseDown={(e) => {
                                          e.preventDefault();
                                          updateTurnoMaquina(m.id, inst, { op: queryDigits, modeloIdx: -1 });
                                          updateOpSuggest(cardKey, '');
                                          setShowSuggestMap((prev) => ({ ...prev, [cardKey]: false }));
                                        }}
                                        onClick={() => {
                                          if (!(opSuggestMapRef.current[cardKey] || '')) return;
                                          updateTurnoMaquina(m.id, inst, { op: queryDigits, modeloIdx: -1 });
                                          updateOpSuggest(cardKey, '');
                                          setShowSuggestMap((prev) => ({ ...prev, [cardKey]: false }));
                                        }}
                                        className="w-full text-left p-2 hover:bg-[#232A38] text-xs text-[#F2A93B] font-bold font-mono cursor-pointer"
                                      >
                                        + Asignar OP {queryDigits} (manual)
                                      </button>
                                    )}
                                  </div>
                                )}
                              </div>
                            )}
                          </div>

                          {/* Col 3: Direct Fast Quantity / Merma / + Register Row */}
                          <div className="flex items-center gap-1 w-full min-w-0">
                            {esVasos && (
                              <button
                                type="button"
                                onClick={() =>
                                  setModoCantidadMap((prev) => ({
                                    ...prev,
                                    [cardKey]: modo === 'caja' ? 'total' : 'caja',
                                  }))
                                }
                                className={`py-1 px-1.5 rounded-lg border text-[10px] font-bold cursor-pointer shrink-0 ${
                                  modo === 'caja'
                                    ? 'bg-[#F2A93B]/20 text-[#F6AD55] border-[#F2A93B]/60'
                                    : 'bg-[#232A38] text-[#A0AEC0] border-[#4A5568]'
                                }`}
                                title={modo === 'caja' ? 'Modo: Unidades × Caja (toca para cambiar a Total)' : 'Modo: Unidades Totales (toca para cambiar a ×Caja)'}
                              >
                                {modo === 'caja' ? '×Cj' : 'Und'}
                              </button>
                            )}

                            {esVasos && modo === 'caja' ? (
                              <>
                                <input
                                  ref={(el) => {
                                    qtyInputRefs.current[cardKey] = el;
                                  }}
                                  type="number"
                                  inputMode="numeric"
                                  min="0"
                                  value={undInputs[cardKey] || ''}
                                  onChange={(e) => setUndInputs((prev) => ({ ...prev, [cardKey]: e.target.value }))}
                                  onKeyDown={(e) => {
                                    if (e.key === 'Enter') {
                                      e.preventDefault();
                                      handleRegistrarProduccion(m, inst);
                                    }
                                  }}
                                  placeholder="U/cj"
                                  className="min-w-0 flex-1 py-1 px-1.5 rounded-lg border border-[#4A5568] text-xs font-['IBM_Plex_Mono',monospace] bg-[#12161F] text-white outline-none focus:border-[#F2A93B]"
                                />
                                <input
                                  type="number"
                                  inputMode="numeric"
                                  min="0"
                                  value={cajasInputs[cardKey] || ''}
                                  onChange={(e) => setCajasInputs((prev) => ({ ...prev, [cardKey]: e.target.value }))}
                                  onKeyDown={(e) => {
                                    if (e.key === 'Enter') {
                                      e.preventDefault();
                                      handleRegistrarProduccion(m, inst);
                                    }
                                  }}
                                  placeholder="Cajas"
                                  className="min-w-0 flex-1 py-1 px-1.5 rounded-lg border border-[#4A5568] text-xs font-['IBM_Plex_Mono',monospace] bg-[#12161F] text-white outline-none focus:border-[#F2A93B]"
                                />
                                {totalCajasCalculado > 0 && (
                                  <span className="text-[10px] font-['IBM_Plex_Mono',monospace] font-bold text-[#F6AD55] shrink-0">
                                    ={totalCajasCalculado.toLocaleString('es-PE')}
                                  </span>
                                )}
                              </>
                            ) : (
                              <input
                                ref={(el) => {
                                  qtyInputRefs.current[cardKey] = el;
                                }}
                                type="number"
                                inputMode="numeric"
                                min="0"
                                value={cantInputs[cardKey] || ''}
                                onChange={(e) => setCantInputs((prev) => ({ ...prev, [cardKey]: e.target.value }))}
                                onKeyDown={(e) => {
                                  if (e.key === 'Enter') {
                                    e.preventDefault();
                                    handleRegistrarProduccion(m, inst);
                                  }
                                }}
                                placeholder="Cantidad"
                                className="min-w-0 flex-1 py-1 px-2 rounded-lg border border-[#4A5568] text-xs font-['IBM_Plex_Mono',monospace] bg-[#12161F] text-white outline-none focus:border-[#F2A93B]"
                              />
                            )}

                            <input
                              type="number"
                              inputMode="numeric"
                              min="0"
                              value={mermaInputs[cardKey] || ''}
                              onChange={(e) => setMermaInputs((prev) => ({ ...prev, [cardKey]: e.target.value }))}
                              onKeyDown={(e) => {
                                if (e.key === 'Enter') {
                                  e.preventDefault();
                                  handleRegistrarProduccion(m, inst);
                                }
                              }}
                              placeholder="Merma"
                              className="min-w-0 w-14 sm:w-16 py-1 px-1.5 rounded-lg border border-[#4A5568] text-xs font-['IBM_Plex_Mono',monospace] bg-[#12161F] text-white outline-none focus:border-[#F2A93B]"
                            />

                            <button
                              type="button"
                              onPointerDown={(e) => e.preventDefault()}
                              onMouseDown={(e) => e.preventDefault()}
                              onClick={() => handleRegistrarProduccion(m, inst)}
                              className="h-7 px-2.5 bg-[#F2A93B] text-[#12161F] rounded-lg cursor-pointer hover:brightness-105 active:scale-95 transition-all shrink-0 flex items-center justify-center font-bold"
                              title="Registrar avance"
                              aria-label="Registrar avance"
                            >
                              <Plus size={15} strokeWidth={2.5} />
                            </button>
                          </div>

                          {/* Col 4: Desktop Turno Total + Quick Actions */}
                          <div className="hidden md:flex items-center justify-end gap-1.5">
                            <div className="text-right mr-1">
                              <div className="font-['IBM_Plex_Mono',monospace] text-xs font-bold text-[#F2A93B] tabular-nums">
                                {sumaProducido.toLocaleString('es-PE')} u
                              </div>
                              {sumaMerma > 0 && (
                                <div className="text-[9.5px] text-[#FC8181] font-mono">-{sumaMerma}</div>
                              )}
                            </div>
                            <button
                              type="button"
                              onClick={() => setMaquinaHistorialAbierta(m)}
                              className="p-1.5 rounded-lg bg-[#232A38] hover:bg-[#2D3748] border border-[#63B3ED]/40 text-[#93C5FD] cursor-pointer"
                              title={`Historial de ${m.nombre}`}
                            >
                              <History size={13} />
                            </button>
                            <button
                              type="button"
                              onClick={() => toggleCompactDetalle(cardKey)}
                              className={`flex items-center gap-1 px-2 py-1 rounded-lg border text-[11px] font-semibold cursor-pointer transition-colors ${
                                detalleAbierto || t.personal || t.motivoParada || (t.registros && t.registros.length > 0)
                                  ? 'bg-[#2D3748] border-[#F2A93B]/50 text-[#F6AD55]'
                                  : 'bg-[#232A38] border-[#4A5568] text-[#CBD5E0] hover:text-white'
                              }`}
                              title="Personal, parada, observaciones y avances registrados"
                            >
                              <SlidersHorizontal size={12} />
                              {t.registros && t.registros.length > 0 && (
                                <span className="font-mono font-bold">{t.registros.length}</span>
                              )}
                            </button>
                          </div>
                        </div>

                        {/* Optional Inline Compact Details Drawer (Personal, Parada, Obs, Records) */}
                        {detalleAbierto && (
                          <div className="mt-2 pt-2 border-t border-[#2D3748]/80 space-y-2 bg-[#12161F]/60 rounded-lg p-2">
                            <div className="grid grid-cols-1 sm:grid-cols-3 gap-1.5">
                              <input
                                type="text"
                                autoCapitalize="characters"
                                value={(t.personal || '').toLocaleUpperCase('es-PE')}
                                onChange={(e) =>
                                  updateTurnoMaquina(m.id, inst, {
                                    personal: e.target.value.toLocaleUpperCase('es-PE'),
                                  })
                                }
                                placeholder="Personal a cargo"
                                className="w-full py-1 px-2 rounded-lg border border-[#4A5568] text-xs outline-none bg-[#232A38] text-white uppercase placeholder:normal-case focus:border-[#F2A93B]"
                              />
                              <select
                                value={
                                  t.motivoParada
                                    ? MOTIVOS_PARADA.includes(t.motivoParada)
                                      ? t.motivoParada
                                      : '__otros'
                                    : ''
                                }
                                onChange={(e) => {
                                  const v = e.target.value;
                                  if (!v) updateTurnoMaquina(m.id, inst, { motivoParada: '' });
                                  else if (v === '__otros') updateTurnoMaquina(m.id, inst, { motivoParada: 'Otros' });
                                  else updateTurnoMaquina(m.id, inst, { motivoParada: v });
                                }}
                                className="w-full py-1 px-2 rounded-lg border border-[#4A5568] text-xs outline-none bg-[#232A38] text-white"
                              >
                                <option value="">🟢 Operativa</option>
                                {MOTIVOS_PARADA.map((mot) => (
                                  <option key={mot} value={mot}>
                                    🔴 Parada: {mot}
                                  </option>
                                ))}
                                <option value="__otros">🔴 Parada: Otros…</option>
                              </select>
                              <div className="relative">
                                <input
                                  type="text"
                                  value={t.observaciones || ''}
                                  onChange={(e) => handleActualizarObservaciones(m.id, inst, e.target.value)}
                                  placeholder="Observaciones (opcional)"
                                  className="w-full py-1 px-2 pr-7 rounded-lg border border-[#4A5568] text-xs outline-none bg-[#232A38] text-white focus:border-[#F2A93B]"
                                />
                                {(Boolean((t.observaciones || '').trim()) ||
                                  (t.registros || []).some((r) => Boolean((r.observacion || '').trim()))) && (
                                  <button
                                    type="button"
                                    onClick={() => handleLimpiarTodasObservaciones(m.id, inst)}
                                    className="absolute right-1.5 top-1/2 -translate-y-1/2 text-[#A0AEC0] hover:text-[#FC8181] p-0.5 rounded cursor-pointer"
                                    title="Borrar todas las observaciones"
                                  >
                                    <X size={12} />
                                  </button>
                                )}
                              </div>
                            </div>

                            {!(t.observaciones || '').trim() &&
                              (t.registros || []).some((r) => Boolean((r.observacion || '').trim())) && (
                                <div className="flex items-center justify-between gap-2 px-2 py-1 rounded-lg bg-[#3A2E1B]/60 border border-[#F2A93B]/40 text-[11px] text-[#F6AD55]">
                                  <span className="truncate">
                                    📝 En avances:{' '}
                                    {Array.from(
                                      new Set(
                                        (t.registros || [])
                                          .map((r) => (r.observacion || '').trim())
                                          .filter(Boolean)
                                      )
                                    ).join(' / ')}
                                  </span>
                                  <button
                                    type="button"
                                    onClick={() => handleLimpiarTodasObservaciones(m.id, inst)}
                                    className="shrink-0 text-[10px] font-bold px-1.5 py-0.5 rounded bg-[#E53E3E]/20 text-[#FC8181] hover:bg-[#E53E3E]/30 cursor-pointer"
                                  >
                                    Borrar obs.
                                  </button>
                                </div>
                              )}

                            {t.motivoParada && !MOTIVOS_PARADA.includes(t.motivoParada) && (
                              <input
                                type="text"
                                value={
                                  t.motivoParada === 'Otros' || t.motivoParada === 'otros'
                                    ? ''
                                    : t.motivoParada.replace(/^Otros:\s?/i, '')
                                }
                                onChange={(e) => {
                                  const val = e.target.value;
                                  updateTurnoMaquina(m.id, inst, {
                                    motivoParada: val.length > 0 ? `Otros: ${val}` : 'Otros',
                                  });
                                }}
                                placeholder="Especifica el motivo de la parada"
                                className="w-full py-1 px-2 rounded-lg border border-[#4A5568] text-xs outline-none bg-[#232A38] text-white focus:border-[#F2A93B]"
                              />
                            )}

                            {t.registros && t.registros.length > 0 && (
                              <div className="space-y-1 max-h-32 overflow-y-auto">
                                {t.registros.map((r, regIdx) => {
                                  const descLimpia = (r.descripcion || '').replace(/^[^A-Za-zÁÉÍÓÚÑÜáéíóúñü]+/, '').trim();
                                  const obsReg = (r.observacion || '').trim();
                                  return (
                                    <div
                                      key={r.id}
                                      className="py-1 px-2 rounded bg-[#232A38] border border-[#2D3748] space-y-0.5 text-[11px]"
                                    >
                                      <div className="flex items-center justify-between gap-1.5">
                                        <div className="min-w-0 flex-1 truncate text-[#CBD5E0]">
                                          <span className="text-[#A0AEC0] font-mono text-[10px] mr-1">#{regIdx + 1}</span>
                                          <strong className="text-white font-mono">{r.op || 'Sin OP'}</strong>
                                          {descLimpia && ` — ${descLimpia}`}
                                        </div>
                                        <div className="flex items-center gap-1.5 shrink-0">
                                          <span className="font-mono font-bold text-[#F2A93B]">
                                            +{r.cantidad.toLocaleString('es-PE')}
                                          </span>
                                          {r.merma > 0 && <span className="text-[#E53E3E] text-[10px]">(-{r.merma})</span>}
                                          <button
                                            type="button"
                                            onClick={() => handleEliminarRegistro(m.id, inst, r.id)}
                                            className="p-0.5 text-[#E53E3E] hover:bg-[#E53E3E]/20 rounded cursor-pointer"
                                            title="Eliminar registro"
                                          >
                                            <Trash2 size={12} />
                                          </button>
                                        </div>
                                      </div>
                                      {obsReg && (
                                        <div className="flex items-center justify-between gap-1.5 pl-4 text-[10px] text-[#F6AD55]">
                                          <span className="truncate">📝 {obsReg}</span>
                                          <button
                                            type="button"
                                            onClick={() => handleLimpiarObservacionRegistro(m.id, inst, r.id)}
                                            className="shrink-0 text-[#A0AEC0] hover:text-[#FC8181] cursor-pointer px-1"
                                            title="Quitar observación de este avance"
                                          >
                                            ✕
                                          </button>
                                        </div>
                                      )}
                                    </div>
                                  );
                                })}
                              </div>
                            )}
                          </div>
                        )}
                      </div>
                    );
                  })}
                </React.Fragment>
              );
            })
          )}
        </div>
      ) : (
        <div className="grid grid-cols-1 md:grid-cols-2 xl:grid-cols-3 gap-3">
          {activasFiltradas.map((m) => {
            const instancias = turnosDeMaquina(m, turno);
            const metaDiaria = m.meta || 0;
            const tieneMeta = metaDiaria > 0;
            const totalMaquinaDia = instancias.reduce((acc, instTurno) => {
              return acc + (instTurno.registros || []).reduce((rAcc, r) => rAcc + (r.cantidad || 0), 0);
            }, 0);
            const pctEficiencia = tieneMeta ? (totalMaquinaDia / metaDiaria) * 100 : 0;

            return (
              <React.Fragment key={m.id}>
                {instancias.map((t) => {
                  const inst = t.instancia || 1;
                  const cardKey = claveTarjeta(m, inst);
                  const cardNombre = nombreTarjeta(m, inst);
                  const expandido = !!expandidos[cardKey];
                  const sumaProducido = (t.registros || []).reduce((acc, r) => acc + (r.cantidad || 0), 0);
                  const sumaMerma = (t.registros || []).reduce((acc, r) => acc + (r.merma || 0), 0);

                  const modeloIdxEfectivo = m.tipoProducto === 'pp' ? -1 : t.modeloIdx;
                  let subTexto = 'Sin OP asignada';
                  if (t.motivoParada) {
                    subTexto = '⏸ ' + t.motivoParada;
                  } else if (t.op) {
                    const match = buscarEnCatalogo(catalogo, t.op);
                    const multiPtSinModelo =
                      m.tipoProducto === 'pt' &&
                      Boolean(match && match.modelos && match.modelos.length > 1) &&
                      modeloIdxEfectivo < 0;
                    const descTxt = multiPtSinModelo
                      ? 'Selecciona modelo (PT)'
                      : match
                      ? resolverModelo(match, modeloIdxEfectivo).descripcion
                      : '';
                    subTexto = t.op + (descTxt ? ' — ' + descTxt : '') + (t.pliego ? ' (' + etiquetaPliego(t.pliego) + ')' : '');
                  }

                  const esVasos = m.area === 'vasos_envases';
                  const modo = modoCantidadMap[cardKey] || 'total';

                  // Suggestions for this machine instance (búsqueda priorizando coincidencia exacta)
                  const queryOp = (opSuggestMap[cardKey] || '').trim();
                  const queryLower = queryOp.toLowerCase();
                  const queryDigits = queryOp.replace(/\D/g, '');
                  const matchingSuggs = queryOp
                    ? catalogo
                        .filter((c) => {
                          const cDigits = c.op.replace(/\D/g, '');
                          return (queryDigits && cDigits.includes(queryDigits)) || c.op.toLowerCase().includes(queryLower);
                        })
                        .sort((a, b) => {
                          const aLower = a.op.trim().toLowerCase();
                          const bLower = b.op.trim().toLowerCase();
                          const aExactStr = aLower === queryLower;
                          const bExactStr = bLower === queryLower;
                          if (aExactStr && !bExactStr) return -1;
                          if (!aExactStr && bExactStr) return 1;

                          const aDigits = a.op.replace(/\D/g, '');
                          const bDigits = b.op.replace(/\D/g, '');
                          const aExactDig = Boolean(queryDigits && aDigits === queryDigits);
                          const bExactDig = Boolean(queryDigits && bDigits === queryDigits);
                          if (aExactDig && !bExactDig) return -1;
                          if (!aExactDig && bExactDig) return 1;

                          const aStarts = queryDigits ? aDigits.startsWith(queryDigits) : aLower.startsWith(queryLower);
                          const bStarts = queryDigits ? bDigits.startsWith(queryDigits) : bLower.startsWith(queryLower);
                          if (aStarts && !bStarts) return -1;
                          if (!aStarts && bStarts) return 1;
                          return a.op.length - b.op.length;
                        })
                        .slice(0, 8)
                    : [];

                  const currentMatch = buscarEnCatalogo(catalogo, t.op);
                  const avanceOp =
                    t.op && m.tipoProducto !== 'pp'
                      ? calcularAvanceOpEnTarjeta({
                          op: t.op,
                          modeloIdx: modeloIdxEfectivo,
                          maquina: m,
                          catalogMatch: currentMatch,
                          dbRows: turnosNubeSnap.dbRows,
                          nubeDisponible: turnosNubeSnap.nubeDisponible,
                          historial,
                          turno,
                          metaTurno,
                          maquinas,
                        })
                      : null;

                  return (
                    <div
                      key={cardKey}
                      className={`bg-[#1A202C] border rounded-xl p-3 flex flex-col justify-between transition-all shadow-sm ${
                        t.motivoParada
                          ? 'border-[#E53E3E]/60 bg-[#1A202C]'
                          : expandido
                          ? 'border-[#F2A93B]/70 ring-1 ring-[#F2A93B]/30'
                          : 'border-[#2D3748] hover:border-[#4A5568]'
                      }`}
                    >
                      {/* Card Header (Tap to expand/collapse) */}
                      <div
                        onClick={() => toggleExpand(cardKey)}
                        className="flex items-center justify-between gap-2.5 cursor-pointer select-none py-0.5"
                      >
                        <div className="min-w-0 flex-1">
                          <div className="flex items-center gap-1.5 flex-wrap">
                            <span className="font-['IBM_Plex_Mono',monospace] font-bold text-sm sm:text-base text-white truncate">
                              {cardNombre}
                            </span>
                            <button
                              type="button"
                              onClick={(e) => {
                                e.stopPropagation();
                                setMaquinaHistorialAbierta(m);
                              }}
                              className="inline-flex items-center gap-1 py-0.5 px-1.5 rounded-md bg-[#232A38] hover:bg-[#2D3748] border border-[#63B3ED]/40 text-[#93C5FD] text-[10px] font-semibold cursor-pointer transition-colors shrink-0"
                              title={`Ver historial de ${m.nombre} en turnos anteriores`}
                            >
                              <History size={11} />
                              <span>Historial</span>
                            </button>
                            {m.codigo && (
                              <span className="text-[10px] font-bold px-1.5 py-0.2 rounded bg-[#232A38] border border-[#4A5568] text-[#CBD5E0] font-['IBM_Plex_Mono',monospace]">
                                {m.codigo}
                              </span>
                            )}
                            {m.tipoProducto && (
                              <span
                                className={`text-[9.5px] font-bold px-1.5 py-0.2 rounded ${
                                  m.tipoProducto === 'pp'
                                    ? 'bg-[#F2A93B]/20 text-[#F6AD55]'
                                    : 'bg-[#63B3ED]/20 text-[#63B3ED]'
                                }`}
                              >
                                {m.tipoProducto.toUpperCase()}
                              </span>
                            )}
                            {t.op && currentMatch && currentMatch.modelos && currentMatch.modelos.length > 1 && (
                              <span
                                className={`text-[9.5px] font-bold px-1.5 py-0.2 rounded border truncate max-w-[140px] ${
                                  modeloIdxEfectivo >= 0 && currentMatch.modelos[modeloIdxEfectivo]
                                    ? 'bg-[#38A169]/20 text-[#48BB78] border-[#38A169]/40'
                                    : m.tipoProducto === 'pt'
                                    ? 'bg-[#F2A93B]/25 text-[#F6AD55] border-[#F2A93B]/60'
                                    : 'bg-[#232A38] text-[#CBD5E0] border-[#4A5568]'
                                }`}
                              >
                                {modeloIdxEfectivo >= 0 && currentMatch.modelos[modeloIdxEfectivo]
                                  ? `Mod: ${currentMatch.modelos[modeloIdxEfectivo].modelo || currentMatch.modelos[modeloIdxEfectivo].descripcion}`
                                  : m.tipoProducto === 'pt'
                                  ? `Elegir modelo (${currentMatch.modelos.length})`
                                  : `${currentMatch.modelos.length} mod. (Todos)`}
                              </span>
                            )}
                            {avanceOp && (
                              <span
                                className={`text-[9.5px] font-bold px-1.5 py-0.2 rounded font-['IBM_Plex_Mono',monospace] border ${
                                  avanceOp.pct > 105
                                    ? 'bg-[#E53E3E]/20 text-[#FC8181] border-[#E53E3E]/50'
                                    : avanceOp.pct >= 100
                                    ? 'bg-[#38A169]/20 text-[#48BB78] border-[#38A169]/50'
                                    : avanceOp.pct >= 85
                                    ? 'bg-[#F2A93B]/20 text-[#F6AD55] border-[#F2A93B]/50'
                                    : 'bg-[#232A38] text-[#CBD5E0] border-[#4A5568]/60'
                                }`}
                                title={`Avance OP ${t.op}: ${avanceOp.acumulado.toLocaleString('es-PE')} / ${avanceOp.meta.toLocaleString('es-PE')} u`}
                              >
                                OP {avanceOp.pct.toFixed(0)}%
                                {avanceOp.pct > 105 ? ' ⚠' : avanceOp.pct >= 100 ? ' ✓' : ''}
                              </span>
                            )}
                          </div>
                          <div className="text-[11px] text-[#A0AEC0] truncate mt-0.5">
                            {subTexto}
                          </div>
                        </div>

                        <div className="flex items-center gap-2 shrink-0">
                          <div className="text-right">
                            <div className="font-['IBM_Plex_Mono',monospace] text-sm font-bold text-[#F2A93B] tabular-nums">
                              {sumaProducido.toLocaleString('es-PE')} u
                            </div>
                            {sumaMerma > 0 && (
                              <div className="text-[9.5px] text-[#E53E3E]">
                                -{sumaMerma} merma
                              </div>
                            )}
                          </div>
                          <div className="w-6 h-6 rounded bg-[#232A38] flex items-center justify-center text-[#A0AEC0]">
                            <ChevronDown
                              size={15}
                              className={`transition-transform duration-200 ${expandido ? 'rotate-180 text-white' : ''}`}
                            />
                          </div>
                        </div>
                      </div>

                      {/* Visual Progress Bar under Header indicating target completion */}
                      {tieneMeta && (
                        <div className="mt-1.5" onClick={() => toggleExpand(cardKey)}>
                          <div className="w-full bg-[#12161F] rounded-full h-1.5 overflow-hidden border border-[#2D3748]/70">
                            <div
                              className={`h-full rounded-full transition-all duration-300 ${
                                pctEficiencia >= 100 ? 'bg-[#38A169]' : pctEficiencia >= 80 ? 'bg-[#F2A93B]' : 'bg-[#E53E3E]'
                              }`}
                              style={{ width: `${Math.min(100, Math.max(0, pctEficiencia))}%` }}
                            />
                          </div>
                        </div>
                      )}

                      {/* Expanded Detail Panel */}
                      {expandido && (
                        <div className="mt-3 pt-3 border-t border-[#2D3748] space-y-2.5">
                          {/* Personal & Parada in a 2-column grid on desktop */}
                          <div className="grid grid-cols-1 sm:grid-cols-2 gap-2">
                            <div>
                              <label className="block text-[10px] font-semibold text-[#CBD5E0] mb-0.5 uppercase tracking-wide">
                                Personal a cargo
                              </label>
                              <input
                                type="text"
                                autoCapitalize="characters"
                                value={(t.personal || '').toLocaleUpperCase('es-PE')}
                                onChange={(e) =>
                                  updateTurnoMaquina(m.id, inst, {
                                    personal: e.target.value.toLocaleUpperCase('es-PE'),
                                  })
                                }
                                placeholder="Operador / equipo"
                                className="w-full py-1.5 px-2.5 rounded-lg border border-[#4A5568] text-sm outline-none bg-[#232A38] text-white uppercase placeholder:normal-case focus:border-[#F2A93B]"
                              />
                            </div>

                            <div>
                              <label className="block text-[10px] font-semibold text-[#CBD5E0] mb-0.5 uppercase tracking-wide">
                                Estado operativo
                              </label>
                              <select
                                value={
                                  t.motivoParada
                                    ? MOTIVOS_PARADA.includes(t.motivoParada)
                                      ? t.motivoParada
                                      : '__otros'
                                    : ''
                                }
                                onChange={(e) => {
                                  const v = e.target.value;
                                  if (!v) updateTurnoMaquina(m.id, inst, { motivoParada: '' });
                                  else if (v === '__otros') updateTurnoMaquina(m.id, inst, { motivoParada: 'Otros' });
                                  else updateTurnoMaquina(m.id, inst, { motivoParada: v });
                                }}
                                className="w-full py-1.5 px-2 rounded-lg border border-[#4A5568] text-sm outline-none bg-[#232A38] text-white"
                              >
                                <option value="">🟢 Operativa (Sin parada)</option>
                                {MOTIVOS_PARADA.map((mot) => (
                                  <option key={mot} value={mot}>
                                    🔴 Parada: {mot}
                                  </option>
                                ))}
                                <option value="__otros">🔴 Parada: Otros motivos…</option>
                              </select>
                            </div>
                          </div>

                          {t.motivoParada && !MOTIVOS_PARADA.includes(t.motivoParada) && (
                            <input
                              type="text"
                              value={
                                t.motivoParada === 'Otros' || t.motivoParada === 'otros'
                                  ? ''
                                  : t.motivoParada.replace(/^Otros:\s?/i, '')
                              }
                              onChange={(e) => {
                                const val = e.target.value;
                                updateTurnoMaquina(m.id, inst, {
                                  motivoParada: val.length > 0 ? `Otros: ${val}` : 'Otros',
                                });
                              }}
                              onBlur={(e) => {
                                const trimmed = e.target.value.trim();
                                updateTurnoMaquina(m.id, inst, {
                                  motivoParada: trimmed ? `Otros: ${trimmed}` : 'Otros',
                                });
                              }}
                              placeholder="Especifica el motivo de la parada"
                              className="w-full py-1.5 px-2.5 rounded-lg border border-[#4A5568] text-sm outline-none bg-[#232A38] text-white focus:border-[#F2A93B]"
                            />
                          )}

                          {/* Observaciones */}
                          <div className="space-y-1">
                            <div className="relative">
                              <input
                                type="text"
                                value={t.observaciones || ''}
                                onChange={(e) => handleActualizarObservaciones(m.id, inst, e.target.value)}
                                placeholder="Observaciones de la máquina (opcional)"
                                className="w-full py-1.5 px-2.5 pr-8 rounded-lg border border-[#4A5568] text-sm outline-none bg-[#232A38] text-white focus:border-[#F2A93B]"
                              />
                              {(Boolean((t.observaciones || '').trim()) ||
                                (t.registros || []).some((r) => Boolean((r.observacion || '').trim()))) && (
                                <button
                                  type="button"
                                  onClick={() => handleLimpiarTodasObservaciones(m.id, inst)}
                                  className="absolute right-2 top-1/2 -translate-y-1/2 text-[#A0AEC0] hover:text-[#FC8181] p-1 rounded cursor-pointer"
                                  title="Borrar todas las observaciones"
                                >
                                  <X size={13} />
                                </button>
                              )}
                            </div>
                            {!(t.observaciones || '').trim() &&
                              (t.registros || []).some((r) => Boolean((r.observacion || '').trim())) && (
                                <div className="flex items-center justify-between gap-2 px-2 py-1 rounded-lg bg-[#3A2E1B]/60 border border-[#F2A93B]/40 text-[11px] text-[#F6AD55]">
                                  <span className="truncate">
                                    📝 En avances:{' '}
                                    {Array.from(
                                      new Set(
                                        (t.registros || [])
                                          .map((r) => (r.observacion || '').trim())
                                          .filter(Boolean)
                                      )
                                    ).join(' / ')}
                                  </span>
                                  <button
                                    type="button"
                                    onClick={() => handleLimpiarTodasObservaciones(m.id, inst)}
                                    className="shrink-0 text-[10px] font-bold px-1.5 py-0.5 rounded bg-[#E53E3E]/20 text-[#FC8181] hover:bg-[#E53E3E]/30 cursor-pointer"
                                  >
                                    Borrar obs.
                                  </button>
                                </div>
                              )}
                          </div>

                          {/* OP Assignment */}
                          <div>
                            {t.op ? (
                              <div className="space-y-1.5">
                                <div className="flex items-center justify-between gap-2 py-1.5 px-2.5 rounded-lg bg-[#232A38] border border-[#4A5568] flex-wrap">
                                  <span className="font-['IBM_Plex_Mono',monospace] font-bold text-xs sm:text-sm text-[#F6AD55] truncate">
                                    {t.op}
                                  </span>
                                  <div className="flex items-center gap-2 shrink-0">
                                    <button
                                      type="button"
                                      onClick={() =>
                                        setOpHistorialAbierta({
                                          op: t.op,
                                          modeloIdx: modeloIdxEfectivo >= 0 ? modeloIdxEfectivo : -1,
                                        })
                                      }
                                      className="flex items-center gap-1 py-0.5 px-2 rounded-md bg-[#2B6CB0]/25 hover:bg-[#2B6CB0]/40 border border-[#63B3ED]/40 text-[#93C5FD] text-[11px] font-semibold cursor-pointer transition-colors"
                                      title="Ver producción de esta OP en turnos anteriores"
                                    >
                                      <History size={12} />
                                      <span>Turnos anteriores</span>
                                    </button>
                                    <button
                                      type="button"
                                      onClick={() => updateTurnoMaquina(m.id, inst, { op: '', modeloIdx: -1 })}
                                      className="text-[#E53E3E] hover:underline text-xs font-semibold cursor-pointer"
                                    >
                                      ✕ Cambiar
                                    </button>
                                  </div>
                                </div>

                                {/* Multi-model chips (not shown on PP machines, where Todos is automatic) */}
                                {m.tipoProducto !== 'pp' && currentMatch && currentMatch.modelos && currentMatch.modelos.length > 1 ? (
                                  <div
                                    className={`space-y-1.5 p-2 rounded-lg border ${
                                      m.tipoProducto === 'pt' && modeloIdxEfectivo < 0
                                        ? 'bg-[#3A2E1B]/50 border-[#F2A93B]/70'
                                        : 'bg-[#232A38] border-[#4A5568]'
                                    }`}
                                  >
                                    <span className="text-[10px] font-bold text-[#F6AD55] uppercase tracking-wide block">
                                      {m.tipoProducto === 'pt'
                                        ? `Modelos (${currentMatch.modelos.length} · elige 1 para PT):`
                                        : `Modelos (${currentMatch.modelos.length} · elige uno o Todos):`}
                                    </span>
                                    <div className="flex gap-1.5 flex-wrap">
                                      {m.tipoProducto !== 'pt' && (
                                        <button
                                          type="button"
                                          onClick={() => updateTurnoMaquina(m.id, inst, { modeloIdx: -1 })}
                                          className={`py-1 px-2.5 rounded-md text-[11px] font-semibold cursor-pointer border transition-colors ${
                                            modeloIdxEfectivo === -1
                                              ? 'bg-[#F2A93B] text-[#12161F] border-[#F2A93B] font-bold'
                                              : 'bg-[#1A202C] text-[#CBD5E0] border-[#4A5568] hover:border-[#F2A93B]/60'
                                          }`}
                                        >
                                          Todos
                                        </button>
                                      )}
                                      {currentMatch.modelos.map((mo, i) => (
                                        <button
                                          key={i}
                                          type="button"
                                          onClick={() => updateTurnoMaquina(m.id, inst, { modeloIdx: i })}
                                          className={`py-1 px-2.5 rounded-md text-[11px] font-semibold cursor-pointer border transition-colors ${
                                            modeloIdxEfectivo === i
                                              ? 'bg-[#F2A93B] text-[#12161F] border-[#F2A93B] font-bold'
                                              : 'bg-[#1A202C] text-[#CBD5E0] border-[#4A5568] hover:border-[#F2A93B]/60'
                                          }`}
                                        >
                                          <span>{mo.modelo || mo.descripcion || `Mod ${i + 1}`}</span>
                                          {mo.cantidadTotal && Number(mo.cantidadTotal) > 0 ? (
                                            <span className="ml-1 text-[9.5px] opacity-90 font-['IBM_Plex_Mono',monospace] font-bold">
                                              ({Number(mo.cantidadTotal).toLocaleString('es-PE')} u)
                                            </span>
                                          ) : null}
                                        </button>
                                      ))}
                                    </div>
                                  </div>
                                ) : null}

                                {currentMatch && (
                                  <div className="text-[11px] text-[#CBD5E0] bg-[#232A38] px-2 py-1 rounded flex items-center justify-between gap-1 flex-wrap">
                                    {m.tipoProducto === 'pt' &&
                                    currentMatch.modelos &&
                                    currentMatch.modelos.length > 1 &&
                                    modeloIdxEfectivo < 0 ? (
                                      <span className="text-[#F6AD55] font-semibold">
                                        Selecciona un modelo para ver su meta, SAP y avance en PT
                                      </span>
                                    ) : (
                                      <>
                                        <span className="truncate">
                                          {resolverModelo(currentMatch, modeloIdxEfectivo).descripcion} ·{' '}
                                          <span className="text-[#A0AEC0]">{currentMatch.cliente}</span>
                                        </span>
                                        {(() => {
                                          const esMulti = Boolean(
                                            currentMatch.modelos && currentMatch.modelos.length > 1
                                          );
                                          const mod =
                                            modeloIdxEfectivo >= 0 &&
                                            currentMatch.modelos &&
                                            currentMatch.modelos[modeloIdxEfectivo];
                                          if (m.tipoProducto === 'pt' && esMulti && !mod) return null;
                                          const cant = mod && mod.cantidadTotal ? mod.cantidadTotal : currentMatch.cantidadTotal;
                                          if (!cant || Number(cant) <= 0) return null;
                                          return (
                                            <span className="text-[#F2A93B] font-['IBM_Plex_Mono',monospace] font-bold text-[10.5px]">
                                              Cant. {mod && mod.cantidadTotal ? 'modelo' : 'orden'}:{' '}
                                              {Number(cant).toLocaleString('es-PE')} u
                                            </span>
                                          );
                                        })()}
                                      </>
                                    )}
                                  </div>
                                )}

                                {avanceOp && (
                                  <div
                                    className={`p-2 rounded-lg border space-y-1.5 ${
                                      avanceOp.pct > 105
                                        ? 'bg-[#E53E3E]/10 border-[#E53E3E]/50'
                                        : avanceOp.pct >= 100
                                        ? 'bg-[#38A169]/10 border-[#38A169]/50'
                                        : avanceOp.pct >= 85
                                        ? 'bg-[#F2A93B]/10 border-[#F2A93B]/50'
                                        : 'bg-[#232A38]/80 border-[#2D3748]'
                                    }`}
                                  >
                                    <div className="flex items-center justify-between gap-2 text-[10.5px] flex-wrap">
                                      <span className="font-semibold text-[#CBD5E0] uppercase tracking-wide">
                                        Avance OP{avanceOp.esPorModelo ? ' (Modelo)' : ''} ·{' '}
                                        <span className="text-white">
                                          {avanceOp.alcance === 'pp'
                                            ? `PP (${m.nombre})`
                                            : avanceOp.alcance === 'pt'
                                            ? 'PT Total'
                                            : m.nombre}
                                        </span>
                                      </span>
                                      <span
                                        className={`font-bold font-['IBM_Plex_Mono',monospace] ${
                                          avanceOp.pct > 105
                                            ? 'text-[#FC8181]'
                                            : avanceOp.pct >= 100
                                            ? 'text-[#48BB78]'
                                            : avanceOp.pct >= 85
                                            ? 'text-[#F6AD55]'
                                            : 'text-[#93C5FD]'
                                        }`}
                                      >
                                        {avanceOp.pct.toFixed(1)}% ·{' '}
                                        {avanceOp.pct > 105
                                          ? `⚠ Excedida (+${Math.abs(avanceOp.restante).toLocaleString('es-PE')} u)`
                                          : avanceOp.pct >= 100
                                          ? '✓ Completada'
                                          : avanceOp.pct >= 85
                                          ? `⚡ Por completar (faltan ${avanceOp.restante.toLocaleString('es-PE')} u)`
                                          : `Faltan ${avanceOp.restante.toLocaleString('es-PE')} u`}
                                      </span>
                                    </div>

                                    <div className="w-full bg-[#12161F] rounded-full h-2 overflow-hidden border border-[#2D3748]">
                                      <div
                                        className={`h-full rounded-full transition-all duration-300 ${
                                          avanceOp.pct > 105
                                            ? 'bg-[#E53E3E]'
                                            : avanceOp.pct >= 100
                                            ? 'bg-[#38A169]'
                                            : avanceOp.pct >= 85
                                            ? 'bg-[#F2A93B]'
                                            : 'bg-[#3182CE]'
                                        }`}
                                        style={{ width: `${Math.min(100, Math.max(0, avanceOp.pct))}%` }}
                                      />
                                    </div>

                                    <div className="flex items-center justify-between text-[10px] font-['IBM_Plex_Mono',monospace] text-[#A0AEC0] flex-wrap gap-1">
                                      <span>
                                        Ant:{' '}
                                        <strong className="text-[#CBD5E0]">
                                          {avanceOp.anterior.toLocaleString('es-PE')}
                                        </strong>{' '}
                                        + Act:{' '}
                                        <strong className="text-[#F6AD55]">
                                          {avanceOp.actual.toLocaleString('es-PE')}
                                        </strong>
                                      </span>
                                      <span>
                                        Total:{' '}
                                        <strong className="text-white">
                                          {avanceOp.acumulado.toLocaleString('es-PE')}
                                        </strong>{' '}
                                        / {avanceOp.meta.toLocaleString('es-PE')} u
                                      </span>
                                    </div>
                                  </div>
                                )}
                              </div>
                            ) : (
                              <div className="relative">
                                <div className="relative">
                                  <input
                                    type="text"
                                    inputMode="numeric"
                                    pattern="[0-9]*"
                                    value={opSuggestMap[cardKey] || ''}
                                    onChange={(e) => {
                                      const val = e.target.value.replace(/\D/g, '');
                                      updateOpSuggest(cardKey, val);
                                      setShowSuggestMap((prev) => ({ ...prev, [cardKey]: true }));
                                    }}
                                    onFocus={() => setShowSuggestMap((prev) => ({ ...prev, [cardKey]: true }))}
                                    onBlur={() => {
                                      setTimeout(() => {
                                        setShowSuggestMap((prev) => ({ ...prev, [cardKey]: false }));
                                        const typed = (opSuggestMapRef.current[cardKey] || '').replace(/\D/g, '').trim();
                                        if (typed) {
                                          const exact = buscarEnCatalogo(catalogo, typed);
                                          if (exact) {
                                            assignOpIfEmpty(m.id, inst, exact.op);
                                            updateOpSuggest(cardKey, '');
                                          }
                                        }
                                      }, 200);
                                    }}
                                    onKeyDown={(e) => {
                                      const allowed = ['Backspace', 'Delete', 'Tab', 'ArrowLeft', 'ArrowRight', 'ArrowUp', 'ArrowDown', 'Enter', 'Escape'];
                                      if (allowed.includes(e.key) || e.ctrlKey || e.metaKey) {
                                        if (e.key === 'Enter') {
                                          e.preventDefault();
                                          const typed = (opSuggestMapRef.current[cardKey] || '').replace(/\D/g, '').trim();
                                          if (typed) {
                                            const exact = buscarEnCatalogo(catalogo, typed);
                                            const selected = exact ? exact.op : matchingSuggs.length > 0 ? matchingSuggs[0].op : typed;
                                            updateTurnoMaquina(m.id, inst, { op: selected, modeloIdx: -1 });
                                            updateOpSuggest(cardKey, '');
                                            setShowSuggestMap((prev) => ({ ...prev, [cardKey]: false }));
                                          }
                                        }
                                        return;
                                      }
                                      if (!/[0-9]/.test(e.key)) {
                                        e.preventDefault();
                                      }
                                    }}
                                    placeholder="Escribe números de OP (ej. 10234)..."
                                    autoComplete="off"
                                    className="w-full py-1.5 px-2.5 pr-8 rounded-lg border border-[#4A5568] text-sm font-['IBM_Plex_Mono',monospace] bg-[#232A38] text-white outline-none focus:border-[#F2A93B] focus:ring-1 focus:ring-[#F2A93B]/30"
                                  />
                                  {opSuggestMap[cardKey] && (
                                    <button
                                      type="button"
                                      onClick={() => {
                                        updateOpSuggest(cardKey, '');
                                        setShowSuggestMap((prev) => ({ ...prev, [cardKey]: false }));
                                      }}
                                      className="absolute right-2 top-1/2 -translate-y-1/2 text-[#A0AEC0] hover:text-white p-1 rounded"
                                      title="Borrar"
                                    >
                                      <X size={13} />
                                    </button>
                                  )}
                                </div>
                                {showSuggestMap[cardKey] && queryDigits !== '' && (
                                  <div className="absolute z-40 left-0 right-0 mt-1 bg-[#1A202C] border border-[#4A5568] rounded-xl max-h-56 overflow-y-auto shadow-2xl overflow-hidden divide-y divide-[#2D3748]">
                                    {matchingSuggs.length > 0 ? (
                                      <>
                                        <div className="px-2.5 py-1 bg-[#232A38] flex items-center justify-between text-[10px] text-[#A0AEC0]">
                                          <span className="font-semibold uppercase tracking-wider text-[#CBD5E0]">
                                            Catálogo ({matchingSuggs.length})
                                          </span>
                                          <span>Toca para asignar</span>
                                        </div>
                                        {matchingSuggs.map((item) => (
                                          <button
                                            key={item.op}
                                            type="button"
                                            onMouseDown={(e) => {
                                              e.preventDefault();
                                              updateTurnoMaquina(m.id, inst, { op: item.op, modeloIdx: -1 });
                                              updateOpSuggest(cardKey, '');
                                              setShowSuggestMap((prev) => ({ ...prev, [cardKey]: false }));
                                            }}
                                            onClick={() => {
                                              if (!(opSuggestMapRef.current[cardKey] || '')) return;
                                              updateTurnoMaquina(m.id, inst, { op: item.op, modeloIdx: -1 });
                                              updateOpSuggest(cardKey, '');
                                              setShowSuggestMap((prev) => ({ ...prev, [cardKey]: false }));
                                            }}
                                            className="w-full text-left py-2 px-2.5 hover:bg-[#232A38] active:bg-[#2D3748] text-xs block text-white transition-colors cursor-pointer group"
                                          >
                                            <div className="flex items-center justify-between gap-1.5 mb-0.5">
                                              <div className="flex items-center gap-1.5 flex-wrap">
                                                <span className="font-bold text-[#F2A93B] group-hover:text-[#F6AD55] font-['IBM_Plex_Mono',monospace] text-xs px-1.5 py-0.2 rounded bg-[#232A38] border border-[#4A5568]">
                                                  {item.op}
                                                </span>
                                                {item.cantidadTotal && Number(item.cantidadTotal) > 0 ? (
                                                  <span className="text-[#F6AD55] font-['IBM_Plex_Mono',monospace] text-[10px] font-bold bg-[#1A202C] px-1.5 py-0.2 rounded border border-[#4A5568]">
                                                    {Number(item.cantidadTotal).toLocaleString('es-PE')} u
                                                  </span>
                                                ) : null}
                                              </div>
                                              <div className="flex items-center gap-1">
                                                {item.modelos && item.modelos.length > 1 && (
                                                  <span className="text-[9px] px-1 py-0.2 rounded bg-[#F2A93B]/20 border border-[#F2A93B]/40 text-[#F6AD55] font-bold">
                                                    {item.modelos.length} mod.
                                                  </span>
                                                )}
                                                <span className="text-[#A0AEC0] text-[10px] truncate max-w-[120px]">
                                                  {item.cliente || 'Sin cliente'}
                                                </span>
                                              </div>
                                            </div>
                                            <div className="text-[#CBD5E0] text-[11px] truncate">
                                              {descripcionCorta(item)}
                                            </div>
                                          </button>
                                        ))}
                                      </>
                                    ) : (
                                      <button
                                        type="button"
                                        onMouseDown={(e) => {
                                          e.preventDefault();
                                          updateTurnoMaquina(m.id, inst, { op: queryDigits, modeloIdx: -1 });
                                          updateOpSuggest(cardKey, '');
                                          setShowSuggestMap((prev) => ({ ...prev, [cardKey]: false }));
                                        }}
                                        onClick={() => {
                                          if (!(opSuggestMapRef.current[cardKey] || '')) return;
                                          updateTurnoMaquina(m.id, inst, { op: queryDigits, modeloIdx: -1 });
                                          updateOpSuggest(cardKey, '');
                                          setShowSuggestMap((prev) => ({ ...prev, [cardKey]: false }));
                                        }}
                                        className="w-full text-left p-2.5 hover:bg-[#232A38] text-xs block text-white cursor-pointer"
                                      >
                                        <div className="text-[#F2A93B] font-bold font-mono">
                                          + Asignar OP {queryDigits} (manual)
                                        </div>
                                        <div className="text-[10px] text-[#A0AEC0] mt-0.5">
                                          No está en el catálogo, pero puedes asignarla directamente a esta máquina.
                                        </div>
                                      </button>
                                    )}
                                  </div>
                                )}
                              </div>
                            )}
                          </div>

                          {/* Pliego selector for PP machines: compact touch row */}
                          {m.tipoProducto === 'pp' && (
                            <div className="p-1.5 bg-[#232A38] rounded-lg border border-[#4A5568]">
                              <span className="text-[10px] font-semibold text-[#CBD5E0] block mb-1 uppercase tracking-wide">
                                Pliego (PP):
                              </span>
                              <div className="flex gap-1 flex-wrap">
                                <button
                                  type="button"
                                  onClick={() => updateTurnoMaquina(m.id, inst, { pliego: '' })}
                                  className={`py-1 px-2 rounded text-[11px] font-bold cursor-pointer ${
                                    !t.pliego ? 'bg-[#F2A93B] text-[#12161F]' : 'text-[#CBD5E0] bg-[#1A202C]'
                                  }`}
                                >
                                  Único
                                </button>
                                <button
                                  type="button"
                                  onClick={() => updateTurnoMaquina(m.id, inst, { pliego: 'Tira' })}
                                  className={`py-1 px-2 rounded text-[11px] font-bold cursor-pointer ${
                                    t.pliego === 'Tira' ? 'bg-[#F2A93B] text-[#12161F]' : 'text-[#CBD5E0] bg-[#1A202C]'
                                  }`}
                                >
                                  Tira
                                </button>
                                <button
                                  type="button"
                                  onClick={() => updateTurnoMaquina(m.id, inst, { pliego: 'Retira' })}
                                  className={`py-1 px-2 rounded text-[11px] font-bold cursor-pointer ${
                                    t.pliego === 'Retira' ? 'bg-[#F2A93B] text-[#12161F]' : 'text-[#CBD5E0] bg-[#1A202C]'
                                  }`}
                                >
                                  Retira
                                </button>
                                {[1, 2, 3, 4, 5, 6, 7, 8, 9, 10].map((pn) => (
                                  <button
                                    key={pn}
                                    type="button"
                                    onClick={() => updateTurnoMaquina(m.id, inst, { pliego: pn })}
                                    className={`py-1 px-2 rounded text-[11px] font-bold font-['IBM_Plex_Mono',monospace] cursor-pointer ${
                                      t.pliego === pn ? 'bg-[#F2A93B] text-[#12161F]' : 'text-[#CBD5E0] bg-[#1A202C]'
                                    }`}
                                  >
                                    P{pn}
                                  </button>
                                ))}
                              </div>
                            </div>
                          )}

                          {/* Mode selector if Vasos y Envases */}
                          {esVasos && (
                            <div className="flex gap-1 p-0.5 bg-[#232A38] rounded-lg border border-[#4A5568]">
                              <button
                                type="button"
                                onClick={() => setModoCantidadMap((prev) => ({ ...prev, [cardKey]: 'total' }))}
                                className={`flex-1 py-1 px-2 rounded text-[11px] font-bold cursor-pointer ${
                                  modo === 'total'
                                    ? 'bg-[#F2A93B] text-[#12161F] shadow-sm'
                                    : 'text-[#CBD5E0]'
                                }`}
                              >
                                UND Totales
                              </button>
                              <button
                                type="button"
                                onClick={() => setModoCantidadMap((prev) => ({ ...prev, [cardKey]: 'caja' }))}
                                className={`flex-1 py-1 px-2 rounded text-[11px] font-bold cursor-pointer ${
                                  modo === 'caja'
                                    ? 'bg-[#F2A93B] text-[#12161F] shadow-sm'
                                    : 'text-[#CBD5E0]'
                                }`}
                              >
                                UND × Caja
                              </button>
                            </div>
                          )}

                          {/* Production registration input box: compact and guaranteed no overflow */}
                          {(() => {
                            const uVal = parseInt(undInputs[cardKey] || '', 10) || 0;
                            const cVal = parseInt(cajasInputs[cardKey] || '', 10) || 0;
                            const totalCajasCalculado = uVal * cVal;

                            return (
                              <div className="p-2 bg-[#232A38] rounded-lg border border-[#2D3748] space-y-2">
                                <div className="flex items-center gap-1.5 w-full">
                                  {esVasos && modo === 'caja' ? (
                                    <>
                                      <input
                                        ref={(el) => {
                                          qtyInputRefs.current[cardKey] = el;
                                        }}
                                        type="number"
                                        inputMode="numeric"
                                        min="0"
                                        value={undInputs[cardKey] || ''}
                                        onChange={(e) => setUndInputs((prev) => ({ ...prev, [cardKey]: e.target.value }))}
                                        onKeyDown={(e) => {
                                          if (e.key === 'Enter') {
                                            e.preventDefault();
                                            handleRegistrarProduccion(m, inst);
                                          }
                                        }}
                                        placeholder="Und/caja"
                                        className="min-w-0 flex-1 py-1.5 px-2 rounded-lg border border-[#4A5568] text-xs sm:text-sm font-['IBM_Plex_Mono',monospace] bg-[#1A202C] text-white"
                                      />
                                      <input
                                        type="number"
                                        inputMode="numeric"
                                        min="0"
                                        value={cajasInputs[cardKey] || ''}
                                        onChange={(e) => setCajasInputs((prev) => ({ ...prev, [cardKey]: e.target.value }))}
                                        onKeyDown={(e) => {
                                          if (e.key === 'Enter') {
                                            e.preventDefault();
                                            handleRegistrarProduccion(m, inst);
                                          }
                                        }}
                                        placeholder="Cajas"
                                        className="min-w-0 flex-1 py-1.5 px-2 rounded-lg border border-[#4A5568] text-xs sm:text-sm font-['IBM_Plex_Mono',monospace] bg-[#1A202C] text-white"
                                      />
                                    </>
                                  ) : (
                                    <input
                                      ref={(el) => {
                                        qtyInputRefs.current[cardKey] = el;
                                      }}
                                      type="number"
                                      inputMode="numeric"
                                      min="0"
                                      value={cantInputs[cardKey] || ''}
                                      onChange={(e) => setCantInputs((prev) => ({ ...prev, [cardKey]: e.target.value }))}
                                      onKeyDown={(e) => {
                                        if (e.key === 'Enter') {
                                          e.preventDefault();
                                          handleRegistrarProduccion(m, inst);
                                        }
                                      }}
                                      placeholder="Cantidad"
                                      className="min-w-0 flex-1 py-1.5 px-2.5 rounded-lg border border-[#4A5568] text-xs sm:text-sm font-['IBM_Plex_Mono',monospace] bg-[#1A202C] text-white"
                                    />
                                  )}

                                  <input
                                    type="number"
                                    inputMode="numeric"
                                    min="0"
                                    value={mermaInputs[cardKey] || ''}
                                    onChange={(e) => setMermaInputs((prev) => ({ ...prev, [cardKey]: e.target.value }))}
                                    onKeyDown={(e) => {
                                      if (e.key === 'Enter') {
                                        e.preventDefault();
                                        handleRegistrarProduccion(m, inst);
                                      }
                                    }}
                                    placeholder="Merma"
                                    className="min-w-0 w-16 sm:w-20 py-1.5 px-2 rounded-lg border border-[#4A5568] text-xs sm:text-sm font-['IBM_Plex_Mono',monospace] bg-[#1A202C] text-white"
                                  />

                                  <button
                                    type="button"
                                    onPointerDown={(e) => e.preventDefault()}
                                    onMouseDown={(e) => e.preventDefault()}
                                    onClick={() => handleRegistrarProduccion(m, inst)}
                                    className="w-9 h-8 sm:w-10 sm:h-9 bg-[#F2A93B] text-[#12161F] rounded-lg cursor-pointer hover:brightness-105 active:scale-95 transition-all shadow-sm shrink-0 flex items-center justify-center font-bold"
                                    title="Registrar avance"
                                    aria-label="Registrar avance"
                                  >
                                    <Plus size={18} strokeWidth={2.5} />
                                  </button>
                                </div>

                                {/* Sumatoria / Multiplicación calculada para UND x Caja */}
                                {esVasos && modo === 'caja' && (
                                  <div className="flex items-center justify-between px-2 py-1 rounded bg-[#1A202C] border border-[#2D3748] text-xs font-['IBM_Plex_Mono',monospace]">
                                    <span className="text-[#A0AEC0] text-[11px]">Total cálculo:</span>
                                    <span className="font-bold text-[#F2A93B] tabular-nums">
                                      {uVal > 0 && cVal > 0 ? (
                                        <>
                                          <span className="text-[#A0AEC0] font-normal text-[11px]">
                                            {uVal.toLocaleString('es-PE')} × {cVal.toLocaleString('es-PE')} ={' '}
                                          </span>
                                          <span className="text-[#F6AD55] font-black">
                                            {totalCajasCalculado.toLocaleString('es-PE')}
                                          </span>{' '}
                                          u
                                        </>
                                      ) : (
                                        <span className="text-[#718096]">= 0 u</span>
                                      )}
                                    </span>
                                  </div>
                                )}
                              </div>
                            );
                          })()}

                          {/* Records History List for this machine */}
                          {t.registros && t.registros.length > 0 && (
                            <div className="space-y-1 pt-1">
                              <span className="text-[10px] font-bold text-[#CBD5E0] uppercase tracking-wide block">
                                Avances registrados ({t.registros.length})
                              </span>
                              <div className="space-y-1 max-h-40 overflow-y-auto">
                                {t.registros.map((r, regIdx) => {
                                  const descLimpia = (r.descripcion || '').replace(/^[^A-Za-zÁÉÍÓÚÑÜáéíóúñü]+/, '').trim();
                                  const obsReg = (r.observacion || '').trim();

                                  return (
                                    <div
                                      key={r.id}
                                      className="py-1 px-2 rounded-lg bg-[#232A38] border border-[#2D3748] space-y-0.5 text-xs"
                                    >
                                      <div className="flex items-center justify-between gap-1.5">
                                        <div className="min-w-0 flex-1 truncate text-[#CBD5E0]">
                                          <span className="text-[#A0AEC0] font-['IBM_Plex_Mono',monospace] text-[10px] font-bold mr-1.5">
                                            #{regIdx + 1}
                                          </span>
                                          <strong className="text-white font-['IBM_Plex_Mono',monospace]">{r.op || 'Sin OP'}</strong>
                                          {descLimpia && ` — ${descLimpia}`}
                                        </div>
                                        <div className="flex items-center gap-1.5 shrink-0">
                                          <span className="font-['IBM_Plex_Mono',monospace] font-bold text-[#F2A93B] tabular-nums text-xs">
                                            +{r.cantidad.toLocaleString('es-PE')}
                                          </span>
                                          {r.merma > 0 && (
                                            <span className="text-[#E53E3E] text-[10px]">
                                              (-{r.merma})
                                            </span>
                                          )}
                                          <button
                                            type="button"
                                            onClick={() => handleEliminarRegistro(m.id, inst, r.id)}
                                            className="p-1 text-[#E53E3E] hover:bg-[#E53E3E]/20 rounded cursor-pointer"
                                            title="Eliminar registro"
                                          >
                                            <Trash2 size={13} />
                                          </button>
                                        </div>
                                      </div>
                                      {obsReg && (
                                        <div className="flex items-center justify-between gap-1.5 pl-4 text-[10.5px] text-[#F6AD55]">
                                          <span className="truncate">📝 {obsReg}</span>
                                          <button
                                            type="button"
                                            onClick={() => handleLimpiarObservacionRegistro(m.id, inst, r.id)}
                                            className="shrink-0 text-[#A0AEC0] hover:text-[#FC8181] cursor-pointer px-1"
                                            title="Quitar observación de este avance"
                                          >
                                            ✕
                                          </button>
                                        </div>
                                      )}
                                    </div>
                                  );
                                })}
                              </div>
                            </div>
                          )}

                          {/* Quitar esta tarjeta si es Multi-OP y hay más de 1 tarjeta */}
                          {m.multiOp && instancias.length > 1 && (
                            <button
                              type="button"
                              onClick={() => handleEliminarInstancia(m, inst)}
                              className="w-full mt-2 py-1.5 px-3 rounded-lg border border-[#E53E3E] text-[#E53E3E] hover:bg-[#E53E3E]/10 text-xs font-semibold cursor-pointer transition-colors"
                            >
                              ✕ Quitar esta tarjeta ({cardNombre})
                            </button>
                          )}
                        </div>
                      )}
                    </div>
                  );
                })}

                {/* Si la máquina tiene Multi-OP activado, botón para agregar otra tarjeta */}
                {m.multiOp && (
                  <div className="col-span-full md:col-span-2 xl:col-span-3">
                    <button
                      type="button"
                      onClick={() => handleAgregarInstancia(m)}
                      className="w-full max-w-full bg-[#1A202C] hover:bg-[#232A38] text-[#F6AD55] border border-dashed border-[#F2A93B]/60 p-2.5 rounded-xl text-xs font-bold cursor-pointer transition-all flex items-center justify-center gap-1.5 shadow-sm truncate"
                    >
                      <Plus size={14} className="shrink-0" />
                      <span className="truncate">+ Agregar OP a {m.nombre} (nueva tarjeta)</span>
                    </button>
                  </div>
                )}
              </React.Fragment>
            );
          })}
        </div>
      )}

      {/* ============================================================== */}
      {/* DESKTOP FLOATING BAR: Sleek, compact 1-line docked bar at bottom-0 */}
      {/* ============================================================== */}
      <div className="hidden md:block fixed bottom-0 left-0 right-0 bg-[#1A202C]/95 backdrop-blur-md border-t border-[#F2A93B] z-30 shadow-2xl">
        <div className="max-w-[1440px] mx-auto px-4 lg:px-6 py-2 flex items-center justify-between gap-3">
          <div className="text-xs text-[#CBD5E0] flex items-center gap-2">
            <span>Reportes de Turno:</span>
            <strong className="text-[#F2A93B] font-['IBM_Plex_Mono',monospace]">
              {totalProducidoGeneral.toLocaleString('es-PE')} u producidas
            </strong>
          </div>
          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={handleCopiarReporteWsp}
              className="flex items-center gap-1.5 bg-[#232A38] border border-[#4A5568] text-white py-1 px-3 rounded-lg text-xs font-semibold cursor-pointer hover:bg-[#2D3748]"
            >
              <Share2 size={13} className="text-[#38A169]" />
              <span>Copiar WhatsApp</span>
            </button>
            <button
              type="button"
              onClick={handleEnviarActivacionWsp}
              className="flex items-center gap-1.5 bg-[#232A38] border border-[#93C5FD] text-[#93C5FD] py-1 px-3 rounded-lg text-xs font-semibold cursor-pointer hover:bg-[#2D3748]"
            >
              <Share2 size={13} />
              <span>Enviar Activación</span>
            </button>
            <button
              type="button"
              onClick={handleActivacionExcel}
              className="flex items-center gap-1.5 bg-[#F2A93B] text-[#12161F] py-1 px-3 rounded-lg text-xs font-bold uppercase font-['Oswald',sans-serif] tracking-wider cursor-pointer hover:brightness-105"
            >
              <FileSpreadsheet size={13} />
              <span>Activación Excel</span>
            </button>
            <button
              type="button"
              onClick={handleActivacionPdf}
              className="flex items-center gap-1.5 bg-[#232A38] text-white border border-[#4A5568] py-1 px-3 rounded-lg text-xs font-semibold cursor-pointer hover:bg-[#2D3748]"
            >
              <Printer size={13} />
              <span>Activación PDF</span>
            </button>
          </div>
        </div>
      </div>

      {/* ============================================================== */}
      {/* MOBILE REPORT TOGGLE DOCK: Never permanently covers cards! */}
      {/* A single sleek compact floating pill button that opens reports when tapped */}
      {/* ============================================================== */}
      <div className="md:hidden fixed bottom-[58px] left-3 right-3 z-30 pointer-events-none">
        {reportesAbiertosMobile ? (
          <div className="bg-[#1A202C] border-2 border-[#F2A93B] rounded-2xl p-3 shadow-2xl space-y-2 pointer-events-auto animate-in slide-in-from-bottom-2 duration-150">
            <div className="flex items-center justify-between pb-1.5 border-b border-[#2D3748]">
              <span className="text-xs font-bold text-white uppercase font-['Oswald',sans-serif] tracking-wide flex items-center gap-1.5">
                <Share2 size={14} className="text-[#F2A93B]" />
                Reportes y Activación
              </span>
              <button
                type="button"
                onClick={() => setReportesAbiertosMobile(false)}
                className="text-[#CBD5E0] hover:text-white p-1 rounded-lg bg-[#232A38]"
              >
                <X size={15} />
              </button>
            </div>
            <div className="grid grid-cols-2 gap-2">
              <button
                type="button"
                onClick={() => {
                  handleCopiarReporteWsp();
                  setReportesAbiertosMobile(false);
                }}
                className="flex items-center justify-center gap-1.5 bg-[#232A38] border border-[#4A5568] text-white py-2 px-2 rounded-xl text-xs font-semibold active:scale-95"
              >
                <Share2 size={13} className="text-[#38A169]" />
                <span>Copiar WhatsApp</span>
              </button>
              <button
                type="button"
                onClick={() => {
                  handleEnviarActivacionWsp();
                  setReportesAbiertosMobile(false);
                }}
                className="flex items-center justify-center gap-1.5 bg-[#232A38] border border-[#93C5FD] text-[#93C5FD] py-2 px-2 rounded-xl text-xs font-semibold active:scale-95"
              >
                <Share2 size={13} />
                <span>Enviar WSP</span>
              </button>
              <button
                type="button"
                onClick={() => {
                  handleActivacionExcel();
                  setReportesAbiertosMobile(false);
                }}
                className="flex items-center justify-center gap-1.5 bg-[#F2A93B] text-[#12161F] py-2 px-2 rounded-xl text-xs font-bold uppercase font-['Oswald',sans-serif] active:scale-95 shadow-sm"
              >
                <FileSpreadsheet size={14} />
                <span>Activación Excel</span>
              </button>
              <button
                type="button"
                onClick={() => {
                  handleActivacionPdf();
                  setReportesAbiertosMobile(false);
                }}
                className="flex items-center justify-center gap-1.5 bg-[#232A38] text-white border border-[#4A5568] py-2 px-2 rounded-xl text-xs font-semibold active:scale-95"
              >
                <Printer size={14} />
                <span>Activación PDF</span>
              </button>
            </div>
          </div>
        ) : (
          <div className="flex justify-end">
            <button
              type="button"
              onClick={() => setReportesAbiertosMobile(true)}
              className="pointer-events-auto flex items-center gap-2 bg-[#F2A93B] text-[#12161F] py-2 px-3.5 rounded-full text-xs font-bold uppercase font-['Oswald',sans-serif] tracking-wider shadow-xl shadow-[#F2A93B]/25 active:scale-95 transition-all border border-[#F2A93B]"
            >
              <Share2 size={14} />
              <span>Reportes / WhatsApp</span>
            </button>
          </div>
        )}
      </div>
      {/* Modal Historial de OP en Turnos Anteriores */}
      {opHistorialAbierta && (
        <HistorialOpModal
          op={opHistorialAbierta.op}
          initialModeloIdx={opHistorialAbierta.modeloIdx}
          onClose={() => setOpHistorialAbierta(null)}
        />
      )}

      {/* Modal Historial de Máquina en Turnos Anteriores */}
      {maquinaHistorialAbierta && (
        <HistorialMaquinaModal
          maquina={maquinaHistorialAbierta}
          onClose={() => setMaquinaHistorialAbierta(null)}
        />
      )}

      {/* Modal Cargar desde Monitor de Tareo */}
      {modalCargarTareoOpen && (
        <CargarTareoModal onClose={() => setModalCargarTareoOpen(false)} />
      )}
    </div>
  );
};
