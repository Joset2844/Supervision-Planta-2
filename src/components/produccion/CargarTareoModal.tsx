import React, { useState, useRef, useMemo, useEffect } from 'react';
import * as XLSX from 'xlsx';
import {
  X,
  Download,
  RefreshCw,
  Upload,
  FileJson,
  Link2,
  Check,
  Copy,
  AlertCircle,
  Cpu,
  ClipboardList,
  TrendingUp,
  ChevronDown,
  ChevronUp,
  AlertTriangle,
  CheckCircle2,
  Layers,
} from 'lucide-react';
import { useApp } from '../../context/AppContext';
import { STORAGE_KEYS } from '../../services/storage';
import { copiarAlPortapapeles } from '../../services/reports';
import {
  buscarMemoriaModelosTareo,
  calcularRepartoSugerido,
  cargarMemoriaModelosTareo,
  guardarDistribucionModelosTareo,
  guardarMemoriaCompleta,
  guardarModeloUnicoTareo,
} from '../../services/tareoMemoria';
import {
  AnalisisTareoResultado,
  AplicarTareoOpciones,
  ItemOrdenTareoRevisado,
  ItemProdTareoRevisado,
  TAREO_CONFIG_DEFAULT,
  TareoDecisionUsuario,
  TareoFuenteConfig,
  TareoPayloadNormalizado,
  analizarTareoContraTurno,
  aplicarDatosTareoATurno,
  consultarMonitorTareoPorConfig,
  distribuirMermaProporcional,
  normalizarPayloadTareo,
  parsearWorkbookTareo,
} from '../../services/tareoImport';

interface CargarTareoModalProps {
  onClose: () => void;
}

interface EstadoProdUI {
  incluir: boolean;
  accion: 'agregar' | 'reemplazar';
  cantPorModelo: Record<number, number>;
  mermaPorModelo: Record<number, number>;
  mermaEditadaManual: boolean;
  sugeridoPorMemoria?: boolean;
}

interface EstadoOrdenUI {
  incluir: boolean;
  modeloIdx: number;
  sugeridoPorMemoria?: boolean;
}

const CONTRATO_JSON_EJEMPLO = `{
  "fecha": "2026-12-04",
  "turno": "dia",
  "maquinas": [
    { "nombre": "T-01", "codigo": "MAQ01", "area": "vasos_envases", "tipoProducto": "pt", "activa": true }
  ],
  "ordenes": [
    { "maquina": "T-01", "op": "260123", "personal": "JUAN PEREZ", "objetivo": 20000 }
  ],
  "producciones": [
    { "maquina": "T-01", "op": "260123", "cantidad": 10000, "merma": 120, "observacion": "Avance tareo" }
  ]
}`;

export const CargarTareoModal: React.FC<CargarTareoModalProps> = ({ onClose }) => {
  const { maquinas, setMaquinas, turno, setTurno, catalogo, metaTurno, setMetaTurno, showToast } = useApp();

  const [config, setConfig] = useState<TareoFuenteConfig>(() => {
    try {
      const raw = localStorage.getItem(STORAGE_KEYS.TAREO_CONFIG);
      if (raw) {
        return { ...TAREO_CONFIG_DEFAULT, ...JSON.parse(raw) };
      }
    } catch {}
    return TAREO_CONFIG_DEFAULT;
  });

  const [tabOrigen, setTabOrigen] = useState<'url' | 'archivo' | 'json'>('url');
  const [textoJson, setTextoJson] = useState('');
  const [cargando, setCargando] = useState(false);
  const [errorMsg, setErrorMsg] = useState('');
  const [mostrarAyudaFormato, setMostrarAyudaFormato] = useState(false);

  const [payload, setPayload] = useState<TareoPayloadNormalizado | null>(null);
  const [opciones, setOpciones] = useState<AplicarTareoOpciones>({
    cargarMaquinas: true,
    soloActivarImportadas: false,
    cargarOrdenes: true,
    cargarProducciones: true,
    modoProducciones: 'verificar',
  });
  const [aplicarFechaTurno, setAplicarFechaTurno] = useState(false);

  const [prodEstados, setProdEstados] = useState<Record<string, EstadoProdUI>>({});
  const [ordenEstados, setOrdenEstados] = useState<Record<string, EstadoOrdenUI>>({});
  const [forzarModelosProd, setForzarModelosProd] = useState<Record<string, boolean>>({});
  const [forzarModelosOrden, setForzarModelosOrden] = useState<Record<string, boolean>>({});
  const [filtroDetalle, setFiltroDetalle] = useState<'todas' | 'modelos' | 'con_prod' | 'sin_prod'>('todas');

  const fileInputRef = useRef<HTMLInputElement>(null);

  const guardarConfigLocal = (next: TareoFuenteConfig) => {
    setConfig(next);
    try {
      localStorage.setItem(STORAGE_KEYS.TAREO_CONFIG, JSON.stringify(next));
    } catch {}
  };

  const analisis: AnalisisTareoResultado | null = useMemo(() => {
    if (!payload) return null;
    return analizarTareoContraTurno({
      payload,
      maquinasActuales: maquinas,
      turnoActual: turno,
      catalogo,
    });
  }, [payload, maquinas, turno, catalogo]);

  const memoriaModelosRef = useRef(cargarMemoriaModelosTareo());

  // Initialize / sync per-item decisions whenever payload or global mode changes
  useEffect(() => {
    if (!analisis) {
      setProdEstados({});
      setOrdenEstados({});
      return;
    }

    const mem = memoriaModelosRef.current;
    const nextProd: Record<string, EstadoProdUI> = {};
    analisis.producciones.forEach((item) => {
      let incluir = true;
      let accion: 'agregar' | 'reemplazar' = 'agregar';

      if (opciones.modoProducciones === 'verificar') {
        if (item.estado === 'sin_cambios') {
          if (item.faltaDesgloseEnProd) {
            incluir = true;
            accion = 'reemplazar';
          } else {
            incluir = false;
            accion = 'reemplazar';
          }
        } else if (item.estado === 'mayor_en_prod') {
          incluir = false;
          accion = 'reemplazar';
        } else if (item.estado === 'incremento') {
          incluir = item.deltaCantidad > 0 || item.deltaMerma > 0;
          accion = 'agregar';
        } else {
          incluir = true;
          accion = 'agregar';
        }
      } else if (opciones.modoProducciones === 'reemplazar') {
        incluir = true;
        accion = 'reemplazar';
      } else {
        incluir = true;
        accion = 'agregar';
      }

      const cantInit: Record<number, number> = {};
      const mermaInit: Record<number, number> = {};
      const indicesValidos = item.modelosOpciones.map((m) => m.modeloIdx);
      item.modelosOpciones.forEach((m) => {
        cantInit[m.modeloIdx] = 0;
        mermaInit[m.modeloIdx] = 0;
      });

      let sugerido = false;
      const cantObjetivo =
        !incluir
          ? 0
          : accion === 'agregar' && item.estado === 'incremento'
          ? item.deltaCantidad
          : item.tareoCantidad;
      const mermaObjetivo =
        !incluir
          ? 0
          : accion === 'agregar' && item.estado === 'incremento'
          ? item.deltaMerma
          : item.tareoMerma;

      if (incluir && item.requiereCuadrarModelos && cantObjetivo > 0) {
        const entry = buscarMemoriaModelosTareo(
          mem,
          item.maquinaNombre,
          item.codigoMaquina,
          item.opCatalogo || item.op
        );
        const reparto = calcularRepartoSugerido(entry, indicesValidos, cantObjetivo);
        if (reparto) {
          Object.assign(cantInit, reparto);
          sugerido = true;
          if (mermaObjetivo > 0) {
            const dist = item.modelosOpciones.map((mo) => ({
              modeloIdx: mo.modeloIdx,
              cantidad: reparto[mo.modeloIdx] || 0,
            }));
            Object.assign(mermaInit, distribuirMermaProporcional(dist, mermaObjetivo));
          }
        }
      }

      nextProd[item.key] = {
        incluir,
        accion,
        cantPorModelo: cantInit,
        mermaPorModelo: mermaInit,
        mermaEditadaManual: false,
        sugeridoPorMemoria: sugerido,
      };
    });
    setProdEstados(nextProd);

    const nextOrd: Record<string, EstadoOrdenUI> = {};
    analisis.ordenes.forEach((ord) => {
      let modeloPre =
        ord.modeloIdxTareo >= 0
          ? ord.modeloIdxTareo
          : ord.modeloIdxActual >= 0
          ? ord.modeloIdxActual
          : -1;
      let sugerido = false;
      if (modeloPre < 0 && ord.esMultiModelo && ord.tipoProducto !== 'pp') {
        const entry = buscarMemoriaModelosTareo(
          mem,
          ord.maquinaNombre,
          ord.codigoMaquina,
          ord.opCatalogo || ord.op
        );
        if (
          entry &&
          typeof entry.ultimoModeloIdx === 'number' &&
          entry.ultimoModeloIdx >= 0 &&
          ord.modelosOpciones.some((m) => m.modeloIdx === entry.ultimoModeloIdx)
        ) {
          modeloPre = entry.ultimoModeloIdx;
          sugerido = true;
        }
      }
      nextOrd[ord.key] = {
        incluir: true,
        modeloIdx: modeloPre,
        sugeridoPorMemoria: sugerido,
      };
    });
    setOrdenEstados(nextOrd);
  }, [analisis, opciones.modoProducciones]);

  const procesarPayload = (norm: TareoPayloadNormalizado) => {
    const totalItems = norm.maquinas.length + norm.ordenes.length + norm.producciones.length;
    if (totalItems === 0) {
      setErrorMsg('No se encontraron máquinas, órdenes ni cantidades realizadas/merma en los datos recibidos.');
      setPayload(null);
      return;
    }
    setErrorMsg('');
    setForzarModelosProd({});
    setForzarModelosOrden({});
    setFiltroDetalle('todas');
    setPayload(norm);
    setOpciones((prev) => ({
      ...prev,
      cargarMaquinas: norm.maquinas.length > 0 || norm.ordenes.length > 0 || norm.producciones.length > 0,
      cargarOrdenes: norm.ordenes.length > 0 || norm.maquinas.some((m) => !!m.op),
      cargarProducciones: norm.producciones.length > 0,
    }));
    setAplicarFechaTurno(Boolean(norm.fecha || norm.turno));
  };

  const handleConsultarUrl = async () => {
    setErrorMsg('');
    setCargando(true);
    try {
      const res = await consultarMonitorTareoPorConfig(config);
      procesarPayload(res);
    } catch (err: any) {
      setErrorMsg(err?.message || 'No se pudo conectar con la URL indicada');
    } finally {
      setCargando(false);
    }
  };

  const handleLeerArchivo = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    setErrorMsg('');

    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        if (file.name.toLowerCase().endsWith('.json')) {
          const text = evt.target?.result as string;
          procesarPayload(normalizarPayloadTareo(JSON.parse(text)));
        } else {
          const data = new Uint8Array(evt.target?.result as ArrayBuffer);
          const wb = XLSX.read(data, { type: 'array' });
          procesarPayload(parsearWorkbookTareo(wb));
        }
      } catch (err: any) {
        setErrorMsg(err?.message || 'No se pudo leer el archivo seleccionado');
      }
    };

    if (file.name.toLowerCase().endsWith('.json')) {
      reader.readAsText(file);
    } else {
      reader.readAsArrayBuffer(file);
    }
  };

  const handleLeerTextoJson = () => {
    const txt = textoJson.trim();
    if (!txt) {
      setErrorMsg('Pega primero el JSON exportado desde el Monitor de Tareo.');
      return;
    }
    try {
      const parsed = JSON.parse(txt);
      procesarPayload(normalizarPayloadTareo(parsed));
    } catch {
      setErrorMsg('El texto pegado no es un JSON válido.');
    }
  };

  const getObjetivosItem = (item: ItemProdTareoRevisado, est?: EstadoProdUI) => {
    if (!est || !est.incluir) return { cantidadObjetivo: 0, mermaObjetivo: 0 };
    if (est.accion === 'agregar' && item.estado === 'incremento') {
      return {
        cantidadObjetivo: item.deltaCantidad,
        mermaObjetivo: item.deltaMerma,
      };
    }
    return {
      cantidadObjetivo: item.tareoCantidad,
      mermaObjetivo: item.tareoMerma,
    };
  };

  const actualizarCantModelo = (
    item: ItemProdTareoRevisado,
    modeloIdx: number,
    valorBruto: number
  ) => {
    setProdEstados((prev) => {
      const est = prev[item.key];
      if (!est) return prev;
      const { cantidadObjetivo, mermaObjetivo } = getObjetivosItem(item, est);

      const sumaOtros = item.modelosOpciones.reduce((acc, mo) => {
        if (mo.modeloIdx === modeloIdx) return acc;
        return acc + (est.cantPorModelo[mo.modeloIdx] || 0);
      }, 0);

      const maxPermitido = Math.max(0, cantidadObjetivo - sumaOtros);
      const valClamped = Math.min(Math.max(0, Math.round(valorBruto)), maxPermitido);

      const nextCant = { ...est.cantPorModelo, [modeloIdx]: valClamped };
      let nextMerma = est.mermaPorModelo;

      if (!est.mermaEditadaManual && mermaObjetivo > 0) {
        const dist = item.modelosOpciones.map((mo) => ({
          modeloIdx: mo.modeloIdx,
          cantidad: nextCant[mo.modeloIdx] || 0,
        }));
        nextMerma = distribuirMermaProporcional(dist, mermaObjetivo);
      }

      return {
        ...prev,
        [item.key]: {
          ...est,
          cantPorModelo: nextCant,
          mermaPorModelo: nextMerma,
          sugeridoPorMemoria: false,
        },
      };
    });
  };

  const aplicarSugerenciaMemoriaItem = (item: ItemProdTareoRevisado) => {
    const entry = buscarMemoriaModelosTareo(
      memoriaModelosRef.current,
      item.maquinaNombre,
      item.codigoMaquina,
      item.opCatalogo || item.op
    );
    if (!entry) return;
    setProdEstados((prev) => {
      const est = prev[item.key];
      if (!est) return prev;
      const { cantidadObjetivo, mermaObjetivo } = getObjetivosItem(item, est);
      if (cantidadObjetivo <= 0) return prev;
      const reparto = calcularRepartoSugerido(
        entry,
        item.modelosOpciones.map((m) => m.modeloIdx),
        cantidadObjetivo
      );
      if (!reparto) return prev;
      const nextMerma =
        mermaObjetivo > 0
          ? distribuirMermaProporcional(
              item.modelosOpciones.map((mo) => ({
                modeloIdx: mo.modeloIdx,
                cantidad: reparto[mo.modeloIdx] || 0,
              })),
              mermaObjetivo
            )
          : est.mermaPorModelo;
      return {
        ...prev,
        [item.key]: {
          ...est,
          cantPorModelo: reparto,
          mermaPorModelo: nextMerma,
          mermaEditadaManual: false,
          sugeridoPorMemoria: true,
        },
      };
    });
  };

  const actualizarMermaModelo = (
    item: ItemProdTareoRevisado,
    modeloIdx: number,
    valorBruto: number
  ) => {
    setProdEstados((prev) => {
      const est = prev[item.key];
      if (!est) return prev;
      const { mermaObjetivo } = getObjetivosItem(item, est);

      const sumaOtras = item.modelosOpciones.reduce((acc, mo) => {
        if (mo.modeloIdx === modeloIdx) return acc;
        return acc + (est.mermaPorModelo[mo.modeloIdx] || 0);
      }, 0);

      const maxPermitido = Math.max(0, mermaObjetivo - sumaOtras);
      const valClamped = Math.min(Math.max(0, Math.round(valorBruto)), maxPermitido);

      return {
        ...prev,
        [item.key]: {
          ...est,
          mermaEditadaManual: true,
          mermaPorModelo: { ...est.mermaPorModelo, [modeloIdx]: valClamped },
        },
      };
    });
  };

  const limpiarModelosItem = (item: ItemProdTareoRevisado) => {
    setProdEstados((prev) => {
      const est = prev[item.key];
      if (!est) return prev;
      const cZero: Record<number, number> = {};
      const mZero: Record<number, number> = {};
      item.modelosOpciones.forEach((mo) => {
        cZero[mo.modeloIdx] = 0;
        mZero[mo.modeloIdx] = 0;
      });
      return {
        ...prev,
        [item.key]: {
          ...est,
          cantPorModelo: cZero,
          mermaPorModelo: mZero,
          mermaEditadaManual: false,
          sugeridoPorMemoria: false,
        },
      };
    });
  };

  const itemDebeCuadrarModelos = (item: ItemProdTareoRevisado) => {
    if (!item.esMultiModelo) return false;
    if (item.requiereCuadrarModelos) return true;
    return Boolean(forzarModelosProd[item.key]);
  };

  // Orders without production (so every machine with 0 production / solo OP appears in the main detail list)
  const ordenesSinProd = useMemo(() => {
    if (!analisis) return [] as ItemOrdenTareoRevisado[];
    return analisis.ordenes.filter((ord) => {
      if (!opciones.cargarProducciones) return true;
      return !ord.tieneProduccionAsociada;
    });
  }, [analisis, opciones.cargarProducciones]);

  // Determine orders that need model selection (either because no active production, or production was unchecked)
  const ordenesQueRequierenRevision = useMemo(() => {
    if (!analisis || !opciones.cargarOrdenes) return [] as ItemOrdenTareoRevisado[];
    return analisis.ordenes.filter((ord) => {
      if (!ord.esMultiModelo || ord.modeloIdxTareo >= 0) return false;
      if (ord.tipoProducto === 'pp' && !forzarModelosOrden[ord.key]) return false;
      // Check if an included production item already covers this (maquina, op) with cantidadObjetivo > 0
      const prodCubierta =
        opciones.cargarProducciones &&
        analisis.producciones.some((p) => {
          const est = prodEstados[p.key];
          if (!est || !est.incluir) return false;
          const { cantidadObjetivo } = getObjetivosItem(p, est);
          if (cantidadObjetivo <= 0) return false;
          return p.key.startsWith(`${ord.key}||`);
        });
      return !prodCubierta;
    });
  }, [analisis, opciones.cargarOrdenes, opciones.cargarProducciones, prodEstados, forzarModelosOrden]);

  // Validation: check any pending multi-model balance or model choice
  const erroresValidacion = useMemo(() => {
    if (!analisis) return [] as string[];
    const errs: string[] = [];

    if (opciones.cargarProducciones) {
      analisis.producciones.forEach((item) => {
        const est = prodEstados[item.key];
        if (!est || !est.incluir || !itemDebeCuadrarModelos(item)) return;
        const { cantidadObjetivo, mermaObjetivo } = getObjetivosItem(item, est);
        if (cantidadObjetivo > 0) {
          const asignado = item.modelosOpciones.reduce(
            (s, mo) => s + (est.cantPorModelo[mo.modeloIdx] || 0),
            0
          );
          if (asignado !== cantidadObjetivo) {
            const faltante = cantidadObjetivo - asignado;
            errs.push(
              `${item.maquinaNombre} · OP ${item.opCatalogo || item.op}: falta cuadrar ${faltante.toLocaleString('es-PE')} u entre sus modelos`
            );
          }
        } else if (mermaObjetivo > 0) {
          const mermaAsig = item.modelosOpciones.reduce(
            (s, mo) => s + (est.mermaPorModelo[mo.modeloIdx] || 0),
            0
          );
          if (mermaAsig !== mermaObjetivo) {
            errs.push(
              `${item.maquinaNombre} · OP ${item.opCatalogo || item.op}: falta cuadrar ${mermaObjetivo - mermaAsig} de merma entre sus modelos`
            );
          }
        }
      });
    }

    if (opciones.cargarOrdenes) {
      ordenesQueRequierenRevision.forEach((ord) => {
        const estOrd = ordenEstados[ord.key];
        if (estOrd && !estOrd.incluir) return;
        if (!estOrd || estOrd.modeloIdx < 0) {
          errs.push(`${ord.maquinaNombre} · OP ${ord.opCatalogo || ord.op}: elige qué modelo está en producción`);
        }
      });
    }

    return errs;
  }, [analisis, opciones.cargarProducciones, opciones.cargarOrdenes, prodEstados, ordenesQueRequierenRevision, ordenEstados, forzarModelosProd]);

  const estadisticasPreview = useMemo(() => {
    if (!payload || !analisis) return null;
    let totalCantPorAplicar = 0;
    let totalMermaPorAplicar = 0;
    let registrosAAplicar = 0;

    analisis.producciones.forEach((item) => {
      const est = prodEstados[item.key];
      if (!est || !est.incluir) return;
      const { cantidadObjetivo, mermaObjetivo } = getObjetivosItem(item, est);
      if (cantidadObjetivo > 0 || mermaObjetivo > 0) {
        registrosAAplicar++;
        totalCantPorAplicar += cantidadObjetivo;
        totalMermaPorAplicar += mermaObjetivo;
      }
    });

    return {
      maquinas: payload.maquinas.length,
      ordenes: payload.ordenes.length,
      producciones: payload.producciones.length,
      registrosAAplicar,
      totalCantPorAplicar,
      totalMermaPorAplicar,
      nuevos: analisis.resumen.nuevos,
      incrementos: analisis.resumen.incrementos,
      sinCambios: analisis.resumen.sinCambios,
      mayoresEnProd: analisis.resumen.mayoresEnProd,
    };
  }, [payload, analisis, prodEstados]);

  const handleAplicar = () => {
    if (!payload || !analisis) return;
    if (!opciones.cargarMaquinas && !opciones.cargarOrdenes && !opciones.cargarProducciones) {
      setErrorMsg('Marca al menos una sección para cargar (Máquinas, OP en Producción o Cantidades/Merma).');
      return;
    }
    if (erroresValidacion.length > 0) {
      setErrorMsg(erroresValidacion[0]);
      return;
    }

    const decisiones: TareoDecisionUsuario = {
      soloOrdenesPorClave: {},
      produccionesPorClave: {},
    };

    Object.entries(ordenEstados).forEach(([k, est]) => {
      decisiones.soloOrdenesPorClave![k] = {
        incluir: est.incluir,
        modeloIdx: est.modeloIdx,
      };
    });

    analisis.producciones.forEach((item) => {
      const est = prodEstados[item.key];
      if (!est) return;
      const { cantidadObjetivo, mermaObjetivo } = getObjetivosItem(item, est);

      let distribucionModelos = undefined;
      if (itemDebeCuadrarModelos(item) && est.incluir && (cantidadObjetivo > 0 || mermaObjetivo > 0)) {
        distribucionModelos = item.modelosOpciones.map((mo) => ({
          modeloIdx: mo.modeloIdx,
          cantidad: est.cantPorModelo[mo.modeloIdx] || 0,
          merma: est.mermaPorModelo[mo.modeloIdx] || 0,
        }));
      }

      decisiones.produccionesPorClave![item.key] = {
        incluir: est.incluir,
        accion: est.accion,
        cantidadObjetivo,
        mermaObjetivo,
        distribucionModelos,
      };
    });

    const { maquinasSiguientes, turnoSiguiente, resumen } = aplicarDatosTareoATurno({
      payload,
      opciones,
      maquinasActuales: maquinas,
      turnoActual: turno,
      catalogo,
      decisiones,
    });

    // Persist smart memory of multi-model splits & chosen single models
    const nextMem = { ...memoriaModelosRef.current };
    let memModificada = false;

    analisis.ordenes.forEach((ord) => {
      const estOrd = ordenEstados[ord.key];
      if (estOrd && estOrd.incluir && ord.esMultiModelo && estOrd.modeloIdx >= 0) {
        guardarModeloUnicoTareo(nextMem, {
          maquinaNombre: ord.maquinaNombre,
          codigoMaquina: ord.codigoMaquina,
          op: ord.opCatalogo || ord.op,
          modeloIdx: estOrd.modeloIdx,
        });
        memModificada = true;
      }
    });

    analisis.producciones.forEach((item) => {
      const est = prodEstados[item.key];
      if (!est || !est.incluir || !itemDebeCuadrarModelos(item)) return;
      const { cantidadObjetivo } = getObjetivosItem(item, est);
      if (cantidadObjetivo > 0) {
        guardarDistribucionModelosTareo(nextMem, {
          maquinaNombre: item.maquinaNombre,
          codigoMaquina: item.codigoMaquina,
          op: item.opCatalogo || item.op,
          cantPorModelo: est.cantPorModelo,
        });
        memModificada = true;
      }
    });

    if (memModificada) {
      memoriaModelosRef.current = nextMem;
      guardarMemoriaCompleta(nextMem);
    }

    setMaquinas(maquinasSiguientes);
    setTurno(turnoSiguiente);
    if (aplicarFechaTurno && (payload.fecha || payload.turno)) {
      setMetaTurno({
        fecha: payload.fecha || metaTurno.fecha,
        tipo: payload.turno || metaTurno.tipo,
      });
    }

    const partes: string[] = [];
    if (resumen.maquinasCreadas + resumen.maquinasActivadas > 0) {
      partes.push(`${resumen.maquinasCreadas + resumen.maquinasActivadas} máq.`);
    }
    if (resumen.ordenesAsignadas > 0) {
      partes.push(`${resumen.ordenesAsignadas} OP`);
    }
    if (resumen.registrosCargados > 0) {
      partes.push(
        `${resumen.totalCantidad.toLocaleString('es-PE')} u / ${resumen.totalMerma.toLocaleString('es-PE')} merma`
      );
    }

    showToast('ok', partes.length ? `Tareo aplicado: ${partes.join(' · ')}` : 'Verificación completada (sin cambios pendientes)');
    onClose();
  };

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center p-1.5 sm:p-4 bg-black/75 backdrop-blur-xs">
      <div className="bg-[#1A202C] border border-[#2D3748] rounded-2xl w-full max-w-3xl max-h-[94dvh] flex flex-col shadow-2xl overflow-hidden">
        {/* Header */}
        <div className="flex items-center justify-between gap-2 px-3 sm:px-4 py-2.5 sm:py-3 border-b border-[#2D3748] bg-[#232A38] shrink-0">
          <div className="flex items-center gap-2 min-w-0">
            <Download size={17} className="text-[#F2A93B] shrink-0" />
            <h3 className="m-0 text-sm sm:text-base font-bold text-white uppercase font-['Oswald',sans-serif] tracking-wide leading-tight truncate">
              Cargar y Verificar desde Monitor de Tareo
            </h3>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="text-[#A0AEC0] hover:text-white p-1 rounded-lg cursor-pointer shrink-0"
            aria-label="Cerrar"
          >
            <X size={18} />
          </button>
        </div>

        {/* Body */}
        <div className="p-2.5 sm:p-4 flex-1 min-h-0 overflow-y-auto overflow-x-hidden space-y-3 sm:space-y-3.5 text-xs">
          {/* Source Selector Tabs */}
          <div className="grid grid-cols-3 gap-1.5 p-1 bg-[#12161F] rounded-xl border border-[#2D3748]">
            <button
              type="button"
              onClick={() => setTabOrigen('url')}
              className={`flex items-center justify-center gap-1.5 py-1.5 px-2 rounded-lg text-xs font-bold cursor-pointer transition-all ${
                tabOrigen === 'url'
                  ? 'bg-[#F2A93B] text-[#12161F]'
                  : 'text-[#CBD5E0] hover:text-white'
              }`}
            >
              <Link2 size={13} />
              <span>URL / API</span>
            </button>
            <button
              type="button"
              onClick={() => setTabOrigen('archivo')}
              className={`flex items-center justify-center gap-1.5 py-1.5 px-2 rounded-lg text-xs font-bold cursor-pointer transition-all ${
                tabOrigen === 'archivo'
                  ? 'bg-[#F2A93B] text-[#12161F]'
                  : 'text-[#CBD5E0] hover:text-white'
              }`}
            >
              <Upload size={13} />
              <span>Excel / JSON</span>
            </button>
            <button
              type="button"
              onClick={() => setTabOrigen('json')}
              className={`flex items-center justify-center gap-1.5 py-1.5 px-2 rounded-lg text-xs font-bold cursor-pointer transition-all ${
                tabOrigen === 'json'
                  ? 'bg-[#F2A93B] text-[#12161F]'
                  : 'text-[#CBD5E0] hover:text-white'
              }`}
            >
              <FileJson size={13} />
              <span>Pegar JSON</span>
            </button>
          </div>

          {/* Tab 1: URL / API / Supabase */}
          {tabOrigen === 'url' && (
            <div className="bg-[#232A38] border border-[#2D3748] rounded-xl p-3 space-y-2.5">
              <div className="flex items-center justify-between gap-2 flex-wrap">
                <span className="text-[11px] font-semibold text-[#CBD5E0]">
                  Origen remoto del Monitor de Tareo (se guarda en este dispositivo):
                </span>
                <div className="inline-flex p-0.5 bg-[#12161F] rounded-lg border border-[#4A5568]">
                  <button
                    type="button"
                    onClick={() => guardarConfigLocal({ ...config, modo: 'url_unica' })}
                    className={`py-0.5 px-2 rounded text-[10.5px] font-semibold cursor-pointer ${
                      config.modo === 'url_unica'
                        ? 'bg-[#F2A93B] text-[#12161F]'
                        : 'text-[#A0AEC0] hover:text-white'
                    }`}
                  >
                    URL única
                  </button>
                  <button
                    type="button"
                    onClick={() => guardarConfigLocal({ ...config, modo: 'urls_separadas' })}
                    className={`py-0.5 px-2 rounded text-[10.5px] font-semibold cursor-pointer ${
                      config.modo === 'urls_separadas'
                        ? 'bg-[#F2A93B] text-[#12161F]'
                        : 'text-[#A0AEC0] hover:text-white'
                    }`}
                  >
                    3 URLs (Máq / OP / Prod)
                  </button>
                </div>
              </div>

              {config.modo === 'url_unica' ? (
                <div>
                  <label className="block text-[10.5px] text-[#A0AEC0] mb-1">
                    URL Endpoint JSON, Supabase REST o CSV del Monitor de Tareo
                  </label>
                  <input
                    type="url"
                    value={config.urlPrincipal}
                    onChange={(e) => guardarConfigLocal({ ...config, urlPrincipal: e.target.value })}
                    placeholder="Ej. https://tu-monitor-tareo.run.app/api/produccion o Supabase REST..."
                    className="w-full py-1.5 px-2.5 rounded-lg border border-[#4A5568] bg-[#12161F] text-white text-xs outline-none focus:border-[#F2A93B]"
                  />
                </div>
              ) : (
                <div className="space-y-2">
                  <div>
                    <label className="block text-[10.5px] text-[#A0AEC0] mb-0.5">URL Máquinas (opcional)</label>
                    <input
                      type="url"
                      value={config.urlMaquinas}
                      onChange={(e) => guardarConfigLocal({ ...config, urlMaquinas: e.target.value })}
                      placeholder="https://.../rest/v1/maquinas?select=*"
                      className="w-full py-1.5 px-2.5 rounded-lg border border-[#4A5568] bg-[#12161F] text-white text-xs outline-none focus:border-[#F2A93B]"
                    />
                  </div>
                  <div>
                    <label className="block text-[10.5px] text-[#A0AEC0] mb-0.5">URL Órdenes / OP en Producción (opcional)</label>
                    <input
                      type="url"
                      value={config.urlOrdenes}
                      onChange={(e) => guardarConfigLocal({ ...config, urlOrdenes: e.target.value })}
                      placeholder="https://.../rest/v1/ordenes?select=*"
                      className="w-full py-1.5 px-2.5 rounded-lg border border-[#4A5568] bg-[#12161F] text-white text-xs outline-none focus:border-[#F2A93B]"
                    />
                  </div>
                  <div>
                    <label className="block text-[10.5px] text-[#A0AEC0] mb-0.5">URL Producciones y Merma (opcional)</label>
                    <input
                      type="url"
                      value={config.urlProducciones}
                      onChange={(e) => guardarConfigLocal({ ...config, urlProducciones: e.target.value })}
                      placeholder="https://.../rest/v1/producciones?select=*"
                      className="w-full py-1.5 px-2.5 rounded-lg border border-[#4A5568] bg-[#12161F] text-white text-xs outline-none focus:border-[#F2A93B]"
                    />
                  </div>
                </div>
              )}

              <div>
                <label className="block text-[10.5px] text-[#A0AEC0] mb-1">
                  API Key / Bearer Token (opcional — necesario si lees desde otra tabla de Supabase)
                </label>
                <input
                  type="password"
                  value={config.apiKey}
                  onChange={(e) => guardarConfigLocal({ ...config, apiKey: e.target.value })}
                  placeholder="Opcional: anon key o token"
                  className="w-full py-1.5 px-2.5 rounded-lg border border-[#4A5568] bg-[#12161F] text-white text-xs outline-none focus:border-[#F2A93B]"
                />
              </div>

              <button
                type="button"
                disabled={cargando}
                onClick={handleConsultarUrl}
                className="w-full flex items-center justify-center gap-1.5 bg-[#F2A93B] text-[#12161F] py-2 px-3 rounded-lg text-xs font-bold uppercase font-['Oswald',sans-serif] tracking-wider cursor-pointer hover:brightness-105 disabled:opacity-60"
              >
                <RefreshCw size={14} className={cargando ? 'animate-spin' : ''} />
                <span>{cargando ? 'Consultando Monitor...' : 'Consultar Monitor de Tareo'}</span>
              </button>
            </div>
          )}

          {/* Tab 2: Archivo Excel / CSV / JSON */}
          {tabOrigen === 'archivo' && (
            <div className="bg-[#232A38] border border-dashed border-[#4A5568] rounded-xl p-4 text-center space-y-2">
              <p className="text-[#CBD5E0] m-0">
                Selecciona un archivo <strong>.xlsx</strong>, <strong>.csv</strong> o <strong>.json</strong> exportado desde el Monitor de Tareo.
              </p>
              <button
                type="button"
                onClick={() => fileInputRef.current?.click()}
                className="inline-flex items-center gap-1.5 bg-[#F2A93B] text-[#12161F] py-2 px-4 rounded-lg text-xs font-bold uppercase font-['Oswald',sans-serif] tracking-wider cursor-pointer hover:brightness-105"
              >
                <Upload size={14} />
                <span>Elegir archivo</span>
              </button>
              <input
                ref={fileInputRef}
                type="file"
                accept=".xlsx,.xls,.csv,.json"
                onChange={handleLeerArchivo}
                className="hidden"
              />
            </div>
          )}

          {/* Tab 3: Pegar JSON */}
          {tabOrigen === 'json' && (
            <div className="bg-[#232A38] border border-[#2D3748] rounded-xl p-3 space-y-2">
              <label className="block text-[11px] font-semibold text-[#CBD5E0]">
                Pega el JSON obtenido del Monitor de Tareo:
              </label>
              <textarea
                value={textoJson}
                onChange={(e) => setTextoJson(e.target.value)}
                placeholder={CONTRATO_JSON_EJEMPLO}
                className="w-full h-24 p-2 rounded-lg border border-[#4A5568] bg-[#12161F] text-white font-['IBM_Plex_Mono',monospace] text-[11px] outline-none focus:border-[#F2A93B]"
              />
              <button
                type="button"
                onClick={handleLeerTextoJson}
                className="w-full flex items-center justify-center gap-1.5 bg-[#F2A93B] text-[#12161F] py-2 px-3 rounded-lg text-xs font-bold uppercase font-['Oswald',sans-serif] tracking-wider cursor-pointer hover:brightness-105"
              >
                <Check size={14} />
                <span>Leer y Verificar Datos</span>
              </button>
            </div>
          )}

          {/* Formato esperado colapsable */}
          <div className="border border-[#2D3748] rounded-xl overflow-hidden bg-[#12161F]/60">
            <button
              type="button"
              onClick={() => setMostrarAyudaFormato((v) => !v)}
              className="w-full flex items-center justify-between px-3 py-2 text-[11px] font-semibold text-[#A0AEC0] hover:text-white cursor-pointer"
            >
              <span>Ver formato JSON / columnas compatibles desde Monitor de Tareo</span>
              {mostrarAyudaFormato ? <ChevronUp size={14} /> : <ChevronDown size={14} />}
            </button>
            {mostrarAyudaFormato && (
              <div className="px-3 pb-3 space-y-2 border-t border-[#2D3748] pt-2">
                <p className="text-[11px] text-[#CBD5E0] m-0">
                  Acepta un objeto JSON con <code className="text-[#F6AD55]">maquinas</code>,{' '}
                  <code className="text-[#F6AD55]">ordenes</code> y{' '}
                  <code className="text-[#F6AD55]">producciones</code>, un arreglo directo, o un Excel/CSV con columnas{' '}
                  <strong>Maquina</strong>, <strong>OP</strong>, <strong>Modelo/Descripcion</strong>,{' '}
                  <strong>Cantidad/Realizado</strong> y <strong>Merma</strong>.
                </p>
                <div className="relative">
                  <pre className="p-2 rounded-lg bg-[#1A202C] border border-[#2D3748] text-[10px] text-[#CBD5E0] overflow-x-auto m-0 font-['IBM_Plex_Mono',monospace]">
                    {CONTRATO_JSON_EJEMPLO}
                  </pre>
                  <button
                    type="button"
                    onClick={async () => {
                      const ok = await copiarAlPortapapeles(CONTRATO_JSON_EJEMPLO);
                      showToast(ok ? 'ok' : 'error', ok ? 'Ejemplo JSON copiado' : 'No se pudo copiar');
                    }}
                    className="absolute top-1.5 right-1.5 inline-flex items-center gap-1 py-0.5 px-2 rounded bg-[#232A38] border border-[#4A5568] text-[10px] text-[#F6AD55] hover:text-white cursor-pointer"
                  >
                    <Copy size={11} />
                    <span>Copiar</span>
                  </button>
                </div>
              </div>
            )}
          </div>

          {errorMsg && (
            <div className="flex items-start gap-2 p-2.5 rounded-xl bg-[#E53E3E]/15 border border-[#E53E3E]/40 text-[#FC8181]">
              <AlertCircle size={15} className="shrink-0 mt-0.5" />
              <span>{errorMsg}</span>
            </div>
          )}

          {/* Verification & Model Splitting Section */}
          {payload && analisis && estadisticasPreview && (
            <div className="bg-[#232A38] border border-[#F2A93B]/60 rounded-xl p-2 sm:p-3 space-y-2.5 sm:space-y-3">
              <div className="flex items-center justify-between gap-2 flex-wrap border-b border-[#2D3748] pb-2">
                <span className="text-xs font-bold uppercase tracking-wide text-[#F6AD55] font-['Oswald',sans-serif]">
                  Verificación vs Turno Actual en Producción
                </span>
                {(payload.fecha || payload.turno) && (
                  <label className="inline-flex items-center gap-1.5 text-[11px] text-[#CBD5E0] cursor-pointer">
                    <input
                      type="checkbox"
                      checked={aplicarFechaTurno}
                      onChange={(e) => setAplicarFechaTurno(e.target.checked)}
                      className="accent-[#F2A93B]"
                    />
                    <span>
                      Usar fecha/turno ({payload.fecha || metaTurno.fecha}
                      {payload.turno ? ` · ${payload.turno.toUpperCase()}` : ''})
                    </span>
                  </label>
                )}
              </div>

              {/* Status summary pills */}
              <div className="flex flex-wrap gap-1.5 text-[11px]">
                {estadisticasPreview.nuevos > 0 && (
                  <span className="px-2 py-0.5 rounded-md bg-[#38A169]/20 border border-[#38A169]/40 text-[#68D391] font-semibold">
                    {estadisticasPreview.nuevos} nuevo(s)
                  </span>
                )}
                {estadisticasPreview.incrementos > 0 && (
                  <span className="px-2 py-0.5 rounded-md bg-[#2B6CB0]/25 border border-[#63B3ED]/40 text-[#93C5FD] font-semibold">
                    {estadisticasPreview.incrementos} con diferencia por agregar
                  </span>
                )}
                {estadisticasPreview.sinCambios > 0 && (
                  <span className="px-2 py-0.5 rounded-md bg-[#1A202C] border border-[#4A5568] text-[#A0AEC0] font-semibold">
                    {estadisticasPreview.sinCambios} ya igual(es) (omitido)
                  </span>
                )}
                {estadisticasPreview.mayoresEnProd > 0 && (
                  <span className="px-2 py-0.5 rounded-md bg-[#F2A93B]/20 border border-[#F2A93B]/40 text-[#F6AD55] font-semibold">
                    {estadisticasPreview.mayoresEnProd} ya mayor en Producción
                  </span>
                )}
                {erroresValidacion.length > 0 && (
                  <span className="px-2 py-0.5 rounded-md bg-[#3A2E1B] border border-[#F2A93B] text-[#F6AD55] font-bold">
                    {erroresValidacion.length} pendiente(s) por cuadrar/elegir modelo ↓
                  </span>
                )}
              </div>

              {/* Global Sync Mode */}
              <div className="space-y-2">
                <label className="flex items-start gap-2 p-2 rounded-lg bg-[#1A202C] border border-[#2D3748] cursor-pointer">
                  <input
                    type="checkbox"
                    checked={opciones.cargarMaquinas}
                    onChange={(e) => setOpciones((p) => ({ ...p, cargarMaquinas: e.target.checked }))}
                    className="mt-0.5 accent-[#F2A93B]"
                  />
                  <div className="flex-1">
                    <div className="flex items-center gap-1.5 font-semibold text-white">
                      <Cpu size={13} className="text-[#F2A93B]" />
                      <span>Activar máquinas detectadas ({estadisticasPreview.maquinas})</span>
                    </div>
                    {opciones.cargarMaquinas && (
                      <label className="inline-flex items-center gap-1.5 mt-1 text-[11px] text-[#CBD5E0] cursor-pointer">
                        <input
                          type="checkbox"
                          checked={opciones.soloActivarImportadas}
                          onChange={(e) =>
                            setOpciones((p) => ({ ...p, soloActivarImportadas: e.target.checked }))
                          }
                          className="accent-[#F2A93B]"
                        />
                        <span>Desactivar máquinas que no vengan en Tareo (cuidado si ya tienes otras activas)</span>
                      </label>
                    )}
                  </div>
                </label>

                <label className="flex items-start gap-2 p-2 rounded-lg bg-[#1A202C] border border-[#2D3748] cursor-pointer">
                  <input
                    type="checkbox"
                    checked={opciones.cargarOrdenes}
                    onChange={(e) => setOpciones((p) => ({ ...p, cargarOrdenes: e.target.checked }))}
                    className="mt-0.5 accent-[#F2A93B]"
                  />
                  <div className="flex-1">
                    <div className="flex items-center gap-1.5 font-semibold text-white">
                      <ClipboardList size={13} className="text-[#63B3ED]" />
                      <span>OP en producción, personal y paradas ({estadisticasPreview.ordenes} asignaciones)</span>
                    </div>
                    <div className="text-[11px] text-[#A0AEC0]">
                      Conserva el modelo ya seleccionado si la máquina ya tenía esa OP en Producción.
                    </div>
                  </div>
                </label>

                <div className="p-2 rounded-lg bg-[#1A202C] border border-[#2D3748] space-y-2">
                  <label className="flex items-start gap-2 cursor-pointer">
                    <input
                      type="checkbox"
                      checked={opciones.cargarProducciones}
                      onChange={(e) => setOpciones((p) => ({ ...p, cargarProducciones: e.target.checked }))}
                      className="mt-0.5 accent-[#F2A93B]"
                    />
                    <div className="flex-1">
                      <div className="flex items-center gap-1.5 font-semibold text-white flex-wrap">
                        <TrendingUp size={13} className="text-[#38A169]" />
                        <span>
                          Cantidades a aplicar ahora ({estadisticasPreview.registrosAAplicar} ítems ·{' '}
                          <span className="text-[#F6AD55] font-['IBM_Plex_Mono',monospace]">
                            +{estadisticasPreview.totalCantPorAplicar.toLocaleString('es-PE')} u
                          </span>
                          {estadisticasPreview.totalMermaPorAplicar > 0 && (
                            <span className="text-[#FC8181] font-['IBM_Plex_Mono',monospace]">
                              {' '}
                              · {estadisticasPreview.totalMermaPorAplicar.toLocaleString('es-PE')} merma
                            </span>
                          )}
                          )
                        </span>
                      </div>
                    </div>
                  </label>

                  {opciones.cargarProducciones && analisis.producciones.length > 0 && (
                    <div className="pl-5 flex flex-wrap gap-3 text-[11px] text-[#CBD5E0]">
                      <label className="inline-flex items-center gap-1.5 cursor-pointer">
                        <input
                          type="radio"
                          name="modoProdTareo"
                          checked={opciones.modoProducciones === 'verificar'}
                          onChange={() => setOpciones((p) => ({ ...p, modoProducciones: 'verificar' }))}
                          className="accent-[#F2A93B]"
                        />
                        <span className="text-[#68D391] font-semibold">Verificar y solo completar diferencias</span>
                      </label>
                      <label className="inline-flex items-center gap-1.5 cursor-pointer">
                        <input
                          type="radio"
                          name="modoProdTareo"
                          checked={opciones.modoProducciones === 'reemplazar'}
                          onChange={() => setOpciones((p) => ({ ...p, modoProducciones: 'reemplazar' }))}
                          className="accent-[#F2A93B]"
                        />
                        <span>Reemplazar OP importadas</span>
                      </label>
                      <label className="inline-flex items-center gap-1.5 cursor-pointer">
                        <input
                          type="radio"
                          name="modoProdTareo"
                          checked={opciones.modoProducciones === 'agregar'}
                          onChange={() => setOpciones((p) => ({ ...p, modoProducciones: 'agregar' }))}
                          className="accent-[#F2A93B]"
                        />
                        <span>Sumar todo nuevo</span>
                      </label>
                    </div>
                  )}
                </div>
              </div>

              {/* Unified machine, production, order & model reconciliation list */}
              {((opciones.cargarProducciones && analisis.producciones.length > 0) ||
                (opciones.cargarOrdenes && ordenesSinProd.length > 0) ||
                analisis.maquinasSinOp.length > 0) && (() => {
                type TarjetaDetalle =
                  | {
                      tipo: 'prod';
                      id: string;
                      esMulti: boolean;
                      prioridad: number;
                      item: ItemProdTareoRevisado;
                    }
                  | {
                      tipo: 'orden';
                      id: string;
                      esMulti: boolean;
                      prioridad: number;
                      ord: ItemOrdenTareoRevisado;
                    }
                  | {
                      tipo: 'maq';
                      id: string;
                      esMulti: boolean;
                      prioridad: number;
                      tm: TareoPayloadNormalizado['maquinas'][number];
                    };

                const lista: TarjetaDetalle[] = [];

                if (opciones.cargarProducciones) {
                  analisis.producciones.forEach((item) => {
                    const est = prodEstados[item.key];
                    const requiereAtencion =
                      Boolean(est?.incluir) && itemDebeCuadrarModelos(item);
                    lista.push({
                      tipo: 'prod',
                      id: `p-${item.key}`,
                      esMulti: item.esMultiModelo,
                      prioridad: requiereAtencion ? 0 : 2,
                      item,
                    });
                  });
                }

                if (opciones.cargarOrdenes) {
                  ordenesSinProd.forEach((ord) => {
                    const estOrd = ordenEstados[ord.key];
                    const requiereAtencion =
                      ord.esMultiModelo &&
                      ord.modeloIdxTareo < 0 &&
                      (ord.tipoProducto !== 'pp' || Boolean(forzarModelosOrden[ord.key])) &&
                      (estOrd?.incluir ?? true);
                    lista.push({
                      tipo: 'orden',
                      id: `o-${ord.key}`,
                      esMulti: ord.esMultiModelo,
                      prioridad: requiereAtencion ? 1 : 3,
                      ord,
                    });
                  });
                }

                if (opciones.cargarMaquinas) {
                  analisis.maquinasSinOp.forEach((tm, idx) => {
                    lista.push({
                      tipo: 'maq',
                      id: `m-${tm.codigo || tm.nombre}-${idx}`,
                      esMulti: false,
                      prioridad: 4,
                      tm,
                    });
                  });
                }

                lista.sort((a, b) => a.prioridad - b.prioridad);

                const countConProd = lista.filter((x) => x.tipo === 'prod').length;
                const countSinProd = lista.filter((x) => x.tipo === 'orden' || x.tipo === 'maq').length;
                const countModelos = lista.filter((x) => x.esMulti).length;

                const listaFiltrada = lista.filter((x) => {
                  if (filtroDetalle === 'modelos') return x.esMulti;
                  if (filtroDetalle === 'con_prod') return x.tipo === 'prod';
                  if (filtroDetalle === 'sin_prod') return x.tipo === 'orden' || x.tipo === 'maq';
                  return true;
                });

                return (
                  <div className="space-y-2.5">
                    <div className="flex items-center justify-between gap-2 flex-wrap">
                      <div className="flex items-center gap-1.5 text-[11px] font-bold uppercase tracking-wide text-[#CBD5E0]">
                        <Layers size={13} className="text-[#F2A93B]" />
                        <span>Detalle de máquinas, producción y modelos ({lista.length})</span>
                      </div>
                      <div className="flex flex-wrap gap-1 text-[10.5px]">
                        <button
                          type="button"
                          onClick={() => setFiltroDetalle('todas')}
                          className={`px-2 py-0.5 rounded-md border font-semibold cursor-pointer ${
                            filtroDetalle === 'todas'
                              ? 'bg-[#F2A93B] text-[#12161F] border-[#F2A93B]'
                              : 'bg-[#1A202C] text-[#CBD5E0] border-[#4A5568]'
                          }`}
                        >
                          Todas ({lista.length})
                        </button>
                        <button
                          type="button"
                          onClick={() => setFiltroDetalle('modelos')}
                          className={`px-2 py-0.5 rounded-md border font-semibold cursor-pointer ${
                            filtroDetalle === 'modelos'
                              ? 'bg-[#F2A93B] text-[#12161F] border-[#F2A93B]'
                              : 'bg-[#1A202C] text-[#F6AD55] border-[#F2A93B]/40'
                          }`}
                        >
                          Modelos varios ({countModelos})
                        </button>
                        <button
                          type="button"
                          onClick={() => setFiltroDetalle('con_prod')}
                          className={`px-2 py-0.5 rounded-md border font-semibold cursor-pointer ${
                            filtroDetalle === 'con_prod'
                              ? 'bg-[#F2A93B] text-[#12161F] border-[#F2A93B]'
                              : 'bg-[#1A202C] text-[#CBD5E0] border-[#4A5568]'
                          }`}
                        >
                          Con prod. ({countConProd})
                        </button>
                        <button
                          type="button"
                          onClick={() => setFiltroDetalle('sin_prod')}
                          className={`px-2 py-0.5 rounded-md border font-semibold cursor-pointer ${
                            filtroDetalle === 'sin_prod'
                              ? 'bg-[#F2A93B] text-[#12161F] border-[#F2A93B]'
                              : 'bg-[#1A202C] text-[#CBD5E0] border-[#4A5568]'
                          }`}
                        >
                          Sin prod. ({countSinProd})
                        </button>
                      </div>
                    </div>

                    {listaFiltrada.length === 0 && (
                      <div className="p-3 rounded-xl bg-[#1A202C] border border-[#2D3748] text-center text-[11px] text-[#A0AEC0]">
                        No hay máquinas en esta vista de filtro.
                      </div>
                    )}

                    {listaFiltrada.map((entry) => {
                      if (entry.tipo === 'prod') {
                        const item = entry.item;
                        const est = prodEstados[item.key];
                        if (!est) return null;
                        const { cantidadObjetivo, mermaObjetivo } = getObjetivosItem(item, est);

                        const totalCantAsig = item.modelosOpciones.reduce(
                          (s, mo) => s + (est.cantPorModelo[mo.modeloIdx] || 0),
                          0
                        );
                        const restanteCant = Math.max(0, cantidadObjetivo - totalCantAsig);

                        const totalMermaAsig = item.modelosOpciones.reduce(
                          (s, mo) => s + (est.mermaPorModelo[mo.modeloIdx] || 0),
                          0
                        );
                        const restanteMerma = Math.max(0, mermaObjetivo - totalMermaAsig);

                        const badgeEstado =
                          item.estado === 'nuevo'
                            ? { txt: 'Nuevo', cls: 'bg-[#38A169]/20 text-[#68D391] border-[#38A169]/40' }
                            : item.estado === 'sin_cambios'
                            ? { txt: 'Ya igual en Prod.', cls: 'bg-[#2D3748] text-[#A0AEC0] border-[#4A5568]' }
                            : item.estado === 'incremento'
                            ? {
                                txt: `Diferencia +${item.deltaCantidad.toLocaleString('es-PE')} u`,
                                cls: 'bg-[#2B6CB0]/25 text-[#93C5FD] border-[#63B3ED]/40',
                              }
                            : {
                                txt: `Prod. tiene más (${item.actualCantidad.toLocaleString('es-PE')} u)`,
                                cls: 'bg-[#F2A93B]/20 text-[#F6AD55] border-[#F2A93B]/40',
                              };

                        return (
                          <div
                            key={entry.id}
                            className={`rounded-xl border p-2.5 space-y-2 transition-colors ${
                              est.incluir
                                ? itemDebeCuadrarModelos(item) &&
                                  ((cantidadObjetivo > 0 && restanteCant > 0) ||
                                    (cantidadObjetivo === 0 && mermaObjetivo > 0 && restanteMerma > 0))
                                  ? 'bg-[#1A202C] border-[#F2A93B]'
                                  : 'bg-[#1A202C] border-[#4A5568]'
                                : 'bg-[#12161F]/70 border-[#2D3748] opacity-75'
                            }`}
                          >
                            <div className="flex items-start justify-between gap-2 flex-wrap">
                              <label className="flex items-center gap-2 cursor-pointer min-w-0">
                                <input
                                  type="checkbox"
                                  checked={est.incluir}
                                  onChange={(e) =>
                                    setProdEstados((prev) => ({
                                      ...prev,
                                      [item.key]: {
                                        ...est,
                                        incluir: e.target.checked,
                                        accion:
                                          e.target.checked && (item.estado === 'sin_cambios' || item.estado === 'mayor_en_prod')
                                            ? 'reemplazar'
                                            : est.accion,
                                      },
                                    }))
                                  }
                                  className="accent-[#F2A93B] w-4 h-4 shrink-0"
                                />
                                <div className="min-w-0">
                                  <div className="flex items-center gap-1.5 flex-wrap">
                                    <span className="font-['IBM_Plex_Mono',monospace] font-bold text-white">
                                      {item.maquinaNombre}
                                    </span>
                                    {item.opCatalogo && (
                                      <span className="font-['IBM_Plex_Mono',monospace] text-[#F6AD55] font-bold">
                                        OP {item.opCatalogo}
                                      </span>
                                    )}
                                    <span className={`text-[10px] px-1.5 py-0.5 rounded border font-semibold ${badgeEstado.cls}`}>
                                      {badgeEstado.txt}
                                    </span>
                                    {item.faltaDesgloseEnProd && (
                                      <span className="text-[10px] px-1.5 py-0.5 rounded bg-[#F2A93B]/25 border border-[#F2A93B] text-[#F6AD55] font-bold">
                                        Falta asignar modelos
                                      </span>
                                    )}
                                    {item.esMultiModelo && item.modeloIdxTareo < 0 && item.tipoProducto !== 'pp' && (
                                      <span className="text-[10px] px-1.5 py-0.5 rounded bg-[#F2A93B]/20 border border-[#F2A93B]/40 text-[#F6AD55] font-bold">
                                        {item.modelosOpciones.length} modelos
                                      </span>
                                    )}
                                    {item.esMultiModelo && item.modeloIdxTareo < 0 && item.tipoProducto === 'pp' && (
                                      <button
                                        type="button"
                                        onClick={(e) => {
                                          e.preventDefault();
                                          setForzarModelosProd((prev) => ({
                                            ...prev,
                                            [item.key]: !prev[item.key],
                                          }));
                                        }}
                                        className="text-[10px] px-1.5 py-0.5 rounded bg-[#2B6CB0]/25 border border-[#63B3ED]/40 text-[#93C5FD] hover:text-white font-semibold cursor-pointer"
                                      >
                                        {forzarModelosProd[item.key]
                                          ? 'PP · Desglosando modelos'
                                          : `PP · Todos (${item.modelosOpciones.length} mod.) · ¿Desglosar?`}
                                      </button>
                                    )}
                                    {item.op && !item.enCatalogo && (
                                      <span className="text-[10px] px-1.5 py-0.5 rounded bg-[#2D3748] text-[#A0AEC0]">
                                        OP no en catálogo
                                      </span>
                                    )}
                                  </div>
                                  <div className="text-[11px] text-[#A0AEC0] flex flex-wrap gap-x-3 gap-y-0.5 mt-0.5">
                                    <span>
                                      Tareo:{' '}
                                      <strong className="text-white font-['IBM_Plex_Mono',monospace]">
                                        {item.tareoCantidad.toLocaleString('es-PE')} u
                                      </strong>
                                      {item.tareoMerma > 0 && ` / ${item.tareoMerma} m`}
                                    </span>
                                    {(item.actualCantidad > 0 || item.actualMerma > 0) && (
                                      <span>
                                        Ya en Producción:{' '}
                                        <strong className="text-[#93C5FD] font-['IBM_Plex_Mono',monospace]">
                                          {item.actualCantidad.toLocaleString('es-PE')} u
                                        </strong>
                                        {item.actualMerma > 0 && ` / ${item.actualMerma} m`}
                                      </span>
                                    )}
                                  </div>
                                </div>
                              </label>

                              {est.incluir && (item.estado === 'incremento' || item.estado === 'mayor_en_prod') && (
                                <div className="inline-flex p-0.5 bg-[#12161F] rounded-lg border border-[#2D3748] text-[10px] shrink-0">
                                  {item.estado === 'incremento' && (
                                    <button
                                      type="button"
                                      onClick={() =>
                                        setProdEstados((prev) => ({
                                          ...prev,
                                          [item.key]: {
                                            ...est,
                                            accion: 'agregar',
                                            mermaEditadaManual: false,
                                          },
                                        }))
                                      }
                                      className={`py-0.5 px-2 rounded cursor-pointer font-semibold ${
                                        est.accion === 'agregar'
                                          ? 'bg-[#2B6CB0] text-white'
                                          : 'text-[#A0AEC0] hover:text-white'
                                      }`}
                                    >
                                      Solo +{item.deltaCantidad.toLocaleString('es-PE')}
                                    </button>
                                  )}
                                  <button
                                    type="button"
                                    onClick={() =>
                                      setProdEstados((prev) => ({
                                        ...prev,
                                        [item.key]: {
                                          ...est,
                                          accion: 'reemplazar',
                                          mermaEditadaManual: false,
                                        },
                                      }))
                                    }
                                    className={`py-0.5 px-2 rounded cursor-pointer font-semibold ${
                                      est.accion === 'reemplazar'
                                        ? 'bg-[#F2A93B] text-[#12161F]'
                                        : 'text-[#A0AEC0] hover:text-white'
                                    }`}
                                  >
                                    Reemplazar ({item.tareoCantidad.toLocaleString('es-PE')})
                                  </button>
                                </div>
                              )}
                            </div>

                            {item.detalleActual.length > 0 && (
                              <div className="px-2 py-1 rounded bg-[#12161F] border border-[#2D3748] text-[10.5px] text-[#CBD5E0] flex flex-wrap gap-x-2 gap-y-0.5">
                                <span className="text-[#A0AEC0]">Registrado ahora:</span>
                                {item.detalleActual.map((d, di) => (
                                  <span key={di} className="font-['IBM_Plex_Mono',monospace]">
                                    {d.descripcion} ({d.cantidad.toLocaleString('es-PE')} u)
                                  </span>
                                ))}
                              </div>
                            )}

                            {est.incluir && itemDebeCuadrarModelos(item) && (cantidadObjetivo > 0 || mermaObjetivo > 0) && (
                              <div className="bg-[#12161F] border border-[#F2A93B]/50 rounded-xl p-2 sm:p-2.5 space-y-2">
                                <div className="flex items-center justify-between gap-2 flex-wrap">
                                  <span className="text-[11px] font-bold text-[#F6AD55]">
                                    Cuadrar modelos de OP {item.opCatalogo || item.op} (máx.{' '}
                                    {cantidadObjetivo > 0
                                      ? `${cantidadObjetivo.toLocaleString('es-PE')} u`
                                      : `${mermaObjetivo.toLocaleString('es-PE')} merma`}
                                    ):
                                  </span>
                                  <div className="flex flex-wrap items-center gap-2 font-['IBM_Plex_Mono',monospace] text-[11px]">
                                    {cantidadObjetivo > 0 && (
                                      <>
                                        <span className="text-[#CBD5E0]">
                                          Asignado: <strong className="text-white">{totalCantAsig.toLocaleString('es-PE')}</strong>
                                        </span>
                                        {restanteCant === 0 ? (
                                          <span className="inline-flex items-center gap-1 px-1.5 py-0.5 rounded bg-[#38A169]/20 text-[#68D391] font-bold">
                                            <CheckCircle2 size={11} /> Cuadrado
                                          </span>
                                        ) : (
                                          <span className="px-1.5 py-0.5 rounded bg-[#F2A93B]/20 text-[#F6AD55] font-bold">
                                            Falta: {restanteCant.toLocaleString('es-PE')} u
                                          </span>
                                        )}
                                      </>
                                    )}
                                    {totalCantAsig > 0 && (
                                      <button
                                        type="button"
                                        onClick={() => limpiarModelosItem(item)}
                                        className="text-[10px] text-[#A0AEC0] hover:text-[#FC8181] underline cursor-pointer font-sans"
                                      >
                                        Limpiar
                                      </button>
                                    )}
                                  </div>
                                </div>

                                {(() => {
                                  const memEntry = buscarMemoriaModelosTareo(
                                    memoriaModelosRef.current,
                                    item.maquinaNombre,
                                    item.codigoMaquina,
                                    item.opCatalogo || item.op
                                  );
                                  const tieneSugerencia = Boolean(
                                    cantidadObjetivo > 0 &&
                                      memEntry &&
                                      calcularRepartoSugerido(
                                        memEntry,
                                        item.modelosOpciones.map((m) => m.modeloIdx),
                                        cantidadObjetivo
                                      )
                                  );
                                  if (!tieneSugerencia) return null;
                                  return (
                                    <div className="flex items-center justify-between gap-2 flex-wrap px-2 py-1 rounded-lg bg-[#2B6CB0]/15 border border-[#63B3ED]/35 text-[10.5px]">
                                      <span className="text-[#93C5FD]">
                                        {est.sugeridoPorMemoria
                                          ? 'Sugerido automáticamente según tu última carga.'
                                          : 'Hay una distribución guardada de tu última carga.'}
                                      </span>
                                      {!est.sugeridoPorMemoria && (
                                        <button
                                          type="button"
                                          onClick={() => aplicarSugerenciaMemoriaItem(item)}
                                          className="text-[#F6AD55] hover:underline font-bold cursor-pointer bg-transparent border-none p-0"
                                        >
                                          Usar última distribución
                                        </button>
                                      )}
                                    </div>
                                  );
                                })()}

                                <div className="space-y-1.5">
                                  {item.modelosOpciones.map((mo) => {
                                    const valCant = est.cantPorModelo[mo.modeloIdx] || 0;
                                    const valMerma = est.mermaPorModelo[mo.modeloIdx] || 0;
                                    const maxParaEste = valCant + restanteCant;
                                    const maxMermaParaEste = valMerma + restanteMerma;
                                    const bloqueadoCant = restanteCant === 0 && valCant === 0;

                                    return (
                                      <div
                                        key={mo.modeloIdx}
                                        className={`flex flex-col sm:flex-row sm:items-center sm:justify-between gap-2 p-2 rounded-lg border ${
                                          valCant > 0 || valMerma > 0
                                            ? 'bg-[#232A38] border-[#F2A93B]/50'
                                            : 'bg-[#1A202C]/70 border-[#2D3748]'
                                        }`}
                                      >
                                        <div className="w-full sm:w-auto sm:flex-1 min-w-0">
                                          <div className="text-xs font-bold text-white break-words sm:truncate">
                                            {mo.nombre}
                                          </div>
                                          <div className="text-[10px] text-[#A0AEC0] flex flex-wrap gap-2">
                                            {mo.sap && <span className="font-['IBM_Plex_Mono',monospace]">SAP {mo.sap}</span>}
                                            {mo.cantidadTotal > 0 && (
                                              <span className="font-['IBM_Plex_Mono',monospace]">
                                                Meta: {mo.cantidadTotal.toLocaleString('es-PE')} u
                                              </span>
                                            )}
                                          </div>
                                        </div>

                                        <div className="w-full sm:w-auto flex flex-wrap sm:flex-nowrap items-center gap-1.5 sm:shrink-0">
                                          {cantidadObjetivo > 0 && (
                                            <div className="flex items-center gap-1.5 flex-1 sm:flex-initial min-w-[145px]">
                                              <input
                                                type="number"
                                                inputMode="numeric"
                                                min={0}
                                                max={maxParaEste}
                                                disabled={bloqueadoCant}
                                                value={valCant > 0 ? valCant : ''}
                                                onChange={(e) => {
                                                  const n = parseInt(e.target.value, 10);
                                                  actualizarCantModelo(item, mo.modeloIdx, isNaN(n) ? 0 : n);
                                                }}
                                                placeholder={bloqueadoCant ? 'Lleno (0)' : `Cant. (máx ${maxParaEste.toLocaleString('es-PE')})`}
                                                aria-label={`Cantidad para ${mo.nombre}`}
                                                className="w-full flex-1 sm:flex-none sm:w-28 min-w-0 min-h-[38px] sm:min-h-0 py-1.5 sm:py-1 px-2.5 sm:px-2 rounded-lg border border-[#4A5568] bg-[#12161F] text-white font-['IBM_Plex_Mono',monospace] text-sm sm:text-xs outline-none focus:border-[#F2A93B] disabled:opacity-45"
                                              />
                                              {restanteCant > 0 && (
                                                <button
                                                  type="button"
                                                  onClick={() =>
                                                    actualizarCantModelo(item, mo.modeloIdx, valCant + restanteCant)
                                                  }
                                                  className="shrink-0 min-h-[38px] sm:min-h-0 py-1.5 sm:py-1 px-2.5 sm:px-2 rounded-lg bg-[#2B6CB0]/30 hover:bg-[#2B6CB0]/50 border border-[#63B3ED]/40 text-[#93C5FD] text-xs sm:text-[10px] font-bold cursor-pointer"
                                                  title={`Asignar los ${restanteCant.toLocaleString('es-PE')} u restantes a este modelo`}
                                                >
                                                  +{restanteCant.toLocaleString('es-PE')}
                                                </button>
                                              )}
                                            </div>
                                          )}

                                          {mermaObjetivo > 0 && (
                                            <div className="flex items-center gap-1 shrink-0">
                                              <span className="sm:hidden text-[10px] text-[#FC8181] font-semibold">Merma:</span>
                                              <input
                                                type="number"
                                                inputMode="numeric"
                                                min={0}
                                                max={maxMermaParaEste}
                                                disabled={restanteMerma === 0 && valMerma === 0}
                                                value={valMerma > 0 ? valMerma : ''}
                                                onChange={(e) => {
                                                  const n = parseInt(e.target.value, 10);
                                                  actualizarMermaModelo(item, mo.modeloIdx, isNaN(n) ? 0 : n);
                                                }}
                                                placeholder="Merma"
                                                aria-label={`Merma para ${mo.nombre}`}
                                                title={`Merma para ${mo.nombre} (máx. ${maxMermaParaEste})`}
                                                className="w-24 sm:w-16 min-h-[38px] sm:min-h-0 py-1.5 sm:py-1 px-2 sm:px-1.5 rounded-lg border border-[#E53E3E]/40 bg-[#12161F] text-[#FC8181] font-['IBM_Plex_Mono',monospace] text-sm sm:text-xs outline-none focus:border-[#E53E3E] disabled:opacity-45"
                                              />
                                            </div>
                                          )}
                                        </div>
                                      </div>
                                    );
                                  })}
                                </div>
                              </div>
                            )}
                          </div>
                        );
                      }

                      if (entry.tipo === 'orden') {
                        const ord = entry.ord;
                        const estOrd = ordenEstados[ord.key] || { incluir: true, modeloIdx: -1 };
                        const mostrarSelectorModelo =
                          estOrd.incluir &&
                          ord.esMultiModelo &&
                          (ord.tipoProducto !== 'pp' || Boolean(forzarModelosOrden[ord.key]));
                        const faltaElegir = mostrarSelectorModelo && ord.modeloIdxTareo < 0 && estOrd.modeloIdx < 0;

                        return (
                          <div
                            key={entry.id}
                            className={`rounded-xl border p-2.5 space-y-2 transition-colors ${
                              !estOrd.incluir
                                ? 'bg-[#12161F]/70 border-[#2D3748] opacity-75'
                                : faltaElegir
                                ? 'bg-[#1A202C] border-[#F2A93B]'
                                : 'bg-[#1A202C] border-[#4A5568]'
                            }`}
                          >
                            <div className="flex items-start justify-between gap-2 flex-wrap">
                              <label className="flex items-center gap-2 cursor-pointer min-w-0">
                                <input
                                  type="checkbox"
                                  checked={estOrd.incluir}
                                  onChange={(e) =>
                                    setOrdenEstados((prev) => ({
                                      ...prev,
                                      [ord.key]: { ...estOrd, incluir: e.target.checked },
                                    }))
                                  }
                                  className="accent-[#F2A93B] w-4 h-4 shrink-0"
                                />
                                <div className="min-w-0">
                                  <div className="flex items-center gap-1.5 flex-wrap">
                                    <span className="font-['IBM_Plex_Mono',monospace] font-bold text-white">
                                      {ord.maquinaNombre}
                                    </span>
                                    <span className="font-['IBM_Plex_Mono',monospace] font-bold text-[#F6AD55]">
                                      OP {ord.opCatalogo || ord.op}
                                    </span>
                                    <span className="text-[10px] px-1.5 py-0.5 rounded bg-[#2D3748] text-[#CBD5E0] border border-[#4A5568] font-semibold">
                                      0 u · Sin producción
                                    </span>
                                    {ord.yaAsignadaEnTurno && (
                                      <span className="text-[10px] px-1.5 py-0.5 rounded bg-[#2B6CB0]/25 text-[#93C5FD] border border-[#63B3ED]/40 font-semibold">
                                        Ya en Producción
                                      </span>
                                    )}
                                    {ord.esMultiModelo && ord.tipoProducto !== 'pp' && (
                                      <span className="text-[10px] px-1.5 py-0.5 rounded bg-[#F2A93B]/20 border border-[#F2A93B]/40 text-[#F6AD55] font-bold">
                                        {ord.modelosOpciones.length} modelos · Elegir
                                      </span>
                                    )}
                                    {ord.esMultiModelo && ord.tipoProducto === 'pp' && (
                                      <button
                                        type="button"
                                        onClick={(e) => {
                                          e.preventDefault();
                                          setForzarModelosOrden((prev) => ({
                                            ...prev,
                                            [ord.key]: !prev[ord.key],
                                          }));
                                        }}
                                        className="text-[10px] px-1.5 py-0.5 rounded bg-[#2B6CB0]/25 border border-[#63B3ED]/40 text-[#93C5FD] hover:text-white font-semibold cursor-pointer"
                                      >
                                        {forzarModelosOrden[ord.key]
                                          ? 'PP · Eligiendo modelo'
                                          : `PP · Todos (${ord.modelosOpciones.length} mod.) · ¿Elegir?`}
                                      </button>
                                    )}
                                    {!ord.enCatalogo && (
                                      <span className="text-[10px] px-1.5 py-0.5 rounded bg-[#2D3748] text-[#A0AEC0]">
                                        OP no en catálogo
                                      </span>
                                    )}
                                  </div>
                                  {(ord.personal || ord.motivoParada) && (
                                    <div className="text-[10.5px] text-[#A0AEC0] flex flex-wrap gap-x-2 mt-0.5">
                                      {ord.personal && <span>{ord.personal}</span>}
                                      {ord.motivoParada && <span className="text-[#FC8181]">Parada: {ord.motivoParada}</span>}
                                    </div>
                                  )}
                                </div>
                              </label>
                            </div>

                            {mostrarSelectorModelo && (
                              <div className="bg-[#12161F] border border-[#F2A93B]/40 rounded-xl p-2 space-y-1.5">
                                <div className="text-[10.5px] font-semibold text-[#F6AD55] flex items-center justify-between gap-2 flex-wrap">
                                  <span>Elige qué modelo se está produciendo en {ord.maquinaNombre}:</span>
                                  {estOrd.sugeridoPorMemoria && (
                                    <span className="text-[10px] text-[#93C5FD] font-normal">
                                      Recordado de tu última carga
                                    </span>
                                  )}
                                </div>
                                <div className="flex flex-wrap gap-1.5">
                                  {ord.modelosOpciones.map((mo) => {
                                    const seleccionado = estOrd.modeloIdx === mo.modeloIdx;
                                    return (
                                      <button
                                        key={mo.modeloIdx}
                                        type="button"
                                        onClick={() =>
                                          setOrdenEstados((prev) => ({
                                            ...prev,
                                            [ord.key]: { ...estOrd, modeloIdx: mo.modeloIdx, sugeridoPorMemoria: false },
                                          }))
                                        }
                                        className={`text-left whitespace-normal break-words py-1.5 sm:py-1 px-2.5 rounded-lg text-[11px] font-semibold border cursor-pointer transition-colors ${
                                          seleccionado
                                            ? 'bg-[#F2A93B] text-[#12161F] border-[#F2A93B] font-bold'
                                            : 'bg-[#1A202C] text-[#CBD5E0] border-[#4A5568] hover:border-[#F2A93B]/60'
                                        }`}
                                      >
                                        <span>{mo.nombre}</span>
                                        {mo.cantidadTotal > 0 && (
                                          <span className="ml-1 text-[10px] opacity-85 font-['IBM_Plex_Mono',monospace]">
                                            ({mo.cantidadTotal.toLocaleString('es-PE')} u)
                                          </span>
                                        )}
                                      </button>
                                    );
                                  })}
                                </div>
                              </div>
                            )}
                          </div>
                        );
                      }

                      // Machine without OP or production
                      const tm = entry.tm;
                      return (
                        <div
                          key={entry.id}
                          className="rounded-xl border border-[#2D3748] bg-[#1A202C]/70 p-2.5 flex items-center justify-between gap-2 flex-wrap"
                        >
                          <div className="flex items-center gap-1.5 flex-wrap">
                            <span className="font-['IBM_Plex_Mono',monospace] font-bold text-white">
                              {tm.nombre}
                            </span>
                            {tm.codigo && (
                              <span className="text-[10px] font-['IBM_Plex_Mono',monospace] text-[#A0AEC0]">
                                ({tm.codigo})
                              </span>
                            )}
                            <span className="text-[10px] px-1.5 py-0.5 rounded bg-[#2D3748] text-[#A0AEC0] border border-[#4A5568]">
                              {tm.activa === false ? 'Inactiva en Tareo' : 'Activa · Sin OP'}
                            </span>
                            {tm.motivoParada && (
                              <span className="text-[10px] px-1.5 py-0.5 rounded bg-[#E53E3E]/15 text-[#FC8181] border border-[#E53E3E]/30">
                                {tm.motivoParada}
                              </span>
                            )}
                          </div>
                          {tm.personal && <span className="text-[10.5px] text-[#A0AEC0]">{tm.personal}</span>}
                        </div>
                      );
                    })}
                  </div>
                );
              })()}

              {/* Validation Alert Banner */}
              {erroresValidacion.length > 0 && (
                <div className="p-2.5 rounded-xl bg-[#3A2E1B]/80 border border-[#F2A93B]/60 text-[11px] text-[#F6AD55] space-y-1">
                  <div className="font-bold flex items-center gap-1.5">
                    <AlertTriangle size={14} />
                    <span>Completa la selección / cuadre de modelos antes de aplicar:</span>
                  </div>
                  <ul className="m-0 pl-4 space-y-0.5">
                    {erroresValidacion.slice(0, 4).map((e, i) => (
                      <li key={i}>{e}</li>
                    ))}
                  </ul>
                </div>
              )}
            </div>
          )}
        </div>

        {/* Footer */}
        <div className="px-3 sm:px-4 py-2.5 sm:py-3 border-t border-[#2D3748] bg-[#232A38] shrink-0 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-2">
          <div className="text-[11px] text-[#A0AEC0]">
            {erroresValidacion.length > 0
              ? `${erroresValidacion.length} pendiente(s) por cuadrar o seleccionar modelo`
              : payload
              ? 'Listo para aplicar sin duplicar lo ya registrado'
              : ''}
          </div>
          <div className="flex items-center justify-end gap-2 sm:ml-auto w-full sm:w-auto">
            <button
              type="button"
              onClick={onClose}
              className="py-2 px-4 rounded-xl border border-[#4A5568] text-[#CBD5E0] hover:text-white text-xs font-semibold cursor-pointer"
            >
              Cancelar
            </button>
            <button
              type="button"
              disabled={!payload || erroresValidacion.length > 0}
              onClick={handleAplicar}
              className="flex-1 sm:flex-none flex items-center justify-center gap-1.5 bg-[#F2A93B] text-[#12161F] py-2 px-4 rounded-xl text-xs font-bold uppercase font-['Oswald',sans-serif] tracking-wider cursor-pointer hover:brightness-105 disabled:opacity-40 disabled:cursor-not-allowed"
            >
              <Check size={14} />
              <span>Aplicar al Turno</span>
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};
