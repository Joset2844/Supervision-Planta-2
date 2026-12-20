import React, { useState, useEffect, useCallback, useMemo } from 'react';
import { useApp } from '../../context/AppContext';
import {
  History,
  Search,
  ArrowLeft,
  Download,
  Printer,
  Trash2,
  FileSpreadsheet,
  Clock,
  Plus,
  Layers,
  Copy,
  Sun,
  Moon,
  User,
  UserPlus,
  X,
  LogOut,
  ChevronDown,
  ChevronUp,
  ShieldCheck,
  TrendingUp,
  ListChecks,
  CheckSquare,
  ArrowRight,
  Calendar,
} from 'lucide-react';
import {
  getSupabaseConfig,
  sbLogin,
  sbAdminCrearUsuario,
  sbFetch,
} from '../../services/supabase';
import {
  exportarTurnoExcel,
  exportarVariosTurnosExcel,
  exportarMigracion,
  buscarEnCatalogo,
  resolverModelo,
  imprimirTurnoFormatoExcel,
} from '../../services/excel';
import { exportarPdfEficienciaVasosDesdeFilas } from '../../services/pdfEficiencia';
import {
  prepararCopiaTurnoDesdeHistorial,
  resumenPrevioTurnoHistorial,
  FuenteTurnoHistorial,
  ResumenPrevioHistorial,
} from '../../services/historialRestore';
import { TurnoDBRow, FilaTurnoExcel } from '../../types';
import { HistorialOpTab } from './HistorialOpTab';
import { HistorialMaquinaTab } from './HistorialMaquinaTab';
import { AdminGestionMasivaView } from './AdminGestionMasivaView';

export const HistorialDBView: React.FC = () => {
  const {
    session,
    setSession,
    showToast,
    catalogo,
    maquinas,
    setMaquinas,
    turno: turnoActivo,
    setTurno,
    setMetaTurno,
    setActiveTab,
    subTabHistorial,
  } = useApp();

  // Login form (unauthenticated screen is strictly login-only)
  const [hdbUser, setHdbUser] = useState('');
  const [hdbPass, setHdbPass] = useState('');
  const [hdbLoginError, setHdbLoginError] = useState('');

  // Admin User Creation modal state (strictly accessible when admin is logged in)
  const [modalCrearUsuario, setModalCrearUsuario] = useState(false);
  const [nuevoUsuarioNombre, setNuevoUsuarioNombre] = useState('');
  const [nuevoUsuarioPass, setNuevoUsuarioPass] = useState('');
  const [nuevoUsuarioPassConf, setNuevoUsuarioPassConf] = useState('');
  const [creandoUsuario, setCreandoUsuario] = useState(false);
  const [errorCrearUsuario, setErrorCrearUsuario] = useState('');

  // Filters
  const [desde, setDesde] = useState('');
  const [hasta, setHasta] = useState('');
  const [filtroTurno, setFiltroTurno] = useState('');
  const [cargando, setCargando] = useState(false);
  const [turnos, setTurnos] = useState<TurnoDBRow[]>([]);
  const [turnoExpandidoKey, setTurnoExpandidoKey] = useState<string | null>(null);

  // Editor mode
  const [editorActivo, setEditorActivo] = useState(false);
  const [turnoEditando, setTurnoEditando] = useState<{
    fecha: string;
    tipo: string;
    filas: FilaTurnoExcel[];
    editable: boolean;
    creador: string;
    updated_at?: string;
  } | null>(null);
  const [filasEditadas, setFilasEditadas] = useState<FilaTurnoExcel[]>([]);
  const [editorExpandidos, setEditorExpandidos] = useState<Record<string, boolean>>({});
  const [guardandoEdicion, setGuardandoEdicion] = useState(false);

  // Versions mode
  const [modoVersiones, setModoVersiones] = useState(false);
  const [subModoVersiones, setSubModoVersiones] = useState<'resumen' | 'detalle'>('resumen');
  const [versionesTitulo, setVersionesTitulo] = useState('');
  const [versionesTurnoActual, setVersionesTurnoActual] = useState<any>(null);
  const [versionesItems, setVersionesItems] = useState<any[]>([]);
  const [cargandoVersiones, setCargandoVersiones] = useState(false);
  const [versionesResumenStats, setVersionesResumenStats] = useState<{
    total: number;
    turnosCount: number;
    kbTotal: number;
    grupos: any[];
  }>({ total: 0, turnosCount: 0, kbTotal: 0, grupos: [] });

  // Modal states for safe deletions without window.confirm or prompt
  const [turnoAEliminar, setTurnoAEliminar] = useState<TurnoDBRow | null>(null);
  const [eliminandoTurno, setEliminandoTurno] = useState(false);
  const [confirmVersionModal, setConfirmVersionModal] = useState<{
    titulo: string;
    mensaje: string;
    detalle?: string;
    onConfirm: () => Promise<void>;
  } | null>(null);
  const [procesandoConfirmModal, setProcesandoConfirmModal] = useState(false);
  const [modalLimpiarDias, setModalLimpiarDias] = useState(false);
  const [diasLimpiezaSeleccionados, setDiasLimpiezaSeleccionados] = useState<number>(30);
  const [modalCopiar, setModalCopiar] = useState<{
    filas: FilaTurnoExcel[];
    turnoData: any;
    fechaDestino: string;
    tipoDestino: string;
    autorEmail: string;
  } | null>(null);
  const [modalCopiarAProduccion, setModalCopiarAProduccion] = useState<{
    fuente: FuenteTurnoHistorial;
    etiqueta: string;
    resumen: ResumenPrevioHistorial;
    soloActivarDelTurno: boolean;
    incluirAvances: boolean;
    copiarFechaYTurno: boolean;
  } | null>(null);

  // Admin bulk audit & shift multi-delete states
  const [modoGestionMasiva, setModoGestionMasiva] = useState(false);
  const [modoSeleccionTurnos, setModoSeleccionTurnos] = useState(false);
  const [turnosSeleccionadosKeys, setTurnosSeleccionadosKeys] = useState<Set<string>>(new Set());
  const [modalEliminarTurnosMasivo, setModalEliminarTurnosMasivo] = useState<TurnoDBRow[] | null>(null);
  const [eliminandoTurnosMasivo, setEliminandoTurnosMasivo] = useState(false);

  // Admin status: strictly the designated administrator (josetejera44@gmail.com or user/email 'admin')
  const esAdmin = Boolean(
    session && (
      session.email?.toLowerCase() === 'josetejera44@gmail.com' ||
      session.usuario?.toLowerCase() === 'admin' ||
      session.email?.toLowerCase() === 'admin@planta.local' ||
      session.email?.toLowerCase().startsWith('admin@')
    )
  );

  // Helper to verify if a shift is within the 24-hour editing window
  const esMenorDe24Horas = (fechaStr: string, updatedAtStr?: string): boolean => {
    try {
      if (updatedAtStr) {
        const time = new Date(updatedAtStr).getTime();
        if (!isNaN(time)) {
          const diffHoras = (Date.now() - time) / (1000 * 60 * 60);
          return diffHoras <= 24;
        }
      }
      const endOfDay = new Date(`${fechaStr}T23:59:59`).getTime();
      const diffHoras = (Date.now() - endOfDay) / (1000 * 60 * 60);
      return diffHoras <= 24;
    } catch {
      return false;
    }
  };

  const fechaCorta = (f: string) => {
    const p = String(f).split('-');
    return p.length === 3 ? `${p[2]}/${p[1]}/${p[0]}` : f;
  };

  const fechaHoraCorta = (iso: string) => {
    return iso
      ? new Date(iso).toLocaleString('es-PE', {
          day: '2-digit',
          month: '2-digit',
          year: 'numeric',
          hour: '2-digit',
          minute: '2-digit',
        })
      : '—';
  };

  const totalFilas = (fs: FilaTurnoExcel[]) => (fs || []).reduce((a, f) => a + (f.total || 0), 0);
  const kbDe = (o: any) => {
    try {
      return Math.round(JSON.stringify(o).length / 1024);
    } catch {
      return 0;
    }
  };

  const handleLogin = async () => {
    const cfg = getSupabaseConfig(false);
    if (!cfg) return;
    setHdbLoginError('');
    if (!hdbUser || !hdbPass) {
      setHdbLoginError('Ingresa usuario o correo y contraseña');
      return;
    }
    try {
      const s = await sbLogin(cfg, hdbUser, hdbPass);
      showToast('ok', 'Sesión iniciada');
      setSession(s);
      setHdbPass('');
    } catch (err: any) {
      setHdbLoginError(err.message || 'Error de autenticación');
    }
  };

  const handleAdminCrearUsuario = async (e?: React.FormEvent) => {
    if (e) e.preventDefault();
    if (!esAdmin) return;
    setErrorCrearUsuario('');
    const u = nuevoUsuarioNombre.trim();
    const p = nuevoUsuarioPass.trim();
    const pConf = nuevoUsuarioPassConf.trim();

    if (!u) {
      setErrorCrearUsuario('Ingresa el nombre de usuario o correo para la nueva cuenta');
      return;
    }
    if (!p || p.length < 6) {
      setErrorCrearUsuario('La contraseña debe tener al menos 6 caracteres');
      return;
    }
    if (p !== pConf) {
      setErrorCrearUsuario('Las contraseñas no coinciden');
      return;
    }

    const cfg = getSupabaseConfig(false);
    if (!cfg) return;

    setCreandoUsuario(true);
    try {
      await sbAdminCrearUsuario(cfg, u, p);
      showToast('ok', `Usuario "${u}" creado exitosamente.`);
      setNuevoUsuarioNombre('');
      setNuevoUsuarioPass('');
      setNuevoUsuarioPassConf('');
      setModalCrearUsuario(false);
    } catch (err: any) {
      setErrorCrearUsuario(err.message || 'Error al registrar usuario en Supabase');
    } finally {
      setCreandoUsuario(false);
    }
  };

  const buscarHistorial = useCallback(async () => {
    const cfg = getSupabaseConfig(false);
    if (!cfg) return;
    setCargando(true);
    let q = 'turnos?select=fecha,tipo,filas,turno,created_by,created_by_email,updated_at&order=fecha.desc,tipo.asc&limit=100';
    if (desde) q += '&fecha=gte.' + desde;
    if (hasta) q += '&fecha=lte.' + hasta;
    if (filtroTurno) q += '&tipo=eq.' + filtroTurno;

    try {
      const rows: TurnoDBRow[] = await sbFetch(cfg, q, undefined, session);
      setTurnos(rows || []);
    } catch (err: any) {
      showToast('error', 'Error al leer historial: ' + (err.message || ''));
    } finally {
      setCargando(false);
    }
  }, [desde, hasta, filtroTurno, session, showToast]);

  useEffect(() => {
    if (session) {
      buscarHistorial();
    }
  }, [session, buscarHistorial]);

  // Abrir editor
  const abrirEditor = (rec: TurnoDBRow, editable: boolean) => {
    setTurnoEditando({
      fecha: rec.fecha,
      tipo: rec.tipo,
      filas: rec.filas || [],
      editable,
      creador: rec.created_by_email || '',
      updated_at: rec.updated_at,
    });
    setFilasEditadas(JSON.parse(JSON.stringify(rec.filas || [])));
    setEditorExpandidos({});
    setEditorActivo(true);
    setModoVersiones(false);
  };

  const totalEditor = useMemo(() => {
    return filasEditadas.reduce((a, f) => a + (f.total || 0), 0);
  }, [filasEditadas]);

  const handleGuardarCambiosEditor = async () => {
    if (!turnoEditando || !turnoEditando.editable) return;
    if (!session) {
      showToast('error', 'Inicia sesión primero');
      return;
    }
    if (!esAdmin) {
      if (turnoEditando.creador && turnoEditando.creador.toLowerCase() !== session.email?.toLowerCase()) {
        showToast('error', 'Solo el autor o el administrador pueden modificar este turno');
        return;
      }
      if (!esMenorDe24Horas(turnoEditando.fecha, turnoEditando.updated_at)) {
        showToast('error', 'Han pasado más de 24 horas. Solo el administrador puede modificar este turno.');
        return;
      }
    }
    const cfg = getSupabaseConfig(false);
    if (!cfg) return;

    setGuardandoEdicion(true);
    try {
      await sbFetch(
        cfg,
        `turnos?fecha=eq.${turnoEditando.fecha}&tipo=eq.${turnoEditando.tipo}`,
        {
          method: 'PATCH',
          json: { filas: filasEditadas, updated_at: new Date().toISOString() },
          prefer: 'return=minimal',
        },
        session
      );
      showToast('ok', 'Cambios guardados en el historial');
      setEditorActivo(false);
      setTurnoEditando(null);
      buscarHistorial();
    } catch (err: any) {
      showToast('error', 'No se pudo guardar: ' + (err.message || ''));
    } finally {
      setGuardandoEdicion(false);
    }
  };

  const handleEliminarTurno = (rec: TurnoDBRow) => {
    if (!esAdmin) {
      showToast('error', 'Solo el administrador tiene permisos para eliminar turnos');
      return;
    }
    setTurnoAEliminar(rec);
  };

  const ejecutarEliminarTurno = async () => {
    if (!turnoAEliminar) return;
    const rec = turnoAEliminar;
    const cfg = getSupabaseConfig(false);
    if (!cfg) {
      showToast('error', 'Falta configuración de Supabase');
      return;
    }

    setEliminandoTurno(true);
    try {
      await sbFetch(
        cfg,
        `turnos?fecha=eq.${encodeURIComponent(rec.fecha)}&tipo=eq.${encodeURIComponent(rec.tipo)}`,
        { method: 'DELETE', prefer: 'return=representation' },
        session
      );
      showToast('ok', `Turno ${fechaCorta(rec.fecha)} (${rec.tipo === 'noche' ? 'Noche' : 'Día'}) eliminado`);
      setTurnoAEliminar(null);
      await buscarHistorial();
    } catch (err: any) {
      showToast('error', 'No se pudo borrar: ' + (err.message || ''));
    } finally {
      setEliminandoTurno(false);
    }
  };

  const toggleTurnoSeleccionado = (key: string) => {
    setTurnosSeleccionadosKeys((prev) => {
      const next = new Set(prev);
      if (next.has(key)) next.delete(key);
      else next.add(key);
      return next;
    });
  };

  const turnosSeleccionadosLista = useMemo(() => {
    return turnos.filter((t) => turnosSeleccionadosKeys.has(`${t.fecha}-${t.tipo}`));
  }, [turnos, turnosSeleccionadosKeys]);

  const [exportandoMultiExcel, setExportandoMultiExcel] = useState(false);
  const handleExportarVariosExcel = async () => {
    if (turnosSeleccionadosLista.length === 0) {
      showToast('error', 'Selecciona al menos un turno para exportar');
      return;
    }
    setExportandoMultiExcel(true);
    try {
      await exportarVariosTurnosExcel(
        turnosSeleccionadosLista.map((rec) => ({
          fecha: rec.fecha,
          tipo: rec.tipo,
          filas: rec.filas || [],
          titulo: `PRODUCCION TURNO ${rec.tipo === 'noche' ? 'NOCHE' : 'DIA'} ${fechaCorta(rec.fecha)}`,
        }))
      );
      showToast('ok', `Excel exportado con ${turnosSeleccionadosLista.length} hoja(s) + Resumen`);
    } catch (err: any) {
      showToast('error', err?.message || 'Error al exportar varios turnos');
    } finally {
      setExportandoMultiExcel(false);
    }
  };

  // Date-range quick multi-shift Excel export modal
  const [modalExportarRango, setModalExportarRango] = useState(false);
  const [rangoDesde, setRangoDesde] = useState('');
  const [rangoHasta, setRangoHasta] = useState('');
  const [rangoTipo, setRangoTipo] = useState<'' | 'dia' | 'noche'>('');
  const [rangoConsultarNube, setRangoConsultarNube] = useState(false);
  const [exportandoRango, setExportandoRango] = useState(false);

  // Instant shift comparison panel (zero extra Supabase requests — computed on loaded `turnos`)
  const [mostrarComparativa, setMostrarComparativa] = useState(false);

  const hoyIsoStr = () => {
    const d = new Date();
    return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
  };

  const restarDiasIso = (dias: number) => {
    const d = new Date();
    d.setDate(d.getDate() - dias);
    return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
  };

  const abrirModalExportarRango = () => {
    if (desde || hasta) {
      setRangoDesde(desde || '');
      setRangoHasta(hasta || hoyIsoStr());
    } else if (turnos.length > 0) {
      const fechas = turnos.map((t) => t.fecha).filter(Boolean).sort();
      setRangoDesde(fechas[0] || restarDiasIso(6));
      setRangoHasta(fechas[fechas.length - 1] || hoyIsoStr());
    } else {
      setRangoDesde(restarDiasIso(6));
      setRangoHasta(hoyIsoStr());
    }
    setRangoTipo(filtroTurno === 'dia' || filtroTurno === 'noche' ? filtroTurno : '');
    setRangoConsultarNube(turnos.length === 0);
    setModalExportarRango(true);
  };

  const turnosEnRangoCargados = useMemo(() => {
    return turnos.filter((t) => {
      if (rangoDesde && t.fecha < rangoDesde) return false;
      if (rangoHasta && t.fecha > rangoHasta) return false;
      if (rangoTipo && t.tipo !== rangoTipo) return false;
      return true;
    });
  }, [turnos, rangoDesde, rangoHasta, rangoTipo]);

  const totalUnidadesRangoCargados = useMemo(() => {
    return turnosEnRangoCargados.reduce((acc, t) => acc + totalFilas(t.filas || []), 0);
  }, [turnosEnRangoCargados]);

  const handleDescargarExcelPorRango = async () => {
    if (rangoDesde && rangoHasta && rangoDesde > rangoHasta) {
      showToast('error', 'La fecha "Desde" no puede ser mayor que "Hasta"');
      return;
    }

    setExportandoRango(true);
    try {
      let listaAExportar: TurnoDBRow[] = turnosEnRangoCargados;

      if (rangoConsultarNube) {
        const cfg = getSupabaseConfig(false);
        if (!cfg) {
          showToast('error', 'Falta configuración de Supabase');
          return;
        }
        let q = 'turnos?select=fecha,tipo,filas,turno,created_by,created_by_email,updated_at&order=fecha.asc,tipo.asc&limit=500';
        if (rangoDesde) q += '&fecha=gte.' + rangoDesde;
        if (rangoHasta) q += '&fecha=lte.' + rangoHasta;
        if (rangoTipo) q += '&tipo=eq.' + rangoTipo;
        const rows: TurnoDBRow[] = await sbFetch(cfg, q, undefined, session);
        listaAExportar = rows || [];
      }

      if (listaAExportar.length === 0) {
        showToast('error', 'No hay turnos en el rango elegido');
        return;
      }

      await exportarVariosTurnosExcel(
        listaAExportar.map((rec) => ({
          fecha: rec.fecha,
          tipo: rec.tipo,
          filas: rec.filas || [],
          titulo: `PRODUCCION TURNO ${rec.tipo === 'noche' ? 'NOCHE' : 'DIA'} ${fechaCorta(rec.fecha)}`,
        }))
      );
      showToast('ok', `Excel exportado: Resumen + ${listaAExportar.length} turno(s)`);
      setModalExportarRango(false);
    } catch (err: any) {
      showToast('error', err?.message || 'Error al exportar Excel por rango');
    } finally {
      setExportandoRango(false);
    }
  };

  const comparativaTurnos = useMemo(() => {
    const empty = { count: 0, total: 0, merma: 0, maqSum: 0 };
    const dia = { ...empty };
    const noche = { ...empty };

    const items = turnos.map((t) => {
      const filas = t.filas || [];
      const total = filas.reduce((a, f) => a + (f.total || 0), 0);
      const merma = filas.reduce((a, f) => a + (f.merma || 0), 0);
      const maqs = new Set(filas.map((f) => String(f.maquina || '').trim().toLowerCase()).filter(Boolean)).size;
      const bucket = t.tipo === 'noche' ? noche : dia;
      bucket.count += 1;
      bucket.total += total;
      bucket.merma += merma;
      bucket.maqSum += maqs;
      return {
        key: `${t.fecha}-${t.tipo}`,
        fecha: t.fecha,
        tipo: t.tipo,
        total,
        merma,
        pctMerma: total > 0 ? (merma / total) * 100 : 0,
      };
    });

    const recientes = [...items]
      .sort((a, b) => {
        const cmp = String(a.fecha || '').localeCompare(String(b.fecha || ''));
        if (cmp !== 0) return cmp;
        return (a.tipo === 'noche' ? 1 : 0) - (b.tipo === 'noche' ? 1 : 0);
      })
      .slice(-14);

    const maxTotal = Math.max(...recientes.map((x) => x.total), 1);
    return { dia, noche, recientes, maxTotal };
  }, [turnos]);

  const ejecutarEliminarTurnosMasivo = async () => {
    if (!esAdmin || !modalEliminarTurnosMasivo || modalEliminarTurnosMasivo.length === 0) return;
    const cfg = getSupabaseConfig(false);
    if (!cfg) {
      showToast('error', 'Falta configuración de Supabase');
      return;
    }

    setEliminandoTurnosMasivo(true);
    try {
      let eliminados = 0;
      for (const rec of modalEliminarTurnosMasivo) {
        await sbFetch(
          cfg,
          `turnos?fecha=eq.${encodeURIComponent(rec.fecha)}&tipo=eq.${encodeURIComponent(rec.tipo)}`,
          { method: 'DELETE', prefer: 'return=representation' },
          session
        );
        eliminados++;
      }
      showToast('ok', `${eliminados} turno(s) eliminados del historial`);
      setModalEliminarTurnosMasivo(null);
      setTurnosSeleccionadosKeys(new Set());
      setModoSeleccionTurnos(false);
      await buscarHistorial();
    } catch (err: any) {
      showToast('error', 'No se pudo completar la eliminación masiva: ' + (err.message || ''));
    } finally {
      setEliminandoTurnosMasivo(false);
    }
  };

  // Printable PDF report for a past shift matching the Turno Excel format
  const handleImprimirHistorial = (rec: TurnoDBRow) => {
    const filas = rec.filas || [];
    if (!filas.length) {
      showToast('error', 'Este turno no tiene filas');
      return;
    }
    const tipoLabel = rec.tipo === 'noche' ? 'NOCHE' : 'DÍA';
    const titulo = `PRODUCCIÓN TURNO ${tipoLabel} ${fechaCorta(rec.fecha)}`;
    const autor = rec.created_by_email ? rec.created_by_email.split('@')[0] : 'Registro guardado';
    const subtitulo = `${fechaCorta(rec.fecha)} · Turno ${rec.tipo === 'noche' ? 'Noche' : 'Día'} · Guardado por: ${autor}`;
    const nombreBase = `turno_${rec.fecha || 'sin-fecha'}_${rec.tipo || 'dia'}`;
    const archivo = imprimirTurnoFormatoExcel(filas, titulo, subtitulo, maquinas, nombreBase);
    showToast('ok', `PDF generado: ${archivo}`);
  };

  const handleDescargarPdfEficiencia = (rec: TurnoDBRow) => {
    try {
      const res = exportarPdfEficienciaVasosDesdeFilas(
        rec.filas || [],
        maquinas,
        { fecha: rec.fecha, tipo: (rec.tipo as any) || 'dia' }
      );
      showToast('ok', `PDF generado: ${res.nombreArchivo}`);
    } catch (err: any) {
      showToast('error', err?.message || 'Error al generar PDF de eficiencia de Vasos');
    }
  };

  // ================= VERSIONS MANAGEMENT (ADMIN ONLY) =================
  const abrirResumenVersiones = async () => {
    if (!esAdmin) return;
    const cfg = getSupabaseConfig(false);
    if (!cfg) return;

    setModoVersiones(true);
    setSubModoVersiones('resumen');
    setEditorActivo(false);
    setVersionesTitulo('Resumen de versiones');
    setCargandoVersiones(true);

    try {
      const vs: any[] = await sbFetch(
        cfg,
        'turnos_versiones?select=id,fecha,tipo,archivado_en,filas&order=archivado_en.desc&limit=500',
        undefined,
        session
      );
      const rows = vs || [];
      const grupos: Record<string, any> = {};
      const orden: string[] = [];
      let kbTotal = 0;

      rows.forEach((v) => {
        const k = `${v.fecha}|${v.tipo}`;
        if (!grupos[k]) {
          grupos[k] = { fecha: v.fecha, tipo: v.tipo, n: 0, kb: 0, ultima: v.archivado_en };
          orden.push(k);
        }
        const kb = kbDe(v.filas);
        grupos[k].n++;
        grupos[k].kb += kb;
        kbTotal += kb;
      });

      setVersionesResumenStats({
        total: rows.length,
        turnosCount: orden.length,
        kbTotal,
        grupos: orden.map((k) => grupos[k]),
      });
    } catch (err: any) {
      showToast('error', 'Error al leer versiones: ' + (err.message || ''));
    } finally {
      setCargandoVersiones(false);
    }
  };

  const abrirVersionesTurno = async (rec: any, origen: 'resumen' | 'detalle') => {
    if (!esAdmin) return;
    const cfg = getSupabaseConfig(false);
    if (!cfg) return;

    setModoVersiones(true);
    setSubModoVersiones('detalle');
    setEditorActivo(false);
    setVersionesTurnoActual(rec);
    setVersionesTitulo(`${fechaCorta(rec.fecha)} · ${rec.tipo === 'noche' ? 'Noche' : 'Día'}`);
    setCargandoVersiones(true);

    try {
      const vs: any[] = await sbFetch(
        cfg,
        `turnos_versiones?select=id,filas,turno,created_by_email,updated_at,archivado_en,accion&fecha=eq.${rec.fecha}&tipo=eq.${rec.tipo}&order=archivado_en.desc&limit=50`,
        undefined,
        session
      );
      const items: any[] = [];
      if (!rec.sinActual) {
        items.push({
          etiqueta: 'ACTUAL',
          filas: rec.filas || [],
          turno: rec.turno,
          autor: rec.created_by_email,
          cuando: rec.updated_at,
          cuandoTxt: 'guardado',
        });
      }
      (vs || []).forEach((v) => {
        items.push({
          id: v.id,
          etiqueta: v.accion === 'DELETE' ? 'BORRADO' : 'VERSIÓN ANTERIOR',
          filas: v.filas || [],
          turno: v.turno,
          autor: v.created_by_email,
          cuando: v.archivado_en,
          cuandoTxt: 'reemplazado',
        });
      });
      setVersionesItems(items);
    } catch (err: any) {
      showToast('error', 'Error al leer versiones del turno: ' + (err.message || ''));
    } finally {
      setCargandoVersiones(false);
    }
  };

  // Copiar turno version to another date/shift
  const iniciarCopiarTurno = (filas: FilaTurnoExcel[], turnoData: any, fechaSug: string, tipoSug: string, autorEmail: string) => {
    if (!esAdmin) return;
    setModalCopiar({
      filas,
      turnoData,
      fechaDestino: fechaSug || new Date().toISOString().split('T')[0],
      tipoDestino: tipoSug || 'dia',
      autorEmail: autorEmail || session?.email || '',
    });
  };

  const ejecutarCopiaConfirmada = async () => {
    if (!modalCopiar || !esAdmin) return;
    const { filas, turnoData, fechaDestino, tipoDestino, autorEmail } = modalCopiar;
    const fTrim = fechaDestino.trim();
    const tTrim = tipoDestino.trim().toLowerCase();
    if (!/^\d{4}-\d{2}-\d{2}$/.test(fTrim)) {
      showToast('error', 'Fecha inválida. Debe ser AAAA-MM-DD');
      return;
    }
    const cfg = getSupabaseConfig(false);
    if (!cfg) return;

    try {
      const ex: any[] = await sbFetch(cfg, `turnos?select=filas&fecha=eq.${fTrim}&tipo=eq.${tTrim}`, undefined, session);
      const e = ex && ex[0];
      const msg = e
        ? `El turno ${fechaCorta(fTrim)} (${tTrim === 'noche' ? 'Noche' : 'Día'}) ya existe con ${totalFilas(e.filas).toLocaleString('es-PE')} u. ¿Deseas reemplazarlo con ${totalFilas(
            filas
          ).toLocaleString('es-PE')} u?`
        : `¿Crear ${fechaCorta(fTrim)} (${tTrim === 'noche' ? 'Noche' : 'Día'}) con ${totalFilas(filas).toLocaleString('es-PE')} u?`;

      setModalCopiar(null);
      setConfirmVersionModal({
        titulo: 'Confirmar Copia de Turno',
        mensaje: msg,
        detalle: e ? 'El contenido anterior quedará respaldado en el historial de versiones.' : undefined,
        onConfirm: async () => {
          const ahora = new Date().toISOString();
          if (e) {
            await sbFetch(
              cfg,
              `turnos?fecha=eq.${fTrim}&tipo=eq.${tTrim}`,
              { method: 'PATCH', json: { filas, turno: turnoData || null, updated_at: ahora }, prefer: 'return=minimal' },
              session
            );
          } else {
            await sbFetch(
              cfg,
              'turnos',
              {
                method: 'POST',
                json: [
                  {
                    fecha: fTrim,
                    tipo: tTrim,
                    filas,
                    turno: turnoData || null,
                    created_by: session!.user_id,
                    created_by_email: autorEmail || session!.email,
                    updated_at: ahora,
                  },
                ],
                prefer: 'return=minimal',
              },
              session
            );
          }
          showToast('ok', `Guardado en ${fechaCorta(fTrim)} ${tTrim}`);
          buscarHistorial();
        },
      });
    } catch (err: any) {
      showToast('error', 'No se pudo guardar: ' + (err.message || ''));
    }
  };

  const abrirModalCopiarAProduccion = (fuente: FuenteTurnoHistorial, etiquetaCustom?: string) => {
    const resumen = resumenPrevioTurnoHistorial(fuente, maquinas);
    if (resumen.maquinasCount === 0) {
      showToast('error', 'Este turno no tiene máquinas ni filas registradas para copiar');
      return;
    }
    const etiqueta =
      etiquetaCustom ||
      `${fuente.fecha ? fechaCorta(fuente.fecha) : 'Turno'} · ${fuente.tipo === 'noche' ? 'Noche' : 'Día'}`;
    setModalCopiarAProduccion({
      fuente,
      etiqueta,
      resumen,
      soloActivarDelTurno: true,
      incluirAvances: true,
      copiarFechaYTurno: false,
    });
  };

  const ejecutarCopiarAProduccion = () => {
    if (!modalCopiarAProduccion) return;
    const { fuente, soloActivarDelTurno, incluirAvances, copiarFechaYTurno } = modalCopiarAProduccion;
    const res = prepararCopiaTurnoDesdeHistorial({
      fuente,
      maquinasActuales: maquinas,
      catalogo,
      opciones: {
        soloActivarDelTurno,
        incluirAvances,
      },
    });

    setMaquinas(res.maquinasSiguientes);
    setTurno(res.turnoSiguiente);
    if (copiarFechaYTurno && fuente.fecha) {
      setMetaTurno({
        fecha: fuente.fecha,
        tipo: fuente.tipo === 'noche' ? 'noche' : 'dia',
      });
    }

    setModalCopiarAProduccion(null);
    showToast(
      'ok',
      `Copiado a Producción: ${res.resumen.maquinasActivas} máq. activas · ${res.resumen.totalUnidades.toLocaleString('es-PE')} u`
    );
    setActiveTab('produccion');
  };

  // Delete single version
  const handleEliminarVersion = (id: string, totalU: number) => {
    if (!esAdmin) return;
    setConfirmVersionModal({
      titulo: 'Eliminar Versión Archivada',
      mensaje: `¿Deseas eliminar permanentemente esta versión de archivo (${totalU.toLocaleString('es-PE')} u)?`,
      detalle: 'Esta acción no se puede deshacer.',
      onConfirm: async () => {
        const cfg = getSupabaseConfig(false);
        if (!cfg) return;
        await sbFetch(cfg, 'rpc/borrar_versiones', { method: 'POST', json: { p_id: id }, prefer: 'return=representation' }, session);
        showToast('ok', 'Versión eliminada');
        if (versionesTurnoActual) abrirVersionesTurno(versionesTurnoActual, subModoVersiones);
      },
    });
  };

  // Bulk delete versions of a shift
  const handleEliminarTodasVersionesDeTurno = (fecha: string, tipo: string) => {
    if (!esAdmin) return;
    setConfirmVersionModal({
      titulo: 'Eliminar Versiones Archivadas',
      mensaje: `¿Borrar todas las versiones archivadas de ${fechaCorta(fecha)} ${tipo === 'noche' ? 'Noche' : 'Día'}?`,
      detalle: 'El turno activo en producción NO será modificado. Solo se eliminarán las copias históricas de respaldo.',
      onConfirm: async () => {
        const cfg = getSupabaseConfig(false);
        if (!cfg) return;
        const rows: any[] = await sbFetch(
          cfg,
          `turnos_versiones?select=id&fecha=eq.${encodeURIComponent(fecha)}&tipo=eq.${encodeURIComponent(tipo)}&limit=1000`,
          undefined,
          session
        );
        const ids = (rows || []).map((r) => r.id);
        if (!ids.length) {
          showToast('error', 'No hay versiones que borrar');
          return;
        }
        for (const id of ids) {
          await sbFetch(cfg, 'rpc/borrar_versiones', { method: 'POST', json: { p_id: id }, prefer: 'return=representation' }, session).catch(() => {});
        }
        showToast('ok', `${ids.length} versión(es) eliminada(s)`);
        if (subModoVersiones === 'resumen') abrirResumenVersiones();
        else if (versionesTurnoActual) abrirVersionesTurno(versionesTurnoActual, 'detalle');
      },
    });
  };

  // Bulk delete by N days
  const handleBorrarVersionesAntiguas = () => {
    if (!esAdmin) return;
    setModalLimpiarDias(true);
  };

  const ejecutarBorrarVersionesAntiguas = async (dias: number) => {
    if (!esAdmin) return;
    const corte = new Date(Date.now() - dias * 86400000).toISOString();
    const cfg = getSupabaseConfig(false);
    if (!cfg) return;

    setProcesandoConfirmModal(true);
    try {
      const rows: any[] = await sbFetch(
        cfg,
        `turnos_versiones?select=id&archivado_en=lt.${encodeURIComponent(corte)}&limit=1000`,
        undefined,
        session
      );
      const ids = (rows || []).map((r) => r.id);
      if (!ids.length) {
        showToast('ok', 'No hay versiones archivadas antes de esa fecha');
        setModalLimpiarDias(false);
        return;
      }
      let borrados = 0;
      for (const id of ids) {
        await sbFetch(cfg, 'rpc/borrar_versiones', { method: 'POST', json: { p_id: id }, prefer: 'return=representation' }, session).catch(() => {});
        borrados++;
      }
      showToast('ok', `${borrados} versión(es) antigua(s) eliminada(s)`);
      setModalLimpiarDias(false);
      abrirResumenVersiones();
    } catch (err: any) {
      showToast('error', 'No se pudo borrar: ' + (err.message || ''));
    } finally {
      setProcesandoConfirmModal(false);
    }
  };

  // Consult OP / Machine sub-tabs (matching Inventario subtabs behavior)
  if (subTabHistorial === 'buscar_op') {
    return <HistorialOpTab />;
  }
  if (subTabHistorial === 'buscar_maquina') {
    return <HistorialMaquinaTab />;
  }

  // If not logged in: strictly login-only (account creation is hidden from public view and restricted to Admin)
  if (!session) {
    return (
      <div className="bg-[#1A202C] border border-[#2D3748] rounded-2xl p-6 sm:p-8 max-w-md mx-auto shadow-xl">
        <div className="flex items-center gap-2.5 mb-4">
          <div className="w-8 h-8 rounded-lg bg-[#F2A93B] flex items-center justify-center text-[#12161F]">
            <History size={18} />
          </div>
          <h2 className="text-white text-base sm:text-lg font-bold font-['Oswald',sans-serif] tracking-wide uppercase m-0">
            Acceso a Historial en la Nube
          </h2>
        </div>

        <p className="text-xs text-[#CBD5E0] mb-5 leading-relaxed">
          Ingresa con tus credenciales autorizadas para consultar registros y balances de producción en la base de datos de planta.
        </p>

        <form
          onSubmit={(e) => {
            e.preventDefault();
            handleLogin();
          }}
          className="space-y-4 mb-4"
        >
          <div>
            <label className="block text-xs font-semibold text-[#CBD5E0] mb-1.5 uppercase tracking-wide">
              Usuario o Correo
            </label>
            <input
              type="text"
              value={hdbUser}
              onChange={(e) => setHdbUser(e.target.value)}
              placeholder="Ej. supervisor1 o usuario@correo.com"
              className="w-full py-3 px-3.5 rounded-xl border border-[#4A5568] text-base sm:text-sm bg-[#232A38] text-white outline-none focus:border-[#F2A93B] min-h-[46px]"
              autoComplete="username"
            />
          </div>
          <div>
            <label className="block text-xs font-semibold text-[#CBD5E0] mb-1.5 uppercase tracking-wide">
              Contraseña
            </label>
            <input
              type="password"
              value={hdbPass}
              onChange={(e) => setHdbPass(e.target.value)}
              placeholder="Tu contraseña"
              className="w-full py-3 px-3.5 rounded-xl border border-[#4A5568] text-base sm:text-sm bg-[#232A38] text-white outline-none focus:border-[#F2A93B] min-h-[46px]"
              autoComplete="current-password"
            />
          </div>

          {hdbLoginError && (
            <p className="text-[#E53E3E] text-xs bg-[#E53E3E]/10 p-2.5 rounded-lg border border-[#E53E3E]/30 leading-snug m-0">
              {hdbLoginError}
            </p>
          )}

          <button
            type="submit"
            className="w-full bg-[#F2A93B] text-[#12161F] py-3.5 px-4 rounded-xl font-bold uppercase font-['Oswald',sans-serif] tracking-wider text-sm cursor-pointer hover:brightness-105 active:scale-95 transition-all shadow-md min-h-[48px]"
          >
            Iniciar Sesión
          </button>
        </form>

        <div className="pt-3 border-t border-[#2D3748] text-center">
          <p className="text-[11px] text-[#A0AEC0] m-0 leading-normal">
            Por seguridad, la creación de nuevas cuentas está restringida exclusivamente al Administrador de Planta.
          </p>
        </div>
      </div>
    );
  }

  // Admin Bulk Audit & Editing View (cross-shift machine/OP inspection & bulk edit/delete)
  if (modoGestionMasiva && esAdmin) {
    return (
      <AdminGestionMasivaView
        session={session}
        maquinas={maquinas}
        onClose={() => setModoGestionMasiva(false)}
        onDataChanged={buscarHistorial}
        showToast={showToast}
      />
    );
  }

  // Versions Management View
  if (modoVersiones) {
    return (
      <div className="space-y-4 sm:space-y-6">
        <div className="flex items-center justify-between gap-3 bg-[#1A202C] border border-[#2D3748] rounded-2xl p-4 shadow-sm flex-wrap">
          <button
            type="button"
            onClick={() => {
              if (subModoVersiones === 'detalle') {
                abrirResumenVersiones();
              } else {
                setModoVersiones(false);
                buscarHistorial();
              }
            }}
            className="flex items-center gap-1.5 text-xs sm:text-sm font-semibold text-[#CBD5E0] hover:text-white bg-[#232A38] border border-[#4A5568] py-2 px-3.5 rounded-xl cursor-pointer min-h-[40px]"
          >
            <ArrowLeft size={16} /> <span>Volver</span>
          </button>
          <span className="font-['IBM_Plex_Mono',monospace] font-bold text-white text-sm sm:text-base">
            {versionesTitulo}
          </span>
          <div />
        </div>

        {cargandoVersiones ? (
          <div className="border border-dashed border-[#4A5568] rounded-2xl p-8 text-center text-sm text-[#CBD5E0] bg-[#1A202C]">
            Cargando historial de versiones…
          </div>
        ) : subModoVersiones === 'resumen' ? (
          <div className="space-y-4">
            <div className="bg-[#1A202C] border border-[#2D3748] rounded-2xl p-4 sm:p-5 flex flex-col sm:flex-row sm:items-center justify-between gap-3 shadow-sm">
              <div className="text-sm text-white">
                <strong className="text-[#F2A93B] font-['IBM_Plex_Mono',monospace] text-base">{versionesResumenStats.total}</strong> versiones archivadas ·{' '}
                {versionesResumenStats.turnosCount} turnos · ~{versionesResumenStats.kbTotal} KB{' '}
                {versionesResumenStats.total >= 500 && (
                  <span className="text-[#A0AEC0] text-xs block sm:inline mt-1 sm:mt-0">
                    (mostrando 500 más recientes)
                  </span>
                )}
              </div>
              <div>
                <button
                  type="button"
                  onClick={handleBorrarVersionesAntiguas}
                  className="bg-[#E53E3E] text-white py-2 px-3.5 rounded-xl text-xs font-bold uppercase font-['Oswald',sans-serif] tracking-wider cursor-pointer hover:opacity-90 min-h-[38px]"
                >
                  Limpiar antiguas (&gt; N días)…
                </button>
              </div>
            </div>

            <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
              {versionesResumenStats.grupos.map((g, idx) => (
                <div key={idx} className="bg-[#1A202C] border border-[#2D3748] rounded-2xl p-4 flex flex-col justify-between gap-3 shadow-sm">
                  <div>
                    <div className="flex items-center gap-2 mb-1">
                      <span className="font-['IBM_Plex_Mono',monospace] font-bold text-white text-sm">
                        {fechaCorta(g.fecha)}
                      </span>
                      <span
                        className={`text-[10px] font-bold px-2 py-0.5 rounded-md ${
                          g.tipo === 'noche' ? 'bg-[#63B3ED]/20 text-[#63B3ED]' : 'bg-[#F2A93B]/20 text-[#F6AD55]'
                        }`}
                      >
                        {g.tipo === 'noche' ? 'NOCHE' : 'DÍA'}
                      </span>
                    </div>
                    <div className="text-xs text-[#CBD5E0]">
                      {g.n} versión(es) archivada(s) · ~{g.kb} KB
                    </div>
                    <div className="text-[11px] text-[#A0AEC0] mt-0.5">
                      Última modificación: {fechaHoraCorta(g.ultima)}
                    </div>
                  </div>

                  <div className="flex items-center gap-2 pt-2 border-t border-[#2D3748]">
                    <button
                      type="button"
                      onClick={() => {
                        const cfg = getSupabaseConfig(false);
                        if (!cfg) return;
                        sbFetch(
                          cfg,
                          `turnos?select=fecha,tipo,filas,turno,created_by_email,updated_at&fecha=eq.${g.fecha}&tipo=eq.${g.tipo}`,
                          undefined,
                          session
                        ).then((r) => {
                          const rec = (r && r[0]) || { fecha: g.fecha, tipo: g.tipo, sinActual: true };
                          abrirVersionesTurno(rec, 'resumen');
                        });
                      }}
                      className="flex-1 bg-[#F2A93B] text-[#12161F] py-2 px-3 rounded-xl text-xs font-bold uppercase font-['Oswald',sans-serif] tracking-wider cursor-pointer min-h-[38px]"
                    >
                      Ver Versiones
                    </button>
                    <button
                      type="button"
                      onClick={() => handleEliminarTodasVersionesDeTurno(g.fecha, g.tipo)}
                      className="bg-[#232A38] text-[#E53E3E] border border-[#E53E3E]/40 hover:bg-[#E53E3E]/20 py-2 px-3 rounded-xl text-xs font-semibold cursor-pointer min-h-[38px]"
                    >
                      Borrar
                    </button>
                  </div>
                </div>
              ))}
            </div>
          </div>
        ) : (
          <div className="space-y-4">
            {versionesItems.length > 1 && (
              <div className="flex justify-end">
                <button
                  type="button"
                  onClick={() => handleEliminarTodasVersionesDeTurno(versionesTurnoActual.fecha, versionesTurnoActual.tipo)}
                  className="bg-[#E53E3E] text-white py-2 px-3.5 rounded-xl text-xs font-bold uppercase font-['Oswald',sans-serif] tracking-wider cursor-pointer hover:opacity-90 min-h-[38px]"
                >
                  Eliminar todas las anteriores ({versionesItems.length - 1})
                </button>
              </div>
            )}

            <div className="space-y-3">
              {versionesItems.map((it, idx) => (
                <div key={idx} className="bg-[#1A202C] border border-[#2D3748] rounded-2xl p-4 flex flex-col sm:flex-row sm:items-center justify-between gap-3 shadow-sm">
                  <div>
                    <div className="flex items-center gap-2 flex-wrap mb-1">
                      <span className="text-xs font-bold bg-[#3A2E1B] text-[#F6AD55] py-0.5 px-2 rounded-md border border-[#F2A93B]/30 font-['IBM_Plex_Mono',monospace]">
                        {it.etiqueta}
                      </span>
                      <strong className="text-white text-sm font-['IBM_Plex_Mono',monospace]">
                        {totalFilas(it.filas).toLocaleString('es-PE')} u
                      </strong>
                      <span className="text-xs text-[#CBD5E0]">
                        ({it.filas.length} filas · ~{kbDe(it.filas)} KB)
                      </span>
                    </div>
                    <div className="text-xs text-[#A0AEC0]">
                      Por {(it.autor || '?').split('@')[0]} · {it.cuandoTxt} {fechaHoraCorta(it.cuando)}
                    </div>
                  </div>

                  <div className="flex items-center gap-2 flex-wrap">
                    <button
                      type="button"
                      onClick={() => {
                        exportarTurnoExcel(
                          it.filas,
                          `PRODUCCION ${it.etiqueta} ${fechaCorta(versionesTurnoActual.fecha)}`,
                          `version_${versionesTurnoActual.fecha}_${versionesTurnoActual.tipo}`,
                          versionesTurnoActual.fecha,
                          versionesTurnoActual.tipo
                        );
                      }}
                      className="bg-[#38A169] text-white py-2 px-3 rounded-xl text-xs font-bold cursor-pointer min-h-[38px]"
                    >
                      Excel
                    </button>
                    <button
                      type="button"
                      onClick={() =>
                        abrirModalCopiarAProduccion(
                          {
                            fecha: versionesTurnoActual.fecha,
                            tipo: versionesTurnoActual.tipo,
                            filas: it.filas,
                            turno: it.turno,
                          },
                          `${fechaCorta(versionesTurnoActual.fecha)} · ${
                            versionesTurnoActual.tipo === 'noche' ? 'Noche' : 'Día'
                          } (${it.etiqueta})`
                        )
                      }
                      className="bg-[#2B6CB0] hover:bg-[#3182CE] text-white py-2 px-3 rounded-xl text-xs font-bold cursor-pointer min-h-[38px] flex items-center gap-1"
                      title="Traer esta versión a la pestaña Producción"
                    >
                      <ArrowRight size={14} />
                      <span>A Producción</span>
                    </button>
                    <button
                      type="button"
                      onClick={() =>
                        iniciarCopiarTurno(it.filas, it.turno, versionesTurnoActual.fecha, versionesTurnoActual.tipo, it.autor)
                      }
                      className="bg-[#F2A93B] text-[#12161F] py-2 px-3 rounded-xl text-xs font-bold cursor-pointer min-h-[38px]"
                    >
                      Copiar a…
                    </button>
                    {it.id && (
                      <button
                        type="button"
                        onClick={() => handleEliminarVersion(it.id, totalFilas(it.filas))}
                        className="p-2 text-[#E53E3E] hover:bg-[#E53E3E]/20 rounded-xl cursor-pointer min-w-[38px] min-h-[38px] flex items-center justify-center"
                        title="Eliminar esta versión"
                      >
                        <Trash2 size={16} />
                      </button>
                    )}
                  </div>
                </div>
              ))}
            </div>
          </div>
        )}
      </div>
    );
  }

  // Shift Editor View
  if (editorActivo && turnoEditando) {
    const grupos: Record<string, { nombre: string; codigoMaquina: string; indices: number[] }> = {};
    const ordenGrupos: string[] = [];

    filasEditadas.forEach((f, i) => {
      const key = f.maquina || '(sin máquina)';
      if (!grupos[key]) {
        grupos[key] = { nombre: key, codigoMaquina: f.codigoMaquina || '', indices: [] };
        ordenGrupos.push(key);
      }
      grupos[key].indices.push(i);
    });

    const handleUpdateFila = (index: number, updates: Partial<FilaTurnoExcel>) => {
      setFilasEditadas((prev) => {
        const copia = [...prev];
        copia[index] = { ...copia[index], ...updates };
        return copia;
      });
    };

    const handleEliminarFila = (index: number) => {
      setFilasEditadas((prev) => prev.filter((_, i) => i !== index));
    };

    const handleAgregarOpAMaquina = (nombreMaquina: string, codigo: string) => {
      const nL = nombreMaquina.trim().toLowerCase();
      const maqRef = maquinas.find(
        (m) => m.nombre.trim().toLowerCase() === nL || (codigo && (m.codigo || '').trim() === codigo.trim())
      );
      const filaHermana = filasEditadas.find((x) => (x.maquina || '').trim().toLowerCase() === nL);
      setFilasEditadas((prev) => [
        ...prev,
        {
          maquina: nombreMaquina,
          codigoMaquina: codigo || maqRef?.codigo || filaHermana?.codigoMaquina || '',
          tipoProducto: (maqRef?.tipoProducto || filaHermana?.tipoProducto || '').toLowerCase(),
          area: maqRef?.area || filaHermana?.area || '',
          op: '',
          sap: '',
          producto: '',
          total: 0,
          merma: 0,
          observaciones: '',
        },
      ]);
      setEditorExpandidos((prev) => ({ ...prev, [nombreMaquina]: true }));
    };

    const handleAgregarNuevaMaquina = () => {
      const nombre = prompt('Nombre de la máquina para esta nueva fila:', '');
      if (!nombre) return;
      handleAgregarOpAMaquina(nombre.trim(), '');
    };

    return (
      <div className="space-y-4 sm:space-y-6">
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3 bg-[#1A202C] border border-[#2D3748] rounded-2xl p-4 shadow-sm">
          <div className="flex items-center gap-3">
            <button
              type="button"
              onClick={() => {
                setEditorActivo(false);
                setTurnoEditando(null);
              }}
              className="flex items-center gap-1.5 text-xs sm:text-sm font-semibold text-[#CBD5E0] hover:text-white bg-[#232A38] border border-[#4A5568] py-2 px-3.5 rounded-xl cursor-pointer min-h-[40px]"
            >
              <ArrowLeft size={16} /> <span>Volver</span>
            </button>
            <div>
              <span className="font-['IBM_Plex_Mono',monospace] font-bold text-white text-sm sm:text-base">
                {fechaCorta(turnoEditando.fecha)} · {turnoEditando.tipo === 'noche' ? 'Noche' : 'Día'}
              </span>
              {!turnoEditando.editable && (
                <span className="text-xs text-[#F6AD55] bg-[#3A2E1B] border border-[#F2A93B]/30 px-2 py-0.5 rounded-md ml-2 inline-block">
                  Solo lectura{turnoEditando.creador && !esAdmin ? ' (Bloqueado tras 24h · solo Admin)' : ''}
                </span>
              )}
            </div>
          </div>

          {turnoEditando.editable && (
            <button
              type="button"
              disabled={guardandoEdicion}
              onClick={handleGuardarCambiosEditor}
              className="bg-[#F2A93B] text-[#12161F] py-2.5 px-5 rounded-xl text-xs sm:text-sm font-bold uppercase font-['Oswald',sans-serif] tracking-wider cursor-pointer hover:brightness-105 disabled:opacity-50 min-h-[42px] shadow-sm"
            >
              {guardandoEdicion ? 'Guardando...' : 'Guardar Cambios'}
            </button>
          )}
        </div>

        {/* Machine groups accordion */}
        <div className="space-y-3.5">
          {ordenGrupos.map((mKey) => {
            const g = grupos[mKey];
            const abierto = !!editorExpandidos[mKey];
            const sumTot = g.indices.reduce((a, idx) => a + (filasEditadas[idx].total || 0), 0);

            return (
              <div key={mKey} className="bg-[#1A202C] border border-[#2D3748] rounded-2xl p-4 shadow-sm">
                <div
                  onClick={() => setEditorExpandidos((prev) => ({ ...prev, [mKey]: !prev[mKey] }))}
                  className="flex items-center justify-between cursor-pointer py-1"
                >
                  <div>
                    <span className="font-['IBM_Plex_Mono',monospace] font-bold text-white text-base">
                      {g.nombre}
                    </span>
                    {g.codigoMaquina && (
                      <span className="text-xs text-[#A0AEC0] font-['IBM_Plex_Mono',monospace] ml-2">
                        ({g.codigoMaquina})
                      </span>
                    )}
                  </div>
                  <div className="flex items-center gap-2">
                    <span className="font-['IBM_Plex_Mono',monospace] text-sm font-bold text-[#F2A93B] tabular-nums">
                      {sumTot.toLocaleString('es-PE')} u · {g.indices.length} OP
                    </span>
                  </div>
                </div>

                {abierto && (
                  <div className="mt-4 pt-4 border-t border-[#2D3748] space-y-3">
                    {g.indices.map((fIdx) => {
                      const f = filasEditadas[fIdx];
                      const matchC = buscarEnCatalogo(catalogo, f.op);

                      return (
                        <div key={fIdx} className="bg-[#232A38] border border-[#4A5568] rounded-2xl p-3.5 sm:p-4 space-y-3">
                          <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                            <div>
                              <label className="block text-xs font-semibold text-[#CBD5E0] mb-1">OP</label>
                              <input
                                type="text"
                                disabled={!turnoEditando.editable}
                                value={f.op || ''}
                                onChange={(e) => {
                                  const op = e.target.value;
                                  const m = buscarEnCatalogo(catalogo, op);
                                  handleUpdateFila(fIdx, {
                                    op,
                                    producto: m ? m.descripcion : f.producto,
                                    sap: m ? m.sap || '' : f.sap,
                                  });
                                }}
                                className="w-full py-2.5 px-3 rounded-xl border border-[#4A5568] text-base sm:text-sm font-['IBM_Plex_Mono',monospace] bg-[#1A202C] text-white min-h-[44px]"
                              />
                            </div>
                            <div>
                              <label className="block text-xs font-semibold text-[#CBD5E0] mb-1">SAP</label>
                              <input
                                type="text"
                                disabled={!turnoEditando.editable}
                                value={f.sap || ''}
                                onChange={(e) => handleUpdateFila(fIdx, { sap: e.target.value })}
                                className="w-full py-2.5 px-3 rounded-xl border border-[#4A5568] text-base sm:text-sm font-['IBM_Plex_Mono',monospace] bg-[#1A202C] text-white min-h-[44px]"
                              />
                            </div>
                          </div>

                          {matchC && matchC.modelos && matchC.modelos.length > 1 && (
                            <div className="space-y-1.5">
                              <span className="block text-[10.5px] font-semibold uppercase tracking-wide text-[#A0AEC0]">
                                {(f.tipoProducto || '').toLowerCase() === 'pt'
                                  ? 'Modelos (PT · selecciona modelo específico):'
                                  : 'Modelos (PP · Todos o por modelo):'}
                              </span>
                              <div className="flex gap-1.5 flex-wrap">
                                {(f.tipoProducto || '').toLowerCase() !== 'pt' && (
                                  <button
                                    type="button"
                                    disabled={!turnoEditando.editable}
                                    onClick={() =>
                                      handleUpdateFila(fIdx, {
                                        producto: resolverModelo(matchC, -1).descripcion,
                                        sap: '',
                                      })
                                    }
                                    className={`py-1 px-2.5 rounded-lg text-xs font-semibold border min-h-[36px] ${
                                      f.producto === resolverModelo(matchC, -1).descripcion && !f.sap
                                        ? 'bg-[#F2A93B] text-[#12161F] border-[#F2A93B]'
                                        : 'bg-[#1A202C] text-[#CBD5E0] border-[#4A5568]'
                                    }`}
                                  >
                                    Todos (Base)
                                  </button>
                                )}
                                {matchC.modelos.map((mo, i) => (
                                  <button
                                    key={i}
                                    type="button"
                                    disabled={!turnoEditando.editable}
                                    onClick={() => handleUpdateFila(fIdx, { producto: mo.descripcion, sap: mo.sap || '' })}
                                    className={`py-1 px-2.5 rounded-lg text-xs font-semibold border min-h-[36px] ${
                                      f.producto === mo.descripcion || (mo.sap && f.sap === mo.sap)
                                        ? 'bg-[#F2A93B] text-[#12161F] border-[#F2A93B]'
                                        : 'bg-[#1A202C] text-[#CBD5E0] border-[#4A5568]'
                                    }`}
                                  >
                                    {mo.modelo || mo.descripcion || `Modelo ${i + 1}`}
                                    {mo.cantidadTotal && Number(mo.cantidadTotal) > 0
                                      ? ` (${Number(mo.cantidadTotal).toLocaleString('es-PE')} u)`
                                      : ''}
                                  </button>
                                ))}
                              </div>
                            </div>
                          )}

                          <div>
                            <label className="block text-xs font-semibold text-[#CBD5E0] mb-1">Producto</label>
                            <input
                              type="text"
                              disabled={!turnoEditando.editable}
                              value={f.producto || ''}
                              onChange={(e) => handleUpdateFila(fIdx, { producto: e.target.value })}
                              className="w-full py-2.5 px-3 rounded-xl border border-[#4A5568] text-base sm:text-sm bg-[#1A202C] text-white min-h-[44px]"
                            />
                          </div>

                          <div className="grid grid-cols-2 gap-3">
                            <div>
                              <label className="block text-xs font-semibold text-[#CBD5E0] mb-1">Total Unidades</label>
                              <input
                                type="number"
                                inputMode="numeric"
                                min="0"
                                disabled={!turnoEditando.editable}
                                value={f.total || 0}
                                onChange={(e) => handleUpdateFila(fIdx, { total: parseInt(e.target.value, 10) || 0 })}
                                className="w-full py-2.5 px-3 rounded-xl border border-[#4A5568] text-base sm:text-sm font-['IBM_Plex_Mono',monospace] bg-[#1A202C] text-white min-h-[44px]"
                              />
                            </div>
                            <div>
                              <label className="block text-xs font-semibold text-[#CBD5E0] mb-1">Merma</label>
                              <input
                                type="number"
                                inputMode="numeric"
                                min="0"
                                disabled={!turnoEditando.editable}
                                value={f.merma || 0}
                                onChange={(e) => handleUpdateFila(fIdx, { merma: parseInt(e.target.value, 10) || 0 })}
                                className="w-full py-2.5 px-3 rounded-xl border border-[#4A5568] text-base sm:text-sm font-['IBM_Plex_Mono',monospace] bg-[#1A202C] text-white min-h-[44px]"
                              />
                            </div>
                          </div>

                          <div className="grid grid-cols-2 gap-3">
                            <div>
                              <label className="block text-xs font-semibold text-[#CBD5E0] mb-1">Tipo</label>
                              <select
                                disabled={!turnoEditando.editable}
                                value={f.tipoProducto || ''}
                                onChange={(e) => handleUpdateFila(fIdx, { tipoProducto: e.target.value })}
                                className="w-full py-2.5 px-3 rounded-xl border border-[#4A5568] text-base sm:text-sm bg-[#1A202C] text-white min-h-[44px]"
                              >
                                <option value="">Sin tipo</option>
                                <option value="pp">PP (Proceso)</option>
                                <option value="pt">PT (Terminado)</option>
                              </select>
                            </div>
                            <div>
                              <label className="block text-xs font-semibold text-[#CBD5E0] mb-1">Área</label>
                              <select
                                disabled={!turnoEditando.editable}
                                value={f.area || ''}
                                onChange={(e) => handleUpdateFila(fIdx, { area: e.target.value })}
                                className="w-full py-2.5 px-3 rounded-xl border border-[#4A5568] text-base sm:text-sm bg-[#1A202C] text-white min-h-[44px]"
                              >
                                <option value="">Sin área</option>
                                <option value="vasos_envases">Vasos y Envases</option>
                                <option value="papel_carton">Papel y Cartón</option>
                              </select>
                            </div>
                          </div>

                          <div>
                            <label className="block text-xs font-semibold text-[#CBD5E0] mb-1">Observaciones</label>
                            <input
                              type="text"
                              disabled={!turnoEditando.editable}
                              value={f.observaciones || ''}
                              onChange={(e) => handleUpdateFila(fIdx, { observaciones: e.target.value })}
                              className="w-full py-2.5 px-3 rounded-xl border border-[#4A5568] text-base sm:text-sm bg-[#1A202C] text-white min-h-[44px]"
                            />
                          </div>

                          {turnoEditando.editable && (
                            <div className="flex justify-end pt-1">
                              <button
                                type="button"
                                onClick={() => handleEliminarFila(fIdx)}
                                className="text-[#E53E3E] text-xs font-semibold border border-[#E53E3E]/40 hover:bg-[#E53E3E]/15 py-2 px-3 rounded-lg cursor-pointer min-h-[36px]"
                              >
                                Eliminar fila
                              </button>
                            </div>
                          )}
                        </div>
                      );
                    })}

                    {turnoEditando.editable && (
                      <button
                        type="button"
                        onClick={() => handleAgregarOpAMaquina(g.nombre, g.codigoMaquina)}
                        className="w-full py-3 bg-[#232A38] text-white border border-[#4A5568] rounded-xl text-xs font-bold uppercase font-['Oswald',sans-serif] tracking-wider cursor-pointer hover:bg-[#2D3748] min-h-[44px]"
                      >
                        + Agregar OP a {g.nombre}
                      </button>
                    )}
                  </div>
                )}
              </div>
            );
          })}
        </div>

        {turnoEditando.editable && (
          <button
            type="button"
            onClick={handleAgregarNuevaMaquina}
            className="w-full py-3.5 bg-[#232A38] text-white border border-[#4A5568] rounded-xl text-xs sm:text-sm font-bold uppercase font-['Oswald',sans-serif] tracking-wider cursor-pointer hover:bg-[#2D3748] min-h-[46px]"
          >
            + Agregar Otra Máquina
          </button>
        )}

        <div className="bg-[#1A202C] border border-[#2D3748] rounded-2xl p-4 flex items-center justify-between">
          <span className="text-xs font-bold text-[#CBD5E0] font-['Oswald',sans-serif] tracking-wider uppercase">
            Total del Turno Editado
          </span>
          <span className="font-['IBM_Plex_Mono',monospace] text-xl font-bold text-[#F2A93B] tabular-nums">
            {totalEditor.toLocaleString('es-PE')} u
          </span>
        </div>
      </div>
    );
  }

  // Normal List View
  return (
    <div className="space-y-4 sm:space-y-6">
      {/* Filter panel */}
      <div className="bg-[#1A202C] border border-[#2D3748] rounded-2xl p-4 sm:p-5 shadow-sm space-y-3.5">
        <div className="flex items-center justify-between pb-2 border-b border-[#2D3748] flex-wrap gap-2">
          <div className="flex items-center gap-2">
            <History size={18} className="text-[#F2A93B]" />
            <h2 className="m-0 text-sm sm:text-base font-bold text-white font-['Oswald',sans-serif] tracking-wide uppercase">
              Historial de Turnos (Nube)
            </h2>
            {esAdmin && (
              <span className="text-[10px] font-bold bg-[#F2A93B]/20 text-[#F6AD55] border border-[#F2A93B]/40 px-2 py-0.5 rounded-md font-['IBM_Plex_Mono',monospace] flex items-center gap-1">
                <ShieldCheck size={12} /> ADMIN
              </span>
            )}
          </div>
          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={() => setSession(null)}
              className="flex items-center gap-1 text-xs text-[#CBD5E0] hover:text-[#E53E3E] cursor-pointer bg-transparent border-none p-1"
            >
              <LogOut size={14} />
              <span>Salir ({session.usuario})</span>
            </button>
          </div>
        </div>

        <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
          <div>
            <label className="block text-xs font-semibold text-[#CBD5E0] mb-1 uppercase tracking-wide">Desde</label>
            <input
              type="date"
              value={desde}
              onChange={(e) => setDesde(e.target.value)}
              className="w-full py-2.5 px-3 rounded-xl border border-[#4A5568] text-sm font-['IBM_Plex_Mono',monospace] bg-[#232A38] text-white outline-none min-h-[44px]"
            />
          </div>
          <div>
            <label className="block text-xs font-semibold text-[#CBD5E0] mb-1 uppercase tracking-wide">Hasta</label>
            <input
              type="date"
              value={hasta}
              onChange={(e) => setHasta(e.target.value)}
              className="w-full py-2.5 px-3 rounded-xl border border-[#4A5568] text-sm font-['IBM_Plex_Mono',monospace] bg-[#232A38] text-white outline-none min-h-[44px]"
            />
          </div>
          <div>
            <label className="block text-xs font-semibold text-[#CBD5E0] mb-1 uppercase tracking-wide">Turno</label>
            <select
              value={filtroTurno}
              onChange={(e) => setFiltroTurno(e.target.value)}
              className="w-full py-2.5 px-3 rounded-xl border border-[#4A5568] text-sm bg-[#232A38] text-white outline-none min-h-[44px]"
            >
              <option value="">Todos los turnos</option>
              <option value="dia">Turno Día</option>
              <option value="noche">Turno Noche</option>
            </select>
          </div>
        </div>

        <div className="flex flex-col sm:flex-row gap-2 pt-1">
          <button
            type="button"
            onClick={buscarHistorial}
            onDoubleClick={() => getSupabaseConfig(true)}
            title="Doble clic para cambiar URL/clave de Supabase"
            className="flex-1 bg-[#F2A93B] text-[#12161F] py-2.5 px-4 rounded-xl text-xs sm:text-sm font-bold uppercase font-['Oswald',sans-serif] tracking-wider cursor-pointer hover:brightness-105 active:scale-95 transition-all shadow-sm min-h-[42px] flex items-center justify-center gap-2"
          >
            <Search size={16} />
            <span>{cargando ? 'Buscando...' : 'Buscar Registros'}</span>
          </button>

          {(desde || hasta || filtroTurno) && (
            <button
              type="button"
              onClick={() => {
                setDesde('');
                setHasta('');
                setFiltroTurno('');
              }}
              className="bg-[#232A38] text-[#CBD5E0] hover:text-white border border-[#4A5568] py-2.5 px-3 rounded-xl text-xs font-semibold cursor-pointer active:scale-95 min-h-[42px] flex items-center justify-center gap-1.5"
            >
              <span>Ver Todos (Quitar Filtros)</span>
            </button>
          )}

          <button
            type="button"
            onClick={abrirModalExportarRango}
            className="bg-[#1F7A45] hover:bg-[#38A169] text-white py-2.5 px-3 rounded-xl text-xs sm:text-sm font-bold cursor-pointer active:scale-95 min-h-[42px] flex items-center justify-center gap-1.5"
            title="Elegir un rango de fechas para descargar varios turnos en un solo Excel con hoja Resumen"
          >
            <FileSpreadsheet size={15} />
            <span>Excel por Rango</span>
          </button>

          <button
            type="button"
            onClick={() => {
              setModoSeleccionTurnos((prev) => {
                const next = !prev;
                if (!next) setTurnosSeleccionadosKeys(new Set());
                return next;
              });
            }}
            className={`py-2.5 px-3 rounded-xl text-xs sm:text-sm font-semibold cursor-pointer active:scale-95 min-h-[42px] flex items-center justify-center gap-1.5 border ${
              modoSeleccionTurnos
                ? 'bg-[#38A169]/20 text-[#68D391] border-[#38A169]/60'
                : 'bg-[#232A38] text-[#CBD5E0] border-[#4A5568] hover:text-white'
            }`}
            title="Seleccionar varios turnos para exportarlos juntos en un Excel (o eliminar en lote si eres Admin)"
          >
            <CheckSquare size={15} />
            <span>{modoSeleccionTurnos ? 'Cancelar Selección' : 'Seleccionar Turnos'}</span>
          </button>

          {esAdmin && (
            <>
              <button
                type="button"
                onClick={() => {
                  setModoGestionMasiva(true);
                  setModoVersiones(false);
                  setEditorActivo(false);
                }}
                className="bg-[#3A2E1B] text-[#F6AD55] border border-[#F2A93B]/60 hover:bg-[#F2A93B]/25 py-2.5 px-3.5 rounded-xl text-xs sm:text-sm font-bold cursor-pointer active:scale-95 min-h-[42px] flex items-center justify-center gap-1.5"
                title="Auditar, editar o eliminar registros de máquinas/OPs entre múltiples turnos"
              >
                <ListChecks size={16} />
                <span>Revisión / Edición Masiva</span>
              </button>

              <button
                type="button"
                onClick={() => {
                  setErrorCrearUsuario('');
                  setNuevoUsuarioNombre('');
                  setNuevoUsuarioPass('');
                  setNuevoUsuarioPassConf('');
                  setModalCrearUsuario(true);
                }}
                className="bg-[#1F7A45]/30 text-[#48BB78] border border-[#38A169]/50 hover:bg-[#38A169]/30 py-2.5 px-3.5 rounded-xl text-xs sm:text-sm font-semibold cursor-pointer active:scale-95 min-h-[42px] flex items-center justify-center gap-1.5"
                title="Crear nueva cuenta para operario o supervisor"
              >
                <UserPlus size={16} />
                <span>Crear Cuenta (Admin)</span>
              </button>

              <button
                type="button"
                onClick={abrirResumenVersiones}
                className="bg-[#232A38] text-white border border-[#4A5568] py-2.5 px-3 rounded-xl text-xs sm:text-sm font-semibold cursor-pointer hover:bg-[#2D3748] active:scale-95 min-h-[42px]"
              >
                Control de Versiones (Admin)
              </button>
            </>
          )}
        </div>

        <p className="text-[11px] text-[#A0AEC0] m-0">
          Doble clic o toque en &quot;Buscar Registros&quot; para reconfigurar la URL / clave de Supabase.
        </p>
      </div>

      {/* Bulk Shift Selection Bar (Multi-sheet Excel for all users, Delete for Admin only) */}
      {modoSeleccionTurnos && turnos.length > 0 && (
        <div className="bg-[#182335] border border-[#38A169]/60 rounded-2xl p-3 sm:p-4 flex flex-wrap items-center justify-between gap-2.5 shadow-md">
          <div className="flex flex-wrap items-center gap-2 text-xs">
            <span className="font-['IBM_Plex_Mono',monospace] font-bold text-white bg-[#232A38] px-2.5 py-1 rounded-lg border border-[#4A5568]">
              {turnosSeleccionadosLista.length} de {turnos.length} turno(s) seleccionado(s)
            </span>
            <button
              type="button"
              onClick={() => setTurnosSeleccionadosKeys(new Set(turnos.map((t) => `${t.fecha}-${t.tipo}`)))}
              className="text-xs text-[#F6AD55] hover:underline bg-transparent border-none cursor-pointer font-semibold"
            >
              Seleccionar todos
            </button>
            {turnosSeleccionadosLista.length > 0 && (
              <button
                type="button"
                onClick={() => setTurnosSeleccionadosKeys(new Set())}
                className="text-xs text-[#CBD5E0] hover:text-white bg-transparent border-none cursor-pointer underline"
              >
                Limpiar
              </button>
            )}
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              disabled={turnosSeleccionadosLista.length === 0 || exportandoMultiExcel}
              onClick={handleExportarVariosExcel}
              className="bg-[#1F7A45] hover:bg-[#38A169] text-white py-2 px-4 rounded-xl text-xs font-bold uppercase font-['Oswald',sans-serif] tracking-wider cursor-pointer flex items-center gap-1.5 shadow-md disabled:opacity-40"
              title="Descargar un solo archivo Excel con una hoja por cada turno seleccionado"
            >
              <FileSpreadsheet size={14} />
              <span>{exportandoMultiExcel ? 'Generando...' : `Exportar Excel (${turnosSeleccionadosLista.length})`}</span>
            </button>

            {esAdmin && (
              <button
                type="button"
                disabled={turnosSeleccionadosLista.length === 0}
                onClick={() => setModalEliminarTurnosMasivo(turnosSeleccionadosLista)}
                className="bg-[#E53E3E] hover:bg-[#c53030] text-white py-2 px-4 rounded-xl text-xs font-bold uppercase font-['Oswald',sans-serif] tracking-wider cursor-pointer flex items-center gap-1.5 shadow-md disabled:opacity-40"
              >
                <Trash2 size={14} />
                <span>Eliminar Turnos ({turnosSeleccionadosLista.length})</span>
              </button>
            )}
          </div>
        </div>
      )}

      {/* Collapsible quick comparison (instant, zero extra Supabase requests) */}
      {!cargando && turnos.length > 0 && (
        <div className="bg-[#1A202C] border border-[#2D3748] rounded-2xl overflow-hidden shadow-sm">
          <button
            type="button"
            onClick={() => setMostrarComparativa((v) => !v)}
            className="w-full px-3.5 py-2.5 flex items-center justify-between gap-2 text-left hover:bg-[#232A38]/50 transition-colors cursor-pointer bg-transparent border-none"
          >
            <div className="flex items-center gap-2 min-w-0">
              <TrendingUp size={15} className="text-[#F2A93B] shrink-0" />
              <span className="text-xs sm:text-sm font-bold text-white font-['Oswald',sans-serif] tracking-wide uppercase">
                Comparativa rápida ({turnos.length} turnos cargados)
              </span>
              <span className="hidden sm:inline text-[11px] text-[#A0AEC0]">
                Sin consultas extra a la nube
              </span>
            </div>
            <span className="text-[#A0AEC0] shrink-0">
              {mostrarComparativa ? <ChevronUp size={16} /> : <ChevronDown size={16} />}
            </span>
          </button>

          {mostrarComparativa && (
            <div className="px-3.5 pb-3.5 pt-2 border-t border-[#2D3748] space-y-3">
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-2.5">
                <div className="bg-[#232A38] border border-[#F2A93B]/35 rounded-xl p-3 space-y-1">
                  <div className="flex items-center justify-between text-xs font-bold text-[#F6AD55]">
                    <span className="flex items-center gap-1.5">
                      <Sun size={13} /> Turno Día ({comparativaTurnos.dia.count})
                    </span>
                    <span className="font-['IBM_Plex_Mono',monospace] text-white">
                      {comparativaTurnos.dia.total.toLocaleString('es-PE')} u
                    </span>
                  </div>
                  <div className="flex items-center justify-between text-[11px] text-[#CBD5E0]">
                    <span>
                      Prom.:{' '}
                      <strong className="font-['IBM_Plex_Mono',monospace]">
                        {comparativaTurnos.dia.count > 0
                          ? Math.round(comparativaTurnos.dia.total / comparativaTurnos.dia.count).toLocaleString('es-PE')
                          : 0}{' '}
                        u/turno
                      </strong>
                    </span>
                    <span className="text-[#FC8181] font-['IBM_Plex_Mono',monospace]">
                      Merma:{' '}
                      {comparativaTurnos.dia.total > 0
                        ? ((comparativaTurnos.dia.merma / comparativaTurnos.dia.total) * 100).toFixed(2)
                        : '0.00'}
                      %
                    </span>
                  </div>
                </div>

                <div className="bg-[#232A38] border border-[#63B3ED]/35 rounded-xl p-3 space-y-1">
                  <div className="flex items-center justify-between text-xs font-bold text-[#63B3ED]">
                    <span className="flex items-center gap-1.5">
                      <Moon size={13} /> Turno Noche ({comparativaTurnos.noche.count})
                    </span>
                    <span className="font-['IBM_Plex_Mono',monospace] text-white">
                      {comparativaTurnos.noche.total.toLocaleString('es-PE')} u
                    </span>
                  </div>
                  <div className="flex items-center justify-between text-[11px] text-[#CBD5E0]">
                    <span>
                      Prom.:{' '}
                      <strong className="font-['IBM_Plex_Mono',monospace]">
                        {comparativaTurnos.noche.count > 0
                          ? Math.round(comparativaTurnos.noche.total / comparativaTurnos.noche.count).toLocaleString('es-PE')
                          : 0}{' '}
                        u/turno
                      </strong>
                    </span>
                    <span className="text-[#FC8181] font-['IBM_Plex_Mono',monospace]">
                      Merma:{' '}
                      {comparativaTurnos.noche.total > 0
                        ? ((comparativaTurnos.noche.merma / comparativaTurnos.noche.total) * 100).toFixed(2)
                        : '0.00'}
                      %
                    </span>
                  </div>
                </div>
              </div>

              {comparativaTurnos.recientes.length > 0 && (
                <div className="space-y-1.5">
                  <div className="text-[10.5px] font-semibold text-[#A0AEC0] uppercase tracking-wide">
                    Últimos {comparativaTurnos.recientes.length} turnos cargados (orden cronológico)
                  </div>
                  <div className="space-y-1 max-h-56 overflow-y-auto pr-1">
                    {comparativaTurnos.recientes.map((it) => {
                      const pct = Math.max(2, Math.round((it.total / comparativaTurnos.maxTotal) * 100));
                      const esNoche = it.tipo === 'noche';
                      return (
                        <div key={it.key} className="flex items-center gap-2 text-[11px]">
                          <span className="w-[74px] shrink-0 font-['IBM_Plex_Mono',monospace] text-[#CBD5E0]">
                            {fechaCorta(it.fecha).slice(0, 5)} {esNoche ? 'N' : 'D'}
                          </span>
                          <div className="flex-1 h-3 rounded bg-[#12161F] border border-[#2D3748] overflow-hidden">
                            <div
                              className={`h-full rounded ${esNoche ? 'bg-[#63B3ED]' : 'bg-[#F2A93B]'}`}
                              style={{ width: `${pct}%` }}
                            />
                          </div>
                          <span className="w-[72px] shrink-0 text-right font-['IBM_Plex_Mono',monospace] font-bold text-white tabular-nums">
                            {it.total.toLocaleString('es-PE')}
                          </span>
                          <span className="w-[46px] shrink-0 text-right font-['IBM_Plex_Mono',monospace] text-[#FC8181] text-[10px] tabular-nums">
                            {it.pctMerma.toFixed(1)}%
                          </span>
                        </div>
                      );
                    })}
                  </div>
                </div>
              )}
            </div>
          )}
        </div>
      )}

      {/* Shifts List: Responsive on mobile & desktop */}
      <div className="space-y-3">
        {cargando ? (
          <div className="border border-dashed border-[#4A5568] rounded-2xl p-8 text-center text-sm text-[#CBD5E0] bg-[#1A202C]">
            Consultando registros en la base de datos…
          </div>
        ) : turnos.length === 0 ? (
          <div className="border border-dashed border-[#4A5568] rounded-2xl p-8 text-center text-sm text-[#CBD5E0] bg-[#1A202C]">
            No se encontraron turnos guardados con los filtros seleccionados.
          </div>
        ) : (
          turnos.map((rec) => {
            const filas = rec.filas || [];
            const tot = filas.reduce((a, f) => a + (f.total || 0), 0);
            const duenio = Boolean(
              rec.created_by_email &&
              session?.email &&
              rec.created_by_email.toLowerCase() === session.email.toLowerCase()
            );
            const dentroDe24h = esMenorDe24Horas(rec.fecha, rec.updated_at);
            // Admin can always edit. Creators can only edit within the first 24 hours.
            const puedeEditar = esAdmin || (duenio && dentroDe24h);
            // ONLY Admin can delete shifts.
            const puedeBorrar = esAdmin;
            const autor = rec.created_by_email ? rec.created_by_email.split('@')[0] : 'desconocido';
            const itemKey = `${rec.fecha}-${rec.tipo}`;
            const estaExpandido = turnoExpandidoKey === itemKey;
            const estaSeleccionado = modoSeleccionTurnos && turnosSeleccionadosKeys.has(itemKey);

            return (
              <div
                key={itemKey}
                className={`border rounded-xl transition-all shadow-sm overflow-hidden ${
                  estaSeleccionado
                    ? 'bg-[#182B24] border-[#38A169] ring-1 ring-[#38A169]/40'
                    : estaExpandido
                    ? 'bg-[#182335] border-[#F2A93B]/70 shadow-[#F2A93B]/5 ring-1 ring-[#F2A93B]/20'
                    : 'bg-[#1A202C] border-[#2D3748] hover:border-[#4A5568]'
                }`}
              >
                {/* Header row: Clickable to expand/collapse (or toggle selection in bulk mode) */}
                <div
                  onClick={() => {
                    if (modoSeleccionTurnos) {
                      toggleTurnoSeleccionado(itemKey);
                    } else {
                      setTurnoExpandidoKey((prev) => (prev === itemKey ? null : itemKey));
                    }
                  }}
                  className="p-2.5 sm:p-3 flex items-center justify-between gap-2 cursor-pointer select-none hover:bg-[#232A38]/50 transition-colors"
                >
                  <div className="flex items-center gap-2 flex-wrap min-w-0">
                    {modoSeleccionTurnos && (
                      <input
                        type="checkbox"
                        checked={estaSeleccionado}
                        onChange={() => toggleTurnoSeleccionado(itemKey)}
                        onClick={(e) => e.stopPropagation()}
                        className="w-4 h-4 accent-[#38A169] cursor-pointer shrink-0"
                      />
                    )}
                    <span className="font-['IBM_Plex_Mono',monospace] font-bold text-white text-xs sm:text-sm">
                      {fechaCorta(rec.fecha)}
                    </span>
                    <span
                      className={`text-[11px] font-bold px-2 py-0.5 rounded-md flex items-center gap-1 ${
                        rec.tipo === 'noche'
                          ? 'bg-[#63B3ED]/20 text-[#63B3ED]'
                          : 'bg-[#F2A93B]/20 text-[#F6AD55]'
                      }`}
                    >
                      {rec.tipo === 'noche' ? <Moon size={11} /> : <Sun size={11} />}
                      <span>{rec.tipo === 'noche' ? 'Noche' : 'Día'}</span>
                    </span>
                    <span className="text-[11px] text-[#A0AEC0] truncate">
                      {filas.length} filas · {duenio ? <strong className="text-[#38A169]">por ti</strong> : `por ${autor}`}
                    </span>
                    {duenio && !dentroDe24h && !esAdmin && (
                      <span
                        className="text-[10px] text-[#CBD5E0] bg-[#232A38] border border-[#4A5568] px-1.5 py-0.5 rounded font-['IBM_Plex_Mono',monospace]"
                        title="Edición bloqueada tras 24 horas (solo Admin)"
                      >
                        Bloqueado (&gt;24h)
                      </span>
                    )}
                  </div>

                  <div className="flex items-center gap-1.5 sm:gap-2 shrink-0">
                    <span className="font-['IBM_Plex_Mono',monospace] font-bold text-xs sm:text-sm text-[#F2A93B] tabular-nums">
                      {tot.toLocaleString('es-PE')} u
                    </span>
                    <button
                      type="button"
                      onClick={(e) => {
                        e.stopPropagation();
                        abrirModalCopiarAProduccion(rec);
                      }}
                      className="py-1 px-2 text-[#63B3ED] bg-[#2B6CB0]/20 hover:bg-[#2B6CB0]/35 border border-[#63B3ED]/40 rounded-lg transition-colors cursor-pointer flex items-center gap-1 text-[11px] sm:text-xs font-semibold"
                      title="Copiar máquinas activas y todo lo registrado hacia Producción"
                    >
                      <Copy size={13} />
                      <span className="hidden sm:inline">A Producción</span>
                    </button>
                    <button
                      type="button"
                      onClick={(e) => {
                        e.stopPropagation();
                        handleDescargarPdfEficiencia(rec);
                      }}
                      className="py-1 px-2 text-[#10B981] bg-[#10B981]/15 hover:bg-[#10B981]/25 border border-[#10B981]/30 rounded-lg transition-colors cursor-pointer flex items-center gap-1 text-[11px] sm:text-xs font-semibold"
                      title="Descargar PDF con Gráfica de Eficiencia de Vasos"
                    >
                      <TrendingUp size={13} />
                      <span className="hidden sm:inline">Eficiencia</span>
                    </button>
                    {puedeBorrar && (
                      <button
                        type="button"
                        onClick={(e) => {
                          e.stopPropagation();
                          handleEliminarTurno(rec);
                        }}
                        className="p-1.5 text-[#E53E3E]/75 hover:text-[#E53E3E] hover:bg-[#E53E3E]/15 rounded-lg transition-colors cursor-pointer"
                        title="Eliminar del historial (Solo Admin)"
                      >
                        <Trash2 size={15} />
                      </button>
                    )}
                    <div className={`p-1 rounded text-[#A0AEC0] transition-colors ${estaExpandido ? 'text-[#F2A93B]' : ''}`}>
                      {estaExpandido ? <ChevronUp size={15} /> : <ChevronDown size={15} />}
                    </div>
                  </div>
                </div>

                {/* Expanded action buttons drawer */}
                {estaExpandido && (
                  <div className="px-2.5 sm:px-3 pb-2.5 pt-1.5 border-t border-[#2D3748] bg-[#141B26] flex items-center gap-2 flex-wrap">
                    <button
                      type="button"
                      onClick={() => abrirEditor(rec, puedeEditar)}
                      className="flex-1 sm:flex-initial bg-[#F2A93B] text-[#12161F] py-1.5 px-3 rounded-lg text-xs font-bold uppercase font-['Oswald',sans-serif] tracking-wider cursor-pointer hover:brightness-105 active:scale-95"
                    >
                      {puedeEditar ? 'Ver / Editar' : 'Ver Turno'}
                    </button>
                    <button
                      type="button"
                      onClick={() => abrirModalCopiarAProduccion(rec)}
                      className="flex-1 sm:flex-initial bg-[#2B6CB0] hover:bg-[#3182CE] text-white py-1.5 px-3 rounded-lg text-xs font-bold uppercase font-['Oswald',sans-serif] tracking-wider cursor-pointer active:scale-95 flex items-center justify-center gap-1.5 shadow-sm"
                      title="Traer todas las máquinas activas y lo registrado de este turno hacia Producción"
                    >
                      <ArrowRight size={14} />
                      <span>Copiar a Producción</span>
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        exportarTurnoExcel(
                          filas,
                          `PRODUCCION TURNO ${rec.tipo === 'noche' ? 'NOCHE' : 'DIA'} ${fechaCorta(rec.fecha)}`,
                          `turno_${rec.fecha}_${rec.tipo}`,
                          rec.fecha,
                          rec.tipo
                        );
                      }}
                      className="flex-1 sm:flex-initial bg-[#232A38] text-[#38A169] border border-[#38A169]/40 hover:bg-[#1F7A45]/30 py-1.5 px-2.5 rounded-lg text-xs font-semibold cursor-pointer active:scale-95"
                    >
                      Excel
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        try {
                          exportarMigracion(filas, rec.fecha, rec.tipo, maquinas, catalogo);
                          showToast('ok', 'Excel de migración exportado');
                        } catch (err: any) {
                          showToast('error', err.message || 'Error');
                        }
                      }}
                      className="flex-1 sm:flex-initial bg-[#232A38] text-[#F6AD55] border border-[#F2A93B]/40 hover:bg-[#3A2E1B] py-1.5 px-2.5 rounded-lg text-xs font-semibold cursor-pointer active:scale-95"
                    >
                      Migración
                    </button>
                    <button
                      type="button"
                      onClick={() => handleDescargarPdfEficiencia(rec)}
                      className="flex-1 sm:flex-initial bg-[#10B981]/15 text-[#10B981] border border-[#10B981]/40 hover:bg-[#10B981]/25 py-1.5 px-2.5 rounded-lg text-xs font-bold cursor-pointer active:scale-95 flex items-center justify-center gap-1.5"
                      title="Descargar PDF oficial con Gráfica de Eficiencia de Vasos"
                    >
                      <TrendingUp size={14} />
                      <span>Eficiencia (PDF)</span>
                    </button>
                    <button
                      type="button"
                      onClick={() => handleImprimirHistorial(rec)}
                      className="flex-1 sm:flex-initial bg-[#232A38] text-[#93C5FD] border border-[#93C5FD]/40 hover:bg-[#232A38]/60 py-1.5 px-2.5 rounded-lg text-xs font-semibold cursor-pointer active:scale-95"
                    >
                      Imprimir
                    </button>
                    {esAdmin && (
                      <button
                        type="button"
                        onClick={() => abrirVersionesTurno(rec, 'detalle')}
                        className="bg-[#232A38] text-[#C4B5FD] border border-[#C4B5FD]/40 hover:bg-[#232A38]/60 py-1.5 px-2.5 rounded-lg text-xs font-semibold cursor-pointer"
                      >
                        Versiones
                      </button>
                    )}
                    {puedeBorrar && (
                      <button
                        type="button"
                        onClick={() => handleEliminarTurno(rec)}
                        className="bg-[#232A38] text-[#E53E3E] border border-[#E53E3E]/40 hover:bg-[#E53E3E]/20 py-1.5 px-2.5 rounded-lg text-xs font-semibold cursor-pointer active:scale-95 flex items-center gap-1.5 ml-auto"
                        title="Eliminar del historial (Solo Admin)"
                      >
                        <Trash2 size={14} />
                        <span>Eliminar</span>
                      </button>
                    )}
                  </div>
                )}
              </div>
            );
          })
        )}
      </div>

      {/* Modal Confirmar Eliminación de Turno */}
      {turnoAEliminar && (
        <div className="fixed inset-0 z-50 bg-black/75 flex items-center justify-center p-3 sm:p-4 backdrop-blur-xs">
          <div className="bg-[#1A202C] border border-[#E53E3E]/50 rounded-2xl p-5 sm:p-6 max-w-md w-full shadow-2xl">
            <div className="flex items-center gap-3 text-[#E53E3E] mb-3">
              <div className="w-10 h-10 rounded-xl bg-[#E53E3E]/20 flex items-center justify-center shrink-0 border border-[#E53E3E]/30">
                <Trash2 size={20} />
              </div>
              <div>
                <h3 className="text-white font-['Oswald',sans-serif] text-base sm:text-lg font-bold tracking-wide uppercase m-0">
                  ¿Eliminar turno del historial?
                </h3>
                <p className="text-xs text-[#CBD5E0] m-0">
                  Esta acción eliminará el registro de Supabase permanentemente.
                </p>
              </div>
            </div>

            <div className="bg-[#12161F] border border-[#2D3748] rounded-xl p-3.5 my-4 space-y-2 text-xs">
              <div className="flex justify-between">
                <span className="text-[#A0AEC0]">Fecha:</span>
                <span className="font-['IBM_Plex_Mono',monospace] font-bold text-white">
                  {fechaCorta(turnoAEliminar.fecha)}
                </span>
              </div>
              <div className="flex justify-between">
                <span className="text-[#A0AEC0]">Turno:</span>
                <span className="font-bold text-[#F6AD55]">
                  {turnoAEliminar.tipo === 'noche' ? 'Noche' : 'Día'}
                </span>
              </div>
              <div className="flex justify-between">
                <span className="text-[#A0AEC0]">Total piezas:</span>
                <span className="font-['IBM_Plex_Mono',monospace] font-bold text-[#F2A93B]">
                  {totalFilas(turnoAEliminar.filas).toLocaleString('es-PE')} u
                </span>
              </div>
              <div className="flex justify-between">
                <span className="text-[#A0AEC0]">Máquinas / filas:</span>
                <span className="text-white">
                  {turnoAEliminar.filas?.length || 0} filas
                </span>
              </div>
              {turnoAEliminar.created_by_email && (
                <div className="flex justify-between">
                  <span className="text-[#A0AEC0]">Creado por:</span>
                  <span className="text-white truncate max-w-[200px]">
                    {turnoAEliminar.created_by_email}
                  </span>
                </div>
              )}
            </div>

            <div className="flex items-center gap-3 pt-1">
              <button
                type="button"
                disabled={eliminandoTurno}
                onClick={() => setTurnoAEliminar(null)}
                className="flex-1 bg-[#232A38] text-[#CBD5E0] hover:text-white py-2.5 px-4 rounded-xl text-xs sm:text-sm font-semibold border border-[#4A5568] cursor-pointer min-h-[42px]"
              >
                Cancelar
              </button>
              <button
                type="button"
                disabled={eliminandoTurno}
                onClick={ejecutarEliminarTurno}
                className="flex-1 bg-[#E53E3E] hover:bg-[#c53030] text-white py-2.5 px-4 rounded-xl text-xs sm:text-sm font-bold uppercase font-['Oswald',sans-serif] tracking-wider cursor-pointer shadow-md min-h-[42px] flex items-center justify-center gap-2 disabled:opacity-50"
              >
                {eliminandoTurno ? (
                  <span>Eliminando...</span>
                ) : (
                  <>
                    <Trash2 size={16} />
                    <span>Sí, Eliminar</span>
                  </>
                )}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Modal Confirmar Eliminación Masiva de Turnos (Admin) */}
      {modalEliminarTurnosMasivo && esAdmin && (
        <div className="fixed inset-0 z-50 bg-black/75 flex items-center justify-center p-3 sm:p-4 backdrop-blur-xs">
          <div className="bg-[#1A202C] border border-[#E53E3E]/60 rounded-2xl p-5 sm:p-6 max-w-md w-full shadow-2xl space-y-4">
            <div className="flex items-center gap-3 text-[#E53E3E]">
              <div className="w-10 h-10 rounded-xl bg-[#E53E3E]/20 flex items-center justify-center shrink-0 border border-[#E53E3E]/30">
                <Trash2 size={20} />
              </div>
              <div>
                <h3 className="text-white font-['Oswald',sans-serif] text-base sm:text-lg font-bold tracking-wide uppercase m-0">
                  ¿Eliminar {modalEliminarTurnosMasivo.length} turno(s)?
                </h3>
                <p className="text-xs text-[#CBD5E0] m-0">
                  Se eliminarán los turnos seleccionados de Supabase permanentemente.
                </p>
              </div>
            </div>

            <div className="bg-[#12161F] border border-[#2D3748] rounded-xl p-3 max-h-48 overflow-y-auto space-y-1.5 text-xs">
              {modalEliminarTurnosMasivo.map((t) => (
                <div
                  key={`${t.fecha}-${t.tipo}`}
                  className="flex items-center justify-between py-1 border-b border-[#2D3748]/60 last:border-b-0"
                >
                  <span className="font-['IBM_Plex_Mono',monospace] text-white font-semibold">
                    {fechaCorta(t.fecha)} · {t.tipo === 'noche' ? 'Noche' : 'Día'}
                  </span>
                  <span className="font-['IBM_Plex_Mono',monospace] text-[#F2A93B]">
                    {totalFilas(t.filas).toLocaleString('es-PE')} u ({t.filas?.length || 0} filas)
                  </span>
                </div>
              ))}
            </div>

            <div className="flex items-center gap-3 pt-1">
              <button
                type="button"
                disabled={eliminandoTurnosMasivo}
                onClick={() => setModalEliminarTurnosMasivo(null)}
                className="flex-1 bg-[#232A38] text-[#CBD5E0] hover:text-white py-2.5 px-4 rounded-xl text-xs sm:text-sm font-semibold border border-[#4A5568] cursor-pointer min-h-[42px]"
              >
                Cancelar
              </button>
              <button
                type="button"
                disabled={eliminandoTurnosMasivo}
                onClick={ejecutarEliminarTurnosMasivo}
                className="flex-1 bg-[#E53E3E] hover:bg-[#c53030] text-white py-2.5 px-4 rounded-xl text-xs sm:text-sm font-bold uppercase font-['Oswald',sans-serif] tracking-wider cursor-pointer shadow-md min-h-[42px] flex items-center justify-center gap-2 disabled:opacity-50"
              >
                {eliminandoTurnosMasivo ? (
                  <span>Eliminando...</span>
                ) : (
                  <>
                    <Trash2 size={16} />
                    <span>Sí, Eliminar ({modalEliminarTurnosMasivo.length})</span>
                  </>
                )}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Modal Confirmar Eliminación de Versiones */}
      {confirmVersionModal && (
        <div className="fixed inset-0 z-50 bg-black/75 flex items-center justify-center p-3 sm:p-4 backdrop-blur-xs">
          <div className="bg-[#1A202C] border border-[#E53E3E]/50 rounded-2xl p-5 sm:p-6 max-w-md w-full shadow-2xl">
            <div className="flex items-center gap-3 text-[#E53E3E] mb-3">
              <div className="w-10 h-10 rounded-xl bg-[#E53E3E]/20 flex items-center justify-center shrink-0 border border-[#E53E3E]/30">
                <Trash2 size={20} />
              </div>
              <div>
                <h3 className="text-white font-['Oswald',sans-serif] text-base sm:text-lg font-bold tracking-wide uppercase m-0">
                  {confirmVersionModal.titulo}
                </h3>
              </div>
            </div>

            <p className="text-xs sm:text-sm text-[#CBD5E0] leading-relaxed my-3">
              {confirmVersionModal.mensaje}
            </p>
            {confirmVersionModal.detalle && (
              <p className="text-xs text-[#A0AEC0] bg-[#12161F] p-2.5 rounded-lg border border-[#2D3748]">
                {confirmVersionModal.detalle}
              </p>
            )}

            <div className="flex items-center gap-3 pt-3">
              <button
                type="button"
                disabled={procesandoConfirmModal}
                onClick={() => setConfirmVersionModal(null)}
                className="flex-1 bg-[#232A38] text-[#CBD5E0] hover:text-white py-2.5 px-4 rounded-xl text-xs sm:text-sm font-semibold border border-[#4A5568] cursor-pointer min-h-[42px]"
              >
                Cancelar
              </button>
              <button
                type="button"
                disabled={procesandoConfirmModal}
                onClick={async () => {
                  setProcesandoConfirmModal(true);
                  try {
                    await confirmVersionModal.onConfirm();
                    setConfirmVersionModal(null);
                  } catch (err: any) {
                    showToast('error', err.message || 'Error');
                  } finally {
                    setProcesandoConfirmModal(false);
                  }
                }}
                className="flex-1 bg-[#E53E3E] hover:bg-[#c53030] text-white py-2.5 px-4 rounded-xl text-xs sm:text-sm font-bold uppercase font-['Oswald',sans-serif] tracking-wider cursor-pointer shadow-md min-h-[42px] flex items-center justify-center gap-2 disabled:opacity-50"
              >
                {procesandoConfirmModal ? <span>Procesando...</span> : <span>Confirmar</span>}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Modal Limpiar Versiones Antiguas */}
      {modalLimpiarDias && (
        <div className="fixed inset-0 z-50 bg-black/75 flex items-center justify-center p-3 sm:p-4 backdrop-blur-xs">
          <div className="bg-[#1A202C] border border-[#2D3748] rounded-2xl p-5 sm:p-6 max-w-md w-full shadow-2xl">
            <h3 className="text-white font-['Oswald',sans-serif] text-base sm:text-lg font-bold tracking-wide uppercase mb-2">
              Limpiar Versiones Archivadas Antiguas
            </h3>
            <p className="text-xs text-[#CBD5E0] mb-4">
              Selecciona el umbral para borrar versiones de respaldo anteriores a esa antigüedad:
            </p>

            <div className="grid grid-cols-4 gap-2 mb-4">
              {[15, 30, 60, 90].map((d) => (
                <button
                  key={d}
                  type="button"
                  onClick={() => setDiasLimpiezaSeleccionados(d)}
                  className={`py-2 px-2 rounded-xl text-xs font-bold font-['IBM_Plex_Mono',monospace] border cursor-pointer transition-colors ${
                    diasLimpiezaSeleccionados === d
                      ? 'bg-[#F2A93B] text-[#12161F] border-[#F2A93B]'
                      : 'bg-[#232A38] text-[#CBD5E0] border-[#4A5568] hover:text-white'
                  }`}
                >
                  &gt; {d} días
                </button>
              ))}
            </div>

            <div className="flex items-center gap-3 pt-2">
              <button
                type="button"
                disabled={procesandoConfirmModal}
                onClick={() => setModalLimpiarDias(false)}
                className="flex-1 bg-[#232A38] text-[#CBD5E0] hover:text-white py-2.5 px-4 rounded-xl text-xs sm:text-sm font-semibold border border-[#4A5568] cursor-pointer min-h-[42px]"
              >
                Cancelar
              </button>
              <button
                type="button"
                disabled={procesandoConfirmModal}
                onClick={() => ejecutarBorrarVersionesAntiguas(diasLimpiezaSeleccionados)}
                className="flex-1 bg-[#E53E3E] hover:bg-[#c53030] text-white py-2.5 px-4 rounded-xl text-xs sm:text-sm font-bold uppercase font-['Oswald',sans-serif] tracking-wider cursor-pointer shadow-md min-h-[42px] flex items-center justify-center gap-2 disabled:opacity-50"
              >
                {procesandoConfirmModal ? <span>Limpiando...</span> : <span>Limpiar Antiguas</span>}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Modal Copiar Versión a Fecha/Turno */}
      {modalCopiar && (
        <div className="fixed inset-0 z-50 bg-black/75 flex items-center justify-center p-3 sm:p-4 backdrop-blur-xs">
          <div className="bg-[#1A202C] border border-[#2D3748] rounded-2xl p-5 sm:p-6 max-w-md w-full shadow-2xl space-y-4">
            <h3 className="text-white font-['Oswald',sans-serif] text-base sm:text-lg font-bold tracking-wide uppercase m-0">
              Copiar Versión a Turno
            </h3>
            <p className="text-xs text-[#CBD5E0] m-0">
              Indica la fecha y el turno de destino donde deseas copiar estas {modalCopiar.filas.length} filas ({totalFilas(modalCopiar.filas).toLocaleString('es-PE')} u):
            </p>

            <div className="space-y-3">
              <div>
                <label className="block text-xs font-semibold text-[#CBD5E0] mb-1 uppercase tracking-wide">
                  Fecha Destino
                </label>
                <input
                  type="date"
                  value={modalCopiar.fechaDestino}
                  onChange={(e) => setModalCopiar({ ...modalCopiar, fechaDestino: e.target.value })}
                  className="w-full py-2.5 px-3 rounded-xl border border-[#4A5568] text-sm font-['IBM_Plex_Mono',monospace] bg-[#232A38] text-white outline-none min-h-[44px]"
                />
              </div>

              <div>
                <label className="block text-xs font-semibold text-[#CBD5E0] mb-1 uppercase tracking-wide">
                  Turno Destino
                </label>
                <select
                  value={modalCopiar.tipoDestino}
                  onChange={(e) => setModalCopiar({ ...modalCopiar, tipoDestino: e.target.value })}
                  className="w-full py-2.5 px-3 rounded-xl border border-[#4A5568] text-sm bg-[#232A38] text-white outline-none min-h-[44px]"
                >
                  <option value="dia">Turno Día</option>
                  <option value="noche">Turno Noche</option>
                </select>
              </div>
            </div>

            <div className="flex items-center gap-3 pt-2">
              <button
                type="button"
                onClick={() => setModalCopiar(null)}
                className="flex-1 bg-[#232A38] text-[#CBD5E0] hover:text-white py-2.5 px-4 rounded-xl text-xs sm:text-sm font-semibold border border-[#4A5568] cursor-pointer min-h-[42px]"
              >
                Cancelar
              </button>
              <button
                type="button"
                onClick={ejecutarCopiaConfirmada}
                className="flex-1 bg-[#F2A93B] text-[#12161F] py-2.5 px-4 rounded-xl text-xs sm:text-sm font-bold uppercase font-['Oswald',sans-serif] tracking-wider cursor-pointer shadow-md min-h-[42px]"
              >
                Continuar
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Modal Copiar Turno del Historial a Producción */}
      {modalCopiarAProduccion && (
        <div className="fixed inset-0 z-50 bg-black/75 flex items-center justify-center p-3 sm:p-4 backdrop-blur-xs">
          <div className="bg-[#1A202C] border border-[#63B3ED]/50 rounded-2xl p-5 sm:p-6 max-w-md w-full shadow-2xl space-y-4">
            <div className="flex items-center justify-between border-b border-[#2D3748] pb-3">
              <div className="flex items-center gap-2.5">
                <div className="w-9 h-9 rounded-xl bg-[#2B6CB0]/25 text-[#63B3ED] border border-[#63B3ED]/40 flex items-center justify-center shrink-0">
                  <Copy size={18} />
                </div>
                <div>
                  <h3 className="text-white font-['Oswald',sans-serif] text-base sm:text-lg font-bold tracking-wide uppercase m-0 leading-tight">
                    Copiar Turno a Producción
                  </h3>
                  <span className="text-xs font-['IBM_Plex_Mono',monospace] text-[#F6AD55] font-bold">
                    {modalCopiarAProduccion.etiqueta}
                  </span>
                </div>
              </div>
              <button
                type="button"
                onClick={() => setModalCopiarAProduccion(null)}
                className="text-[#A0AEC0] hover:text-white p-1 rounded-lg cursor-pointer"
              >
                <X size={18} />
              </button>
            </div>

            <div className="bg-[#12161F] border border-[#2D3748] rounded-xl p-3 space-y-2 text-xs">
              <div className="flex justify-between">
                <span className="text-[#A0AEC0]">Máquinas activas a traer:</span>
                <span className="font-['IBM_Plex_Mono',monospace] font-bold text-white">
                  {modalCopiarAProduccion.resumen.maquinasCount}
                </span>
              </div>
              <div className="flex justify-between">
                <span className="text-[#A0AEC0]">Registros / avances:</span>
                <span className="font-['IBM_Plex_Mono',monospace] font-bold text-[#63B3ED]">
                  {modalCopiarAProduccion.resumen.registrosCount}
                </span>
              </div>
              <div className="flex justify-between">
                <span className="text-[#A0AEC0]">Total producido:</span>
                <span className="font-['IBM_Plex_Mono',monospace] font-bold text-[#F2A93B]">
                  {modalCopiarAProduccion.resumen.totalUnidades.toLocaleString('es-PE')} u
                  {modalCopiarAProduccion.resumen.totalMerma > 0
                    ? ` (merma ${modalCopiarAProduccion.resumen.totalMerma.toLocaleString('es-PE')})`
                    : ''}
                </span>
              </div>
              {modalCopiarAProduccion.resumen.maquinasNomes.length > 0 && (
                <div className="pt-1.5 border-t border-[#2D3748] text-[11px] text-[#CBD5E0] leading-snug">
                  <span className="text-[#A0AEC0] block mb-0.5">Máquinas:</span>
                  <span className="line-clamp-3">
                    {modalCopiarAProduccion.resumen.maquinasNomes.join(', ')}
                  </span>
                </div>
              )}
            </div>

            <div className="space-y-2.5 text-xs text-[#CBD5E0]">
              <label className="flex items-start gap-2.5 cursor-pointer bg-[#232A38]/70 p-2.5 rounded-xl border border-[#2D3748] hover:border-[#4A5568]">
                <input
                  type="checkbox"
                  checked={modalCopiarAProduccion.incluirAvances}
                  onChange={(e) =>
                    setModalCopiarAProduccion({
                      ...modalCopiarAProduccion,
                      incluirAvances: e.target.checked,
                    })
                  }
                  className="mt-0.5 w-4 h-4 accent-[#F2A93B] cursor-pointer shrink-0"
                />
                <span>
                  <strong className="text-white block">Incluir todo lo registrado (avances, cantidades y merma)</strong>
                  <span className="text-[11px] text-[#A0AEC0]">
                    Si lo desmarcas, solo copia máquinas, OPs, personal, paradas y observaciones con avances en 0.
                  </span>
                </span>
              </label>

              <label className="flex items-start gap-2.5 cursor-pointer bg-[#232A38]/70 p-2.5 rounded-xl border border-[#2D3748] hover:border-[#4A5568]">
                <input
                  type="checkbox"
                  checked={modalCopiarAProduccion.soloActivarDelTurno}
                  onChange={(e) =>
                    setModalCopiarAProduccion({
                      ...modalCopiarAProduccion,
                      soloActivarDelTurno: e.target.checked,
                    })
                  }
                  className="mt-0.5 w-4 h-4 accent-[#F2A93B] cursor-pointer shrink-0"
                />
                <span>
                  <strong className="text-white block">Activar solo las máquinas de este turno</strong>
                  <span className="text-[11px] text-[#A0AEC0]">
                    Las demás máquinas se desactivan en Producción para reflejar exactamente este turno.
                  </span>
                </span>
              </label>

              {modalCopiarAProduccion.fuente.fecha && (
                <label className="flex items-start gap-2.5 cursor-pointer bg-[#232A38]/70 p-2.5 rounded-xl border border-[#2D3748] hover:border-[#4A5568]">
                  <input
                    type="checkbox"
                    checked={modalCopiarAProduccion.copiarFechaYTurno}
                    onChange={(e) =>
                      setModalCopiarAProduccion({
                        ...modalCopiarAProduccion,
                        copiarFechaYTurno: e.target.checked,
                      })
                    }
                    className="mt-0.5 w-4 h-4 accent-[#F2A93B] cursor-pointer shrink-0"
                  />
                  <span>
                    <strong className="text-white block">
                      Usar también fecha y turno original ({fechaCorta(modalCopiarAProduccion.fuente.fecha)} ·{' '}
                      {modalCopiarAProduccion.fuente.tipo === 'noche' ? 'Noche' : 'Día'})
                    </strong>
                    <span className="text-[11px] text-[#A0AEC0]">
                      Déjalo sin marcar si estás pegando este turno sobre la fecha/turno actual.
                    </span>
                  </span>
                </label>
              )}
            </div>

            {turnoActivo.some((t) => (t.registros || []).length > 0 || Boolean(t.op)) && (
              <p className="text-[11px] text-[#F6AD55] bg-[#3A2E1B]/70 border border-[#F2A93B]/40 rounded-lg p-2.5 m-0">
                Aviso: Esta acción reemplazará las tarjetas y avances que tienes actualmente en Producción.
              </p>
            )}

            <div className="flex items-center gap-3 pt-1">
              <button
                type="button"
                onClick={() => setModalCopiarAProduccion(null)}
                className="flex-1 bg-[#232A38] text-[#CBD5E0] hover:text-white py-2.5 px-4 rounded-xl text-xs sm:text-sm font-semibold border border-[#4A5568] cursor-pointer min-h-[42px]"
              >
                Cancelar
              </button>
              <button
                type="button"
                onClick={ejecutarCopiarAProduccion}
                className="flex-1 bg-[#F2A93B] text-[#12161F] py-2.5 px-4 rounded-xl text-xs sm:text-sm font-bold uppercase font-['Oswald',sans-serif] tracking-wider cursor-pointer hover:brightness-105 shadow-md min-h-[42px] flex items-center justify-center gap-1.5"
              >
                <ArrowRight size={15} />
                <span>Copiar y Abrir</span>
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Modal Crear Usuario / Operario (Exclusivo para Admin) */}
      {modalCrearUsuario && esAdmin && (
        <div className="fixed inset-0 z-50 bg-black/75 flex items-center justify-center p-3 sm:p-4 backdrop-blur-xs">
          <div className="bg-[#1A202C] border border-[#2D3748] rounded-2xl p-5 sm:p-6 max-w-md w-full shadow-2xl space-y-4 animate-in fade-in zoom-in-95 duration-150">
            <div className="flex items-center justify-between border-b border-[#2D3748] pb-3">
              <div className="flex items-center gap-2.5">
                <div className="w-8 h-8 rounded-lg bg-[#38A169]/20 text-[#38A169] flex items-center justify-center">
                  <UserPlus size={18} />
                </div>
                <div>
                  <h3 className="text-white font-['Oswald',sans-serif] text-base sm:text-lg font-bold tracking-wide uppercase m-0 leading-tight">
                    Crear Cuenta de Operario
                  </h3>
                  <span className="text-[10px] text-[#F6AD55] font-['IBM_Plex_Mono',monospace] font-bold">
                    Acceso exclusivo de Administrador
                  </span>
                </div>
              </div>
              <button
                type="button"
                onClick={() => setModalCrearUsuario(false)}
                className="text-[#A0AEC0] hover:text-white p-1 rounded-lg cursor-pointer"
              >
                <X size={18} />
              </button>
            </div>

            <p className="text-xs text-[#CBD5E0] m-0 leading-relaxed">
              Registra las credenciales para un nuevo supervisor u operario. La cuenta quedará habilitada inmediatamente para registrar turnos.
            </p>

            <form onSubmit={handleAdminCrearUsuario} className="space-y-3.5">
              <div>
                <label className="block text-xs font-semibold text-[#CBD5E0] mb-1.5 uppercase tracking-wide">
                  Nombre de Usuario o Correo
                </label>
                <input
                  type="text"
                  value={nuevoUsuarioNombre}
                  onChange={(e) => setNuevoUsuarioNombre(e.target.value)}
                  placeholder="ej: supervisor2 o juan@planta.com"
                  className="w-full py-2.5 px-3.5 rounded-xl border border-[#4A5568] text-sm bg-[#232A38] text-white outline-none focus:border-[#F2A93B] min-h-[44px]"
                  autoFocus
                />
                <p className="text-[10px] text-[#A0AEC0] mt-1 m-0">
                  Si no contiene &apos;@&apos;, se generará automáticamente con el dominio de la planta.
                </p>
              </div>

              <div>
                <label className="block text-xs font-semibold text-[#CBD5E0] mb-1.5 uppercase tracking-wide">
                  Contraseña Inicial
                </label>
                <input
                  type="password"
                  value={nuevoUsuarioPass}
                  onChange={(e) => setNuevoUsuarioPass(e.target.value)}
                  placeholder="Mínimo 6 caracteres"
                  className="w-full py-2.5 px-3.5 rounded-xl border border-[#4A5568] text-sm bg-[#232A38] text-white outline-none focus:border-[#F2A93B] min-h-[44px]"
                />
              </div>

              <div>
                <label className="block text-xs font-semibold text-[#CBD5E0] mb-1.5 uppercase tracking-wide">
                  Confirmar Contraseña
                </label>
                <input
                  type="password"
                  value={nuevoUsuarioPassConf}
                  onChange={(e) => setNuevoUsuarioPassConf(e.target.value)}
                  placeholder="Repite la contraseña"
                  className="w-full py-2.5 px-3.5 rounded-xl border border-[#4A5568] text-sm bg-[#232A38] text-white outline-none focus:border-[#F2A93B] min-h-[44px]"
                />
              </div>

              {errorCrearUsuario && (
                <p className="text-[#E53E3E] text-xs bg-[#E53E3E]/10 p-2.5 rounded-lg border border-[#E53E3E]/30 leading-snug m-0">
                  {errorCrearUsuario}
                </p>
              )}

              <div className="flex items-center gap-3 pt-2">
                <button
                  type="button"
                  disabled={creandoUsuario}
                  onClick={() => setModalCrearUsuario(false)}
                  className="flex-1 bg-[#232A38] text-[#CBD5E0] hover:text-white py-2.5 px-4 rounded-xl text-xs sm:text-sm font-semibold border border-[#4A5568] cursor-pointer min-h-[42px]"
                >
                  Cancelar
                </button>
                <button
                  type="submit"
                  disabled={creandoUsuario}
                  className="flex-1 bg-[#38A169] hover:bg-[#2f855a] text-white py-2.5 px-4 rounded-xl text-xs sm:text-sm font-bold uppercase font-['Oswald',sans-serif] tracking-wider cursor-pointer shadow-md min-h-[42px] flex items-center justify-center gap-2 disabled:opacity-50"
                >
                  {creandoUsuario ? <span>Creando...</span> : <span>Crear Cuenta</span>}
                </button>
              </div>
            </form>
          </div>
        </div>
      )}
      {/* Modal Exportar Excel por Rango de Fechas */}
      {modalExportarRango && (
        <div className="fixed inset-0 z-50 bg-black/75 flex items-center justify-center p-3 sm:p-4 backdrop-blur-xs">
          <div className="bg-[#1A202C] border border-[#2D3748] rounded-2xl p-4 sm:p-5 max-w-md w-full shadow-2xl space-y-3.5 animate-in fade-in zoom-in-95 duration-150">
            <div className="flex items-center justify-between border-b border-[#2D3748] pb-2.5">
              <div className="flex items-center gap-2">
                <Calendar size={18} className="text-[#38A169]" />
                <h3 className="text-white font-['Oswald',sans-serif] text-base font-bold tracking-wide uppercase m-0">
                  Exportar Excel por Rango
                </h3>
              </div>
              <button
                type="button"
                onClick={() => setModalExportarRango(false)}
                className="text-[#A0AEC0] hover:text-white p-1 rounded-lg cursor-pointer"
                aria-label="Cerrar"
              >
                <X size={18} />
              </button>
            </div>

            <p className="text-xs text-[#CBD5E0] m-0">
              Genera un solo archivo Excel con la hoja <strong className="text-[#F6AD55]">RESUMEN</strong> al inicio y una hoja por cada turno (<strong className="text-white">TURNO DIA / NOCHE DD-MM-AAAA</strong>).
            </p>

            {/* Quick presets */}
            <div className="flex flex-wrap gap-1.5">
              <button
                type="button"
                onClick={() => {
                  const h = hoyIsoStr();
                  setRangoDesde(h);
                  setRangoHasta(h);
                }}
                className="py-1 px-2.5 rounded-lg bg-[#232A38] border border-[#4A5568] text-[11px] font-semibold text-[#CBD5E0] hover:text-white cursor-pointer"
              >
                Hoy
              </button>
              <button
                type="button"
                onClick={() => {
                  setRangoDesde(restarDiasIso(2));
                  setRangoHasta(hoyIsoStr());
                }}
                className="py-1 px-2.5 rounded-lg bg-[#232A38] border border-[#4A5568] text-[11px] font-semibold text-[#CBD5E0] hover:text-white cursor-pointer"
              >
                Últ. 3 días
              </button>
              <button
                type="button"
                onClick={() => {
                  setRangoDesde(restarDiasIso(6));
                  setRangoHasta(hoyIsoStr());
                }}
                className="py-1 px-2.5 rounded-lg bg-[#232A38] border border-[#4A5568] text-[11px] font-semibold text-[#CBD5E0] hover:text-white cursor-pointer"
              >
                Últ. 7 días
              </button>
              <button
                type="button"
                onClick={() => {
                  const d = new Date();
                  const inicioMes = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-01`;
                  setRangoDesde(inicioMes);
                  setRangoHasta(hoyIsoStr());
                }}
                className="py-1 px-2.5 rounded-lg bg-[#232A38] border border-[#4A5568] text-[11px] font-semibold text-[#CBD5E0] hover:text-white cursor-pointer"
              >
                Este mes
              </button>
              {turnos.length > 0 && (
                <button
                  type="button"
                  onClick={() => {
                    const fechas = turnos.map((t) => t.fecha).filter(Boolean).sort();
                    setRangoDesde(fechas[0] || '');
                    setRangoHasta(fechas[fechas.length - 1] || '');
                  }}
                  className="py-1 px-2.5 rounded-lg bg-[#232A38] border border-[#F2A93B]/40 text-[11px] font-semibold text-[#F6AD55] hover:bg-[#3A2E1B] cursor-pointer"
                >
                  Todos cargados ({turnos.length})
                </button>
              )}
            </div>

            <div className="grid grid-cols-2 gap-2.5">
              <div>
                <label className="block text-[11px] font-semibold text-[#CBD5E0] mb-1 uppercase">Desde</label>
                <input
                  type="date"
                  value={rangoDesde}
                  onChange={(e) => setRangoDesde(e.target.value)}
                  className="w-full py-2 px-2.5 rounded-xl border border-[#4A5568] text-xs font-['IBM_Plex_Mono',monospace] bg-[#232A38] text-white outline-none focus:border-[#F2A93B] min-h-[40px]"
                />
              </div>
              <div>
                <label className="block text-[11px] font-semibold text-[#CBD5E0] mb-1 uppercase">Hasta</label>
                <input
                  type="date"
                  value={rangoHasta}
                  onChange={(e) => setRangoHasta(e.target.value)}
                  className="w-full py-2 px-2.5 rounded-xl border border-[#4A5568] text-xs font-['IBM_Plex_Mono',monospace] bg-[#232A38] text-white outline-none focus:border-[#F2A93B] min-h-[40px]"
                />
              </div>
            </div>

            <div>
              <label className="block text-[11px] font-semibold text-[#CBD5E0] mb-1 uppercase">Turno</label>
              <select
                value={rangoTipo}
                onChange={(e) => setRangoTipo(e.target.value as '' | 'dia' | 'noche')}
                className="w-full py-2 px-2.5 rounded-xl border border-[#4A5568] text-xs bg-[#232A38] text-white outline-none focus:border-[#F2A93B] min-h-[40px]"
              >
                <option value="">Todos los turnos (Día y Noche)</option>
                <option value="dia">Solo Turno Día</option>
                <option value="noche">Solo Turno Noche</option>
              </select>
            </div>

            <label className="flex items-start gap-2 p-2.5 rounded-xl bg-[#232A38] border border-[#2D3748] text-xs text-[#CBD5E0] cursor-pointer">
              <input
                type="checkbox"
                checked={rangoConsultarNube}
                onChange={(e) => setRangoConsultarNube(e.target.checked)}
                className="mt-0.5 accent-[#38A169]"
              />
              <span>
                Consultar también en Supabase al descargar (útil si el rango incluye fechas fuera de los turnos cargados en pantalla).
              </span>
            </label>

            <div className="p-2.5 rounded-xl bg-[#12161F] border border-[#2D3748] flex items-center justify-between text-xs">
              <span className="text-[#A0AEC0]">Coinciden en pantalla:</span>
              <span className="font-['IBM_Plex_Mono',monospace] font-bold text-[#F2A93B]">
                {turnosEnRangoCargados.length} turno(s) · {totalUnidadesRangoCargados.toLocaleString('es-PE')} u
              </span>
            </div>

            <div className="flex items-center gap-2 pt-1">
              <button
                type="button"
                disabled={exportandoRango}
                onClick={() => setModalExportarRango(false)}
                className="py-2.5 px-4 rounded-xl bg-[#232A38] border border-[#4A5568] text-[#CBD5E0] hover:text-white text-xs font-semibold cursor-pointer min-h-[42px]"
              >
                Cancelar
              </button>
              <button
                type="button"
                disabled={exportandoRango || (!rangoConsultarNube && turnosEnRangoCargados.length === 0)}
                onClick={handleDescargarExcelPorRango}
                className="flex-1 bg-[#1F7A45] hover:bg-[#38A169] text-white py-2.5 px-4 rounded-xl text-xs font-bold uppercase font-['Oswald',sans-serif] tracking-wider cursor-pointer flex items-center justify-center gap-1.5 min-h-[42px] disabled:opacity-45"
              >
                <FileSpreadsheet size={15} />
                <span>
                  {exportandoRango
                    ? 'Generando...'
                    : rangoConsultarNube
                    ? 'Consultar y Descargar'
                    : `Descargar Excel (${turnosEnRangoCargados.length})`}
                </span>
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
