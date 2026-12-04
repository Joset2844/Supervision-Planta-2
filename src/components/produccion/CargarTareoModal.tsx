import React, { useState, useRef, useMemo } from 'react';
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
} from 'lucide-react';
import { useApp } from '../../context/AppContext';
import { STORAGE_KEYS } from '../../services/storage';
import { copiarAlPortapapeles } from '../../services/reports';
import {
  AplicarTareoOpciones,
  TAREO_CONFIG_DEFAULT,
  TareoFuenteConfig,
  TareoPayloadNormalizado,
  aplicarDatosTareoATurno,
  consultarMonitorTareoPorConfig,
  normalizarPayloadTareo,
  parsearWorkbookTareo,
} from '../../services/tareoImport';

interface CargarTareoModalProps {
  onClose: () => void;
}

const CONTRATO_JSON_EJEMPLO = `{
  "fecha": "2026-12-04",
  "turno": "dia",
  "maquinas": [
    { "nombre": "T-01", "codigo": "MAQ01", "area": "vasos_envases", "tipoProducto": "pt", "activa": true }
  ],
  "ordenes": [
    { "maquina": "T-01", "op": "260123", "modelo": "ROJO", "personal": "JUAN PEREZ", "objetivo": 20000 }
  ],
  "producciones": [
    { "maquina": "T-01", "op": "260123", "modelo": "ROJO", "cantidad": 5000, "merma": 120, "observacion": "Avance tareo" }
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
    soloActivarImportadas: true,
    cargarOrdenes: true,
    cargarProducciones: true,
    modoProducciones: 'reemplazar',
  });
  const [aplicarFechaTurno, setAplicarFechaTurno] = useState(false);

  const fileInputRef = useRef<HTMLInputElement>(null);

  const guardarConfigLocal = (next: TareoFuenteConfig) => {
    setConfig(next);
    try {
      localStorage.setItem(STORAGE_KEYS.TAREO_CONFIG, JSON.stringify(next));
    } catch {}
  };

  const procesarPayload = (norm: TareoPayloadNormalizado) => {
    const totalItems = norm.maquinas.length + norm.ordenes.length + norm.producciones.length;
    if (totalItems === 0) {
      setErrorMsg('No se encontraron máquinas, órdenes ni cantidades realizadas/merma en los datos recibidos.');
      setPayload(null);
      return;
    }
    setErrorMsg('');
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

  const estadisticasPreview = useMemo(() => {
    if (!payload) return null;
    const totalCant = payload.producciones.reduce((s, p) => s + (p.cantidad || 0), 0);
    const totalMerma = payload.producciones.reduce((s, p) => s + (p.merma || 0), 0);
    return {
      maquinas: payload.maquinas.length,
      ordenes: payload.ordenes.length,
      producciones: payload.producciones.length,
      totalCant,
      totalMerma,
    };
  }, [payload]);

  const handleAplicar = () => {
    if (!payload) return;
    if (!opciones.cargarMaquinas && !opciones.cargarOrdenes && !opciones.cargarProducciones) {
      setErrorMsg('Marca al menos una sección para cargar (Máquinas, OP en Producción o Cantidades/Merma).');
      return;
    }

    const { maquinasSiguientes, turnoSiguiente, resumen } = aplicarDatosTareoATurno({
      payload,
      opciones,
      maquinasActuales: maquinas,
      turnoActual: turno,
      catalogo,
    });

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

    showToast('ok', partes.length ? `Tareo cargado: ${partes.join(' · ')}` : 'Datos de Tareo aplicados');
    onClose();
  };

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center p-3 sm:p-4 bg-black/75 backdrop-blur-xs">
      <div className="bg-[#1A202C] border border-[#2D3748] rounded-2xl w-full max-w-2xl max-h-[92vh] flex flex-col shadow-2xl overflow-hidden">
        {/* Header */}
        <div className="flex items-center justify-between px-4 py-3 border-b border-[#2D3748] bg-[#232A38]">
          <div className="flex items-center gap-2">
            <Download size={17} className="text-[#F2A93B]" />
            <h3 className="m-0 text-sm sm:text-base font-bold text-white uppercase font-['Oswald',sans-serif] tracking-wide">
              Cargar desde Monitor de Tareo
            </h3>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="text-[#A0AEC0] hover:text-white p-1 rounded-lg cursor-pointer"
            aria-label="Cerrar"
          >
            <X size={18} />
          </button>
        </div>

        {/* Body */}
        <div className="p-4 overflow-y-auto space-y-3.5 text-xs">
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
                className="w-full h-28 p-2 rounded-lg border border-[#4A5568] bg-[#12161F] text-white font-['IBM_Plex_Mono',monospace] text-[11px] outline-none focus:border-[#F2A93B]"
              />
              <button
                type="button"
                onClick={handleLeerTextoJson}
                className="w-full flex items-center justify-center gap-1.5 bg-[#F2A93B] text-[#12161F] py-2 px-3 rounded-lg text-xs font-bold uppercase font-['Oswald',sans-serif] tracking-wider cursor-pointer hover:brightness-105"
              >
                <Check size={14} />
                <span>Leer datos pegados</span>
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

          {/* Preview & Selection */}
          {payload && estadisticasPreview && (
            <div className="bg-[#232A38] border border-[#F2A93B]/60 rounded-xl p-3 space-y-3">
              <div className="flex items-center justify-between gap-2 flex-wrap border-b border-[#2D3748] pb-2">
                <span className="text-xs font-bold uppercase tracking-wide text-[#F6AD55] font-['Oswald',sans-serif]">
                  Datos listos para cargar al Turno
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

              {/* Qué secciones aplicar */}
              <div className="space-y-2">
                {/* 1. Máquinas */}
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
                      <span>Máquinas ({estadisticasPreview.maquinas} detectadas)</span>
                    </div>
                    <div className="text-[11px] text-[#A0AEC0]">
                      Activa las máquinas recibidas (y crea las que aún no existan en tu lista).
                    </div>
                    {opciones.cargarMaquinas && (
                      <label className="inline-flex items-center gap-1.5 mt-1.5 text-[11px] text-[#CBD5E0] cursor-pointer">
                        <input
                          type="checkbox"
                          checked={opciones.soloActivarImportadas}
                          onChange={(e) =>
                            setOpciones((p) => ({ ...p, soloActivarImportadas: e.target.checked }))
                          }
                          className="accent-[#F2A93B]"
                        />
                        <span>Desactivar las máquinas que no vengan en Tareo</span>
                      </label>
                    )}
                  </div>
                </label>

                {/* 2. OP en producción */}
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
                      <span>OP en producción ({estadisticasPreview.ordenes} asignaciones)</span>
                    </div>
                    <div className="text-[11px] text-[#A0AEC0]">
                      Asigna OP, modelo, personal y motivo de parada a cada máquina correspondiente.
                    </div>
                  </div>
                </label>

                {/* 3. Cantidades realizadas y merma */}
                <div className="p-2 rounded-lg bg-[#1A202C] border border-[#2D3748] space-y-1.5">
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
                          Cantidades realizadas y merma ({estadisticasPreview.producciones} registros ·{' '}
                          <span className="text-[#F6AD55] font-['IBM_Plex_Mono',monospace]">
                            {estadisticasPreview.totalCant.toLocaleString('es-PE')} u
                          </span>{' '}
                          ·{' '}
                          <span className="text-[#FC8181] font-['IBM_Plex_Mono',monospace]">
                            {estadisticasPreview.totalMerma.toLocaleString('es-PE')} merma
                          </span>
                          )
                        </span>
                      </div>
                    </div>
                  </label>

                  {opciones.cargarProducciones && estadisticasPreview.producciones > 0 && (
                    <div className="pl-5 flex flex-wrap gap-3 text-[11px] text-[#CBD5E0]">
                      <label className="inline-flex items-center gap-1.5 cursor-pointer">
                        <input
                          type="radio"
                          name="modoProdTareo"
                          checked={opciones.modoProducciones === 'reemplazar'}
                          onChange={() => setOpciones((p) => ({ ...p, modoProducciones: 'reemplazar' }))}
                          className="accent-[#F2A93B]"
                        />
                        <span>Reemplazar avances en esas máquinas</span>
                      </label>
                      <label className="inline-flex items-center gap-1.5 cursor-pointer">
                        <input
                          type="radio"
                          name="modoProdTareo"
                          checked={opciones.modoProducciones === 'agregar'}
                          onChange={() => setOpciones((p) => ({ ...p, modoProducciones: 'agregar' }))}
                          className="accent-[#F2A93B]"
                        />
                        <span>Sumar como nuevos avances</span>
                      </label>
                    </div>
                  )}
                </div>
              </div>

              {/* Detalle breve */}
              <div className="max-h-36 overflow-y-auto space-y-1 pr-1">
                {payload.producciones.slice(0, 20).map((p, i) => (
                  <div
                    key={`p-${i}`}
                    className="flex items-center justify-between gap-2 px-2 py-1 rounded bg-[#1A202C]/70 border border-[#2D3748] text-[11px]"
                  >
                    <span className="text-white truncate">
                      <strong className="text-[#F6AD55] font-['IBM_Plex_Mono',monospace]">{p.maquina}</strong>
                      {p.op ? ` · OP ${p.op}` : ''}
                      {p.modelo ? ` (${p.modelo})` : ''}
                    </span>
                    <span className="font-['IBM_Plex_Mono',monospace] shrink-0">
                      <strong className="text-[#68D391]">+{p.cantidad.toLocaleString('es-PE')} u</strong>
                      {p.merma > 0 && <span className="text-[#FC8181] ml-1.5">-{p.merma} m</span>}
                    </span>
                  </div>
                ))}
                {payload.producciones.length === 0 &&
                  payload.ordenes.slice(0, 20).map((o, i) => (
                    <div
                      key={`o-${i}`}
                      className="flex items-center justify-between gap-2 px-2 py-1 rounded bg-[#1A202C]/70 border border-[#2D3748] text-[11px]"
                    >
                      <span className="text-white truncate">
                        <strong className="text-[#F6AD55] font-['IBM_Plex_Mono',monospace]">{o.maquina}</strong>
                        {` · OP ${o.op}`}
                        {o.modelo ? ` (${o.modelo})` : ''}
                      </span>
                      {o.personal && <span className="text-[#A0AEC0] truncate max-w-[140px]">{o.personal}</span>}
                    </div>
                  ))}
              </div>
            </div>
          )}
        </div>

        {/* Footer */}
        <div className="px-4 py-3 border-t border-[#2D3748] bg-[#232A38] flex items-center justify-end gap-2">
          <button
            type="button"
            onClick={onClose}
            className="py-2 px-4 rounded-xl border border-[#4A5568] text-[#CBD5E0] hover:text-white text-xs font-semibold cursor-pointer"
          >
            Cancelar
          </button>
          <button
            type="button"
            disabled={!payload}
            onClick={handleAplicar}
            className="flex items-center gap-1.5 bg-[#F2A93B] text-[#12161F] py-2 px-4 rounded-xl text-xs font-bold uppercase font-['Oswald',sans-serif] tracking-wider cursor-pointer hover:brightness-105 disabled:opacity-40 disabled:cursor-not-allowed"
          >
            <Check size={14} />
            <span>Aplicar al Turno</span>
          </button>
        </div>
      </div>
    </div>
  );
};
