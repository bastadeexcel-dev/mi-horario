import React, { useState, useMemo, useEffect } from "react";
import * as XLSX from "xlsx";
import { supabase, supabaseHabilitado } from "./supabase";

// ============================================================
//  Mi Horario — lee el Excel mensual del trabajo y muestra
//  el MES COMPLETO día por día: qué días trabaja y con qué
//  horario. Sin hacer zoom. Tocá un día para ver detalle + notas.
//
//  Formato del Excel (confirmado con archivo real):
//   - La hoja tiene varios BLOQUES verticales (semanas).
//   - En cada bloque: fila "lunes/martes.." + fila de fechas
//     + fila de horas (10..21) + una fila por persona.
//   - Cada día ocupa ~13 columnas (una por hora).
//   - Celda = "1" -> esa persona trabaja esa hora.
// ============================================================

const DIAS_SEMANA = ["lunes","martes","miércoles","miercoles","jueves","viernes","sábado","sabado","domingo"];
const MESES = ["enero","febrero","marzo","abril","mayo","junio","julio","agosto","septiembre","octubre","noviembre","diciembre"];
const DIA_CORTO = ["Dom","Lun","Mar","Mié","Jue","Vie","Sáb"];

const norm = (s) =>
  String(s ?? "").toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "").trim();

// Convierte un valor de celda (fecha) a objeto Date.
// SheetJS puede dar Date, número serial, o string.
const aFecha = (v) => {
  if (v instanceof Date) return v;
  if (typeof v === "number") {
    // serial de Excel -> Date
    const d = XLSX.SSF ? XLSX.SSF.parse_date_code(v) : null;
    if (d) return new Date(d.y, d.m - 1, d.d);
  }
  if (typeof v === "string") {
    const t = Date.parse(v);
    if (!isNaN(t)) return new Date(t);
  }
  return null;
};

// ---- Parser principal: del array de filas del Excel saca,
// ---- para cada persona, su lista de días del mes con horario.
function parsearHorarios(matriz) {
  // matriz: array de filas, cada fila array de celdas (con valores crudos).
  const bloques = [];

  for (let r = 0; r < matriz.length; r++) {
    const fila = matriz[r] || [];
    // ¿es una fila de días? buscamos "lunes" en las primeras columnas
    const idxLunes = fila.findIndex((c) => norm(c) === "lunes");
    if (idxLunes === -1) continue;

    // columnas donde arranca cada día en esta fila
    const diasCols = [];
    fila.forEach((c, ci) => {
      if (DIAS_SEMANA.includes(norm(c))) diasCols.push({ col: ci, dia: norm(c) });
    });
    if (diasCols.length === 0) continue;

    bloques.push({
      rDias: r,
      rFechas: r + 1,
      rHoras: r + 2,
      rPersonas: r + 3,
      diasCols,
    });
  }

  if (bloques.length === 0) return { personas: [], mes: null, anio: null };

  // Detectar dónde termina cada bloque (siguiente bloque o fin)
  bloques.forEach((b, i) => {
    b.rFin = i + 1 < bloques.length ? bloques[i + 1].rDias : matriz.length;
  });

  // Recolectar nombres de personas (col 0) del primer bloque
  const primer = bloques[0];
  const nombres = [];
  for (let r = primer.rPersonas; r < primer.rFin; r++) {
    const nombre = String((matriz[r] || [])[0] ?? "").trim();
    if (nombre && !/^legajo/i.test(nombre) && norm(nombre) !== "gomez pardo") {
      nombres.push(nombre);
    }
  }

  // Para cada persona, extraer todos los días del mes
  const personas = nombres.map((nombre) => {
    const dias = [];
    for (const b of bloques) {
      // fila de esta persona dentro del bloque
      let pr = -1;
      for (let r = b.rPersonas; r < b.rFin; r++) {
        const a = String((matriz[r] || [])[0] ?? "").trim();
        if (a === nombre) { pr = r; break; }
      }
      if (pr === -1) continue;

      const filaHoras = matriz[b.rHoras] || [];
      const filaFechas = matriz[b.rFechas] || [];
      const filaPersona = matriz[pr] || [];

      const cols = b.diasCols.map((d) => d.col);
      cols.push((matriz[b.rDias] || []).length + 50); // sentinela fin

      for (let i = 0; i < b.diasCols.length; i++) {
        const cIni = b.diasCols[i].col;
        const cFin = cols[i + 1];
        const fecha = aFecha(filaFechas[cIni]);
        // horas con "1"
        const horas = [];
        for (let c = cIni; c < cFin; c++) {
          const val = String(filaPersona[c] ?? "").trim();
          const h = filaHoras[c];
          if (val === "1" && h !== undefined && h !== null && h !== "") {
            const hn = parseInt(h, 10);
            if (!isNaN(hn)) horas.push(hn);
          }
        }
        dias.push({ fecha, horas: horas.sort((a, b) => a - b) });
      }
    }
    return { nombre, dias: dias.filter((d) => d.fecha) };
  });

  // Detectar mes/año dominante para el título
  const todasFechas = personas.flatMap((p) => p.dias.map((d) => d.fecha)).filter(Boolean);
  let mes = null, anio = null;
  if (todasFechas.length) {
    const conteo = {};
    todasFechas.forEach((f) => {
      const k = `${f.getFullYear()}-${f.getMonth()}`;
      conteo[k] = (conteo[k] || 0) + 1;
    });
    const dominante = Object.entries(conteo).sort((a, b) => b[1] - a[1])[0][0];
    [anio, mes] = dominante.split("-").map(Number);
  }

  return { personas, mes, anio };
}

// Convierte horas trabajadas [10,11,12,...] en tramos legibles.
// Maneja turnos partidos (huecos): "10 a 14 y 18 a 22".
function tramos(horas) {
  if (!horas.length) return null;
  const grupos = [];
  let ini = horas[0], prev = horas[0];
  for (let i = 1; i < horas.length; i++) {
    if (horas[i] === prev + 1) { prev = horas[i]; }
    else { grupos.push([ini, prev + 1]); ini = horas[i]; prev = horas[i]; }
  }
  grupos.push([ini, prev + 1]);
  return grupos;
}

const fmtTramos = (horas) => {
  const g = tramos(horas);
  if (!g) return "Franco";
  return g.map(([a, b]) => `${a}:00 a ${b}:00`).join(" y ");
};

const totalHoras = (horas) => horas.length;

export default function App() {
  const [data, setData] = useState(null);       // { personas, mes, anio }
  const [seleccion, setSeleccion] = useState(null);
  const [error, setError] = useState("");
  const [fileName, setFileName] = useState("");
  const [diaAbierto, setDiaAbierto] = useState(null); // índice del día
  const [notas, setNotas] = useState({});        // { "nombre|iso": [ {..} ] }
  const [nuevaNota, setNuevaNota] = useState("");
  const [ediciones, setEdiciones] = useState({}); // { "nombre|iso": {horas:[...]} | {franco:true} }
  const [editando, setEditando] = useState(false);
  const [editEntrada, setEditEntrada] = useState(10);
  const [editSalida, setEditSalida] = useState(22);
  const [editFranco, setEditFranco] = useState(false);
  const [sync, setSync] = useState("idle"); // idle | cargando | guardado | error

  const procesar = async (file) => {
    setError(""); setSeleccion(null); setDiaAbierto(null); setFileName(file.name);
    try {
      const buf = await file.arrayBuffer();
      const wb = XLSX.read(buf, { cellDates: true });
      const ws = wb.Sheets[wb.SheetNames[0]];
      const matriz = XLSX.utils.sheet_to_json(ws, { header: 1, defval: "", raw: true });
      const parsed = parsearHorarios(matriz);
      if (!parsed.personas.length) {
        setError("No pude reconocer el formato. ¿Es la hoja del horario mensual?");
        return;
      }
      setData(parsed);
    } catch (e) {
      setError("No pude leer el archivo. Asegurate de que sea un Excel (.xlsx).");
    }
  };

  const persona = useMemo(
    () => data?.personas.find((p) => p.nombre === seleccion) || null,
    [data, seleccion]
  );

  const tituloMes = useMemo(() => {
    if (!data || data.mes == null) return "";
    return `${MESES[data.mes][0].toUpperCase()}${MESES[data.mes].slice(1)} ${data.anio}`;
  }, [data]);

  // Notas
  const isoDia = (f) => (f ? f.toISOString().slice(0, 10) : "");
  const claveNota = (f) => `${seleccion}|${isoDia(f)}`;
  const notasDe = (f) => notas[claveNota(f)] || [];
  const agregarNota = async (f) => {
    const t = nuevaNota.trim();
    if (!t) return;
    const k = claveNota(f);
    const idTemporal = Date.now();
    // optimista: la muestro ya, con id temporal
    setNotas((p) => ({ ...p, [k]: [...(p[k] || []), { id: idTemporal, texto: t, hecho: false }] }));
    setNuevaNota("");
    // guardo en la nube y reemplazo el id temporal por el real
    const idReal = await guardarNotaDB(seleccion, isoDia(f), t);
    if (idReal != null) {
      setNotas((p) => ({
        ...p,
        [k]: (p[k] || []).map((n) => (n.id === idTemporal ? { ...n, id: idReal } : n)),
      }));
    }
  };
  const toggleNota = (f, id) => {
    const k = claveNota(f);
    let nuevoHecho = false;
    setNotas((p) => ({
      ...p,
      [k]: (p[k] || []).map((n) => {
        if (n.id === id) { nuevoHecho = !n.hecho; return { ...n, hecho: nuevoHecho }; }
        return n;
      }),
    }));
    actualizarNotaDB(id, { hecho: nuevoHecho });
  };
  const borrarNota = (f, id) => {
    const k = claveNota(f);
    setNotas((p) => ({ ...p, [k]: (p[k] || []).filter((n) => n.id !== id) }));
    borrarNotaDB(id);
  };

  const reset = () => {
    setData(null); setSeleccion(null); setDiaAbierto(null); setError(""); setFileName("");
  };

  // --- Edición de días (se guarda por encima del Excel, sin tocar el original) ---
  const isoDe = (f) => (f ? f.toISOString().slice(0, 10) : "");
  const claveEd = (f) => `${seleccion}|${isoDe(f)}`;

  // Devuelve las horas EFECTIVAS de un día: la edición manual si existe,
  // si no, lo que vino del Excel.
  const horasEfectivas = (dia) => {
    const ed = ediciones[claveEd(dia.fecha)];
    if (ed) return ed.franco ? [] : ed.horas;
    return dia.horas;
  };
  const fueEditado = (dia) => Boolean(ediciones[claveEd(dia.fecha)]);

  const abrirEdicion = (dia) => {
    const h = horasEfectivas(dia);
    if (h.length) {
      setEditFranco(false);
      setEditEntrada(h[0]);
      setEditSalida(h[h.length - 1] + 1);
    } else {
      setEditFranco(true);
      setEditEntrada(10);
      setEditSalida(22);
    }
    setEditando(true);
  };

  const guardarEdicion = (dia) => {
    const k = claveEd(dia.fecha);
    let payload;
    if (editFranco) {
      payload = { franco: true };
    } else {
      const horas = [];
      for (let h = editEntrada; h < editSalida; h++) horas.push(h);
      payload = { horas };
    }
    setEdiciones((p) => ({ ...p, [k]: payload }));
    setEditando(false);
    guardarEdicionDB(seleccion, isoDe(dia.fecha), payload);
  };

  const quitarEdicion = (dia) => {
    const k = claveEd(dia.fecha);
    setEdiciones((p) => { const n = { ...p }; delete n[k]; return n; });
    setEditando(false);
    if (supabaseHabilitado) borrarEdicionDB(seleccion, isoDe(dia.fecha));
  };

  // ============================================================
  //  Sincronización con Supabase
  //  Al elegir persona: cargo sus notas y ediciones de la nube.
  //  Cada cambio se guarda en la nube (además del estado local).
  // ============================================================
  useEffect(() => {
    if (!seleccion || !supabaseHabilitado) return;
    let cancelado = false;
    (async () => {
      setSync("cargando");
      try {
        // Notas
        const { data: notasDB, error: e1 } = await supabase
          .from("notas").select("*").eq("persona", seleccion);
        // Ediciones
        const { data: edDB, error: e2 } = await supabase
          .from("ediciones").select("*").eq("persona", seleccion);
        if (e1 || e2) throw e1 || e2;
        if (cancelado) return;

        // Reconstruir estado local desde la nube
        const nMap = {};
        (notasDB || []).forEach((n) => {
          const k = `${n.persona}|${n.fecha}`;
          if (!nMap[k]) nMap[k] = [];
          nMap[k].push({ id: n.id, texto: n.texto, hecho: n.hecho });
        });
        const eMap = {};
        (edDB || []).forEach((e) => {
          const k = `${e.persona}|${e.fecha}`;
          eMap[k] = e.franco ? { franco: true } : { horas: e.horas || [] };
        });
        setNotas(nMap);
        setEdiciones(eMap);
        setSync("guardado");
      } catch (err) {
        if (!cancelado) setSync("error");
      }
    })();
    return () => { cancelado = true; };
  }, [seleccion]);

  // Guardar/actualizar una edición en la nube
  const guardarEdicionDB = async (persona, fecha, payload) => {
    if (!supabaseHabilitado) return;
    try {
      setSync("cargando");
      await supabase.from("ediciones").upsert(
        {
          persona,
          fecha,
          franco: Boolean(payload.franco),
          horas: payload.franco ? null : payload.horas,
        },
        { onConflict: "persona,fecha" }
      );
      setSync("guardado");
    } catch { setSync("error"); }
  };

  const borrarEdicionDB = async (persona, fecha) => {
    if (!supabaseHabilitado) return;
    try {
      await supabase.from("ediciones").delete().eq("persona", persona).eq("fecha", fecha);
    } catch {}
  };

  // Guardar una nota nueva en la nube (devuelve el id real de la DB)
  const guardarNotaDB = async (persona, fecha, texto) => {
    if (!supabaseHabilitado) return null;
    try {
      const { data } = await supabase
        .from("notas")
        .insert({ persona, fecha, texto, hecho: false })
        .select().single();
      return data?.id ?? null;
    } catch { return null; }
  };

  const actualizarNotaDB = async (id, campos) => {
    if (!supabaseHabilitado) return;
    try { await supabase.from("notas").update(campos).eq("id", id); } catch {}
  };

  const borrarNotaDB = async (id) => {
    if (!supabaseHabilitado) return;
    try { await supabase.from("notas").delete().eq("id", id); } catch {}
  };

  // Resumen del mes de la persona (contando ediciones)
  const resumen = useMemo(() => {
    if (!persona) return null;
    let diasTrabaja = 0, totalH = 0;
    persona.dias.forEach((d) => {
      const ed = ediciones[`${seleccion}|${isoDe(d.fecha)}`];
      const h = ed ? (ed.franco ? [] : ed.horas) : d.horas;
      if (h.length) { diasTrabaja++; totalH += h.length; }
    });
    return { diasTrabaja, francos: persona.dias.length - diasTrabaja, totalH };
  }, [persona, ediciones, seleccion]);

  const diaSel = diaAbierto != null && persona ? persona.dias[diaAbierto] : null;

  return (
    <div style={S.wrap}>
      <style>{CSS}</style>

      <header style={S.header}>
        <div style={S.brandDot} />
        <div>
          <h1 style={S.h1}>Mi Horario</h1>
          <p style={S.sub}>El mes completo, día por día. Sin hacer zoom.</p>
        </div>
      </header>

      {/* Paso 1: subir */}
      {!data && (
        <label style={S.drop} className="drop"
          onDragOver={(e) => e.preventDefault()}
          onDrop={(e) => { e.preventDefault(); const f = e.dataTransfer.files?.[0]; if (f) procesar(f); }}>
          <input type="file" accept=".xlsx,.xls" style={{ display: "none" }}
            onChange={(e) => e.target.files?.[0] && procesar(e.target.files[0])} />
          <div style={S.dropIcon}>↑</div>
          <div style={S.dropTitle}>Subí el Excel del mes</div>
          <div style={S.dropHint}>Tocá acá o arrastrá el archivo .xlsx</div>
        </label>
      )}

      {error && <div style={S.error}>{error}</div>}

      {/* Paso 2: elegir persona */}
      {data && !seleccion && (
        <div style={S.card}>
          <div style={S.fileRow}>
            <span style={S.fileTag}>✓ {fileName}{tituloMes ? ` · ${tituloMes}` : ""}</span>
            <button style={S.linkBtn} onClick={reset}>Cambiar</button>
          </div>
          <h2 style={S.h2}>¿Cuál sos vos?</h2>
          <p style={S.h2sub}>Elegí tu nombre de la lista.</p>
          <div style={S.nombresGrid}>
            {data.personas.map((p) => (
              <button key={p.nombre} style={S.nombreBtn} className="nombreBtn"
                onClick={() => setSeleccion(p.nombre)}>
                {p.nombre}
              </button>
            ))}
          </div>
        </div>
      )}

      {/* Paso 3: el mes */}
      {persona && (
        <div>
          <div style={S.semanaHead}>
            <div>
              <div style={S.semanaNombre}>{persona.nombre.replace(/^\d+\s*-\s*/, "")}</div>
              <div style={S.mesLabel}>
                {tituloMes}
                {supabaseHabilitado && sync === "cargando" && <span style={S.syncTxt}> · guardando…</span>}
                {supabaseHabilitado && sync === "guardado" && <span style={S.syncOk}> · ✓ en la nube</span>}
                {supabaseHabilitado && sync === "error" && <span style={S.syncErr}> · sin conexión</span>}
              </div>
              <button style={S.linkBtn} onClick={() => setSeleccion(null)}>No soy yo</button>
            </div>
            <button style={S.linkBtn} onClick={reset}>Otro archivo</button>
          </div>

          {resumen && (
            <div style={S.resumen}>
              <div style={S.stat}><div style={S.statN}>{resumen.diasTrabaja}</div><div style={S.statL}>días</div></div>
              <div style={S.stat}><div style={S.statN}>{resumen.totalH}</div><div style={S.statL}>horas</div></div>
              <div style={S.stat}><div style={S.statN}>{resumen.francos}</div><div style={S.statL}>francos</div></div>
            </div>
          )}

          <div style={S.dias}>
            {persona.dias.map((d, i) => {
              const hEf = horasEfectivas(d);
              const trabaja = hEf.length > 0;
              const editado = fueEditado(d);
              const f = d.fecha;
              const cant = notasDe(f).length;
              const pend = notasDe(f).filter((n) => !n.hecho).length;
              return (
                <button key={i} className="diaCard"
                  onClick={() => { setDiaAbierto(i); setNuevaNota(""); setEditando(false); }}
                  style={{ ...S.diaCard, ...(trabaja ? S.diaTrabaja : S.diaLibre) }}>
                  <div style={S.diaLeft}>
                    <div style={S.diaFecha}>
                      <span style={S.diaNum}>{f.getDate()}</span>
                      <span style={S.diaDow}>{DIA_CORTO[f.getDay()]}</span>
                    </div>
                    <div style={S.diaTags}>
                      {editado && <div style={S.editTag}>editado</div>}
                      {cant > 0 && (
                        <div style={S.notaTag}>
                          {pend > 0 ? `${pend} pend.` : `${cant} nota${cant > 1 ? "s" : ""}`}
                        </div>
                      )}
                    </div>
                  </div>
                  <div style={S.diaRight}>
                    <div style={trabaja ? S.diaValor : S.diaValorLibre}>
                      {trabaja ? fmtTramos(hEf) : "Franco"}
                    </div>
                    {trabaja && <div style={S.diaHoras}>{hEf.length}h</div>}
                    <span style={S.chevron}>›</span>
                  </div>
                </button>
              );
            })}
          </div>
          <p style={S.hintTocar}>Tocá un día para ver detalle y agregar notas.</p>
        </div>
      )}

      {/* Panel de detalle */}
      {diaSel && (
        <div style={S.overlay} className="overlay" onClick={() => { setDiaAbierto(null); setEditando(false); }}>
          <div style={S.sheet} className="sheet" onClick={(e) => e.stopPropagation()}>
            <div style={S.sheetGrab} />
            <div style={S.sheetHead}>
              <div>
                <div style={S.sheetDia}>
                  {DIA_CORTO[diaSel.fecha.getDay()]} {diaSel.fecha.getDate()} de {MESES[diaSel.fecha.getMonth()]}
                </div>
                <div style={horasEfectivas(diaSel).length ? S.sheetHora : S.sheetHoraLibre}>
                  {horasEfectivas(diaSel).length
                    ? fmtTramos(horasEfectivas(diaSel)) + `  ·  ${horasEfectivas(diaSel).length}h`
                    : "Día libre"}
                  {fueEditado(diaSel) && <span style={S.editInline}> · editado</span>}
                </div>
              </div>
              <button style={S.cerrar} onClick={() => { setDiaAbierto(null); setEditando(false); }}>✕</button>
            </div>

            {/* Modo edición del horario */}
            {editando ? (
              <div style={S.editBox}>
                <div style={S.editTitulo}>Cambiar horario de este día</div>
                <label style={S.francoRow}>
                  <input type="checkbox" checked={editFranco}
                    onChange={(e) => setEditFranco(e.target.checked)} style={S.checkbox} />
                  <span>Marcar como franco (día libre)</span>
                </label>
                {!editFranco && (
                  <div style={S.horasRow}>
                    <div style={S.horaCol}>
                      <div style={S.horaLabel}>Entra</div>
                      <select style={S.select} value={editEntrada}
                        onChange={(e) => setEditEntrada(Number(e.target.value))}>
                        {Array.from({ length: 15 }, (_, k) => k + 8).map((h) => (
                          <option key={h} value={h}>{h}:00</option>
                        ))}
                      </select>
                    </div>
                    <div style={S.horaSep}>→</div>
                    <div style={S.horaCol}>
                      <div style={S.horaLabel}>Sale</div>
                      <select style={S.select} value={editSalida}
                        onChange={(e) => setEditSalida(Number(e.target.value))}>
                        {Array.from({ length: 15 }, (_, k) => k + 9).map((h) => (
                          <option key={h} value={h}>{h}:00</option>
                        ))}
                      </select>
                    </div>
                  </div>
                )}
                {!editFranco && editSalida <= editEntrada && (
                  <div style={S.editError}>La salida tiene que ser después de la entrada.</div>
                )}
                <div style={S.editBtns}>
                  <button style={S.btnSec} onClick={() => setEditando(false)}>Cancelar</button>
                  <button style={S.btnPri} className="addBtn"
                    disabled={!editFranco && editSalida <= editEntrada}
                    onClick={() => guardarEdicion(diaSel)}>Guardar</button>
                </div>
                {fueEditado(diaSel) && (
                  <button style={S.btnQuitar} onClick={() => quitarEdicion(diaSel)}>
                    Volver al horario original del Excel
                  </button>
                )}
              </div>
            ) : (
              <button style={S.btnEditar} className="btnEditar" onClick={() => abrirEdicion(diaSel)}>
                ✎ Editar horario de este día
              </button>
            )}

            <div style={S.notasLabel}>Notas y tareas</div>
            <div style={S.notasLista}>
              {notasDe(diaSel.fecha).length === 0 && (
                <div style={S.notasVacio}>Todavía no hay notas para este día.</div>
              )}
              {notasDe(diaSel.fecha).map((n) => (
                <div key={n.id} style={S.notaItem}>
                  <button style={{ ...S.check, ...(n.hecho ? S.checkOn : {}) }}
                    onClick={() => toggleNota(diaSel.fecha, n.id)}>{n.hecho ? "✓" : ""}</button>
                  <span style={{ ...S.notaTexto, ...(n.hecho ? S.notaTachada : {}) }}>{n.texto}</span>
                  <button style={S.borrar} onClick={() => borrarNota(diaSel.fecha, n.id)}>✕</button>
                </div>
              ))}
            </div>
            <div style={S.agregarRow}>
              <input style={S.input} value={nuevaNota}
                onChange={(e) => setNuevaNota(e.target.value)}
                onKeyDown={(e) => e.key === "Enter" && agregarNota(diaSel.fecha)}
                placeholder="Ej: llevar uniforme, pedir cambio..." />
              <button style={S.addBtn} className="addBtn" onClick={() => agregarNota(diaSel.fecha)}>Agregar</button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

const ACCENT = "#7C5CFF";
const ACCENT2 = "#4DD6C1";

const S = {
  wrap: { minHeight: "100vh", background: "radial-gradient(1200px 600px at 50% -10%, #1c1b2e 0%, #0d0d14 60%)", color: "#EDECF5", fontFamily: "'Inter', system-ui, -apple-system, sans-serif", padding: "28px 18px 60px", maxWidth: 620, margin: "0 auto" },
  header: { display: "flex", gap: 14, alignItems: "center", marginBottom: 26 },
  brandDot: { width: 44, height: 44, borderRadius: 14, background: `linear-gradient(135deg, ${ACCENT}, ${ACCENT2})`, boxShadow: `0 8px 30px ${ACCENT}55` },
  h1: { fontSize: 24, fontWeight: 800, margin: 0, letterSpacing: -0.5 },
  sub: { fontSize: 14, color: "#9d9bb5", margin: "2px 0 0" },
  drop: { display: "flex", flexDirection: "column", alignItems: "center", justifyContent: "center", gap: 8, padding: "48px 20px", cursor: "pointer", border: "1.5px dashed #3a3852", borderRadius: 20, background: "rgba(124,92,255,0.04)", textAlign: "center" },
  dropIcon: { width: 52, height: 52, borderRadius: "50%", background: `linear-gradient(135deg, ${ACCENT}, ${ACCENT2})`, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 24, fontWeight: 700, color: "#fff", marginBottom: 6 },
  dropTitle: { fontSize: 18, fontWeight: 700 },
  dropHint: { fontSize: 13.5, color: "#8987a0" },
  error: { marginTop: 16, padding: "14px 16px", borderRadius: 12, background: "rgba(255,90,120,0.12)", border: "1px solid rgba(255,90,120,0.3)", color: "#ffb3c0", fontSize: 14 },
  card: { marginTop: 4, padding: 22, borderRadius: 20, background: "rgba(255,255,255,0.03)", border: "1px solid rgba(255,255,255,0.06)" },
  fileRow: { display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 18, gap: 10 },
  fileTag: { fontSize: 13, color: ACCENT2, fontWeight: 600 },
  h2: { fontSize: 20, fontWeight: 800, margin: 0 },
  h2sub: { fontSize: 14, color: "#9d9bb5", margin: "4px 0 18px" },
  nombresGrid: { display: "grid", gridTemplateColumns: "1fr 1fr", gap: 10 },
  nombreBtn: { padding: "16px 14px", borderRadius: 14, cursor: "pointer", background: "rgba(124,92,255,0.08)", border: "1px solid rgba(124,92,255,0.2)", color: "#EDECF5", fontSize: 14.5, fontWeight: 600, textAlign: "left", transition: "all .15s ease" },
  semanaHead: { display: "flex", justifyContent: "space-between", alignItems: "flex-start", marginBottom: 16 },
  semanaNombre: { fontSize: 24, fontWeight: 800, letterSpacing: -0.5 },
  mesLabel: { fontSize: 14, color: ACCENT2, fontWeight: 600, marginTop: 2 },
  syncTxt: { color: "#8987a0", fontWeight: 500 },
  syncOk: { color: "#7fd8c6", fontWeight: 500 },
  syncErr: { color: "#ffb3c0", fontWeight: 500 },
  resumen: { display: "flex", gap: 10, marginBottom: 20 },
  stat: { flex: 1, padding: "14px 10px", borderRadius: 14, background: "rgba(255,255,255,0.03)", border: "1px solid rgba(255,255,255,0.06)", textAlign: "center" },
  statN: { fontSize: 22, fontWeight: 800, letterSpacing: -0.5 },
  statL: { fontSize: 12, color: "#8987a0", marginTop: 2 },
  dias: { display: "flex", flexDirection: "column", gap: 10 },
  diaCard: { display: "flex", justifyContent: "space-between", alignItems: "center", padding: "16px 18px", borderRadius: 16, width: "100%", cursor: "pointer", textAlign: "left", color: "#EDECF5", transition: "transform .12s ease, box-shadow .12s ease" },
  diaTrabaja: { background: "linear-gradient(135deg, rgba(124,92,255,0.18), rgba(77,214,193,0.1))", border: "1px solid rgba(124,92,255,0.3)" },
  diaLibre: { background: "rgba(255,255,255,0.025)", border: "1px solid rgba(255,255,255,0.06)" },
  diaLeft: { display: "flex", alignItems: "center", gap: 14 },
  diaTags: { display: "flex", flexDirection: "column", gap: 4, alignItems: "flex-start" },
  editTag: { fontSize: 11, fontWeight: 700, color: "#ffd27a", background: "rgba(255,190,60,0.14)", padding: "3px 8px", borderRadius: 999 },
  diaFecha: { display: "flex", flexDirection: "column", alignItems: "center", minWidth: 38 },
  diaNum: { fontSize: 22, fontWeight: 800, lineHeight: 1 },
  diaDow: { fontSize: 11, color: "#9d9bb5", fontWeight: 600, textTransform: "uppercase", marginTop: 2 },
  notaTag: { fontSize: 11, fontWeight: 700, color: ACCENT2, background: "rgba(77,214,193,0.12)", padding: "3px 8px", borderRadius: 999 },
  diaRight: { display: "flex", alignItems: "center", gap: 10 },
  diaValor: { fontSize: 15.5, fontWeight: 700, textAlign: "right" },
  diaValorLibre: { fontSize: 14, fontWeight: 600, color: "#6d6b82" },
  diaHoras: { fontSize: 12, fontWeight: 700, color: ACCENT2, background: "rgba(77,214,193,0.1)", padding: "3px 8px", borderRadius: 8, minWidth: 30, textAlign: "center" },
  chevron: { fontSize: 24, color: "#6d6b82", lineHeight: 1 },
  hintTocar: { fontSize: 13, color: "#6d6b82", textAlign: "center", marginTop: 16 },
  linkBtn: { background: "none", border: "none", color: ACCENT2, fontSize: 13.5, fontWeight: 600, cursor: "pointer", padding: 0, marginTop: 4 },
  overlay: { position: "fixed", inset: 0, background: "rgba(6,6,12,0.66)", backdropFilter: "blur(4px)", display: "flex", alignItems: "flex-end", justifyContent: "center", zIndex: 50 },
  sheet: { width: "100%", maxWidth: 620, background: "#15141f", borderRadius: "24px 24px 0 0", border: "1px solid rgba(255,255,255,0.08)", borderBottom: "none", padding: "12px 22px 28px", boxShadow: "0 -20px 60px rgba(0,0,0,0.5)" },
  sheetGrab: { width: 40, height: 4, borderRadius: 999, background: "#3a3852", margin: "0 auto 18px" },
  sheetHead: { display: "flex", justifyContent: "space-between", alignItems: "flex-start", marginBottom: 22 },
  sheetDia: { fontSize: 20, fontWeight: 800, letterSpacing: -0.4 },
  sheetHora: { fontSize: 16, fontWeight: 700, marginTop: 4, background: `linear-gradient(135deg, ${ACCENT}, ${ACCENT2})`, WebkitBackgroundClip: "text", WebkitTextFillColor: "transparent" },
  sheetHoraLibre: { fontSize: 15, fontWeight: 600, color: "#6d6b82", marginTop: 4 },
  cerrar: { background: "rgba(255,255,255,0.06)", border: "none", color: "#c9c7dd", width: 34, height: 34, borderRadius: "50%", fontSize: 15, cursor: "pointer" },
  notasLabel: { fontSize: 13, fontWeight: 700, color: "#8987a0", textTransform: "uppercase", letterSpacing: 0.5, marginBottom: 12 },
  notasLista: { display: "flex", flexDirection: "column", gap: 8, marginBottom: 16, maxHeight: 240, overflowY: "auto" },
  notasVacio: { fontSize: 14, color: "#6d6b82", padding: "10px 0" },
  notaItem: { display: "flex", alignItems: "center", gap: 12, padding: "12px 14px", borderRadius: 12, background: "rgba(255,255,255,0.03)", border: "1px solid rgba(255,255,255,0.06)" },
  check: { width: 24, height: 24, minWidth: 24, borderRadius: 7, cursor: "pointer", border: "1.5px solid #4a4863", background: "transparent", color: "#fff", fontSize: 13, fontWeight: 800, display: "flex", alignItems: "center", justifyContent: "center" },
  checkOn: { background: ACCENT2, borderColor: ACCENT2, color: "#0d0d14" },
  notaTexto: { flex: 1, fontSize: 15, color: "#EDECF5" },
  notaTachada: { textDecoration: "line-through", color: "#6d6b82" },
  borrar: { background: "none", border: "none", color: "#6d6b82", fontSize: 14, cursor: "pointer", padding: 4 },
  agregarRow: { display: "flex", gap: 10 },
  editInline: { color: "#ffd27a", fontWeight: 600 },
  btnEditar: { width: "100%", padding: "13px", borderRadius: 12, cursor: "pointer", background: "rgba(124,92,255,0.1)", border: "1px solid rgba(124,92,255,0.3)", color: "#c9bfff", fontSize: 15, fontWeight: 700, marginBottom: 22 },
  editBox: { padding: 16, borderRadius: 14, background: "rgba(124,92,255,0.06)", border: "1px solid rgba(124,92,255,0.2)", marginBottom: 22 },
  editTitulo: { fontSize: 15, fontWeight: 700, marginBottom: 14 },
  francoRow: { display: "flex", alignItems: "center", gap: 10, fontSize: 14.5, color: "#c9c7dd", cursor: "pointer", marginBottom: 14 },
  checkbox: { width: 18, height: 18, accentColor: ACCENT, cursor: "pointer" },
  horasRow: { display: "flex", alignItems: "flex-end", gap: 12, marginBottom: 6 },
  horaCol: { flex: 1 },
  horaLabel: { fontSize: 12, color: "#8987a0", fontWeight: 600, marginBottom: 6 },
  horaSep: { fontSize: 18, color: "#6d6b82", paddingBottom: 12 },
  select: { width: "100%", padding: "12px 14px", borderRadius: 10, fontSize: 16, background: "#1b1a28", border: "1px solid rgba(255,255,255,0.12)", color: "#EDECF5", outline: "none", cursor: "pointer" },
  editError: { fontSize: 13, color: "#ffb3c0", marginTop: 8 },
  editBtns: { display: "flex", gap: 10, marginTop: 16 },
  btnSec: { flex: 1, padding: "12px", borderRadius: 10, cursor: "pointer", background: "rgba(255,255,255,0.05)", border: "1px solid rgba(255,255,255,0.1)", color: "#c9c7dd", fontSize: 15, fontWeight: 600 },
  btnPri: { flex: 1, padding: "12px", borderRadius: 10, cursor: "pointer", background: `linear-gradient(135deg, ${ACCENT}, ${ACCENT2})`, border: "none", color: "#fff", fontSize: 15, fontWeight: 700 },
  btnQuitar: { width: "100%", marginTop: 12, padding: "10px", borderRadius: 10, cursor: "pointer", background: "none", border: "none", color: "#8987a0", fontSize: 13, fontWeight: 600, textDecoration: "underline" },
  input: { flex: 1, padding: "14px 16px", borderRadius: 12, fontSize: 15, background: "rgba(255,255,255,0.04)", border: "1px solid rgba(255,255,255,0.1)", color: "#EDECF5", outline: "none" },
  addBtn: { padding: "0 20px", borderRadius: 12, cursor: "pointer", background: `linear-gradient(135deg, ${ACCENT}, ${ACCENT2})`, border: "none", color: "#fff", fontSize: 15, fontWeight: 700, whiteSpace: "nowrap" },
};

const CSS = `
  .drop:hover { border-color: ${ACCENT}; background: rgba(124,92,255,0.07); }
  .nombreBtn:hover { background: rgba(124,92,255,0.16); border-color: ${ACCENT}; transform: translateY(-1px); }
  .diaCard:hover { transform: translateY(-2px); box-shadow: 0 8px 24px rgba(0,0,0,0.35); }
  .diaCard:active { transform: translateY(0); }
  .addBtn:hover { filter: brightness(1.1); }
  .addBtn:disabled { opacity: 0.4; cursor: not-allowed; }
  .btnEditar:hover { background: rgba(124,92,255,0.18); }
  .input:focus { border-color: ${ACCENT}; }
  .sheet { animation: slideUp .28s cubic-bezier(0.16,1,0.3,1); }
  .overlay { animation: fade .2s ease; }
  @keyframes slideUp { from { transform: translateY(100%); } to { transform: translateY(0); } }
  @keyframes fade { from { opacity: 0; } to { opacity: 1; } }
  input::placeholder { color: #6d6b82; }
  * { box-sizing: border-box; }
`;
