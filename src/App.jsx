import { useState, useEffect } from "react";

// ── Configuración de actividades con cupos por nivel ──────────────────────────
const ACTIVIDADES = [
  { id: "guitarra",     nombre: "Guitarra",      primaria: 16, secundaria: 10, inicial: null },
  { id: "violin",       nombre: "Violín",        primaria: 10, secundaria: 10, inicial: null },
  { id: "piano",        nombre: "Piano",         primaria: 16, secundaria: 10, inicial: null },
  { id: "bateria",      nombre: "Batería",       primaria: 6, secundaria: 6, inicial: null },
  { id: "karate",       nombre: "Karate",        primaria: 15, secundaria: 12, inicial: null },
  { id: "aslut",        nombre: "Aslut",         primaria: 12, secundaria: 8, inicial: null },
  { id: "ajedrez",      nombre: "Ajedrez",       primaria: 20, secundaria: 12, inicial: null },
  { id: "oratoria",     nombre: "Oratoria",      primaria: 20, secundaria: 10, inicial: null },
  { id: "robotica",     nombre: "Robótica",      primaria: 20, secundaria: 20, inicial: null },
  { id: "baile_moderno",nombre: "Baile Moderno", primaria: 18, secundaria: 16,  inicial: null },
];

const NIVELES = ["Primaria", "Secundaria", "Inicial"];
// Fecha de cierre: 4 días desde hoy
const FECHA_CIERRE = new Date("2026-03-10T23:59:59");

// ── Helpers de Storage ────────────────────────────────────────────────────────
const STORAGE_KEY_INSCRIPCIONES = "inscripciones_v1";
const STORAGE_KEY_CUPOS = "cupos_v1";

async function loadData(key) {
  try {
    const r = await window.storage.get(key, true);
    return r ? JSON.parse(r.value) : null;
  } catch { return null; }
}

async function saveData(key, value) {
  try {
    await window.storage.set(key, JSON.stringify(value), true);
  } catch (e) { console.error(e); }
}

// ── Inicializar cupos disponibles ─────────────────────────────────────────────
function initCupos() {
  const cupos = {};
  ACTIVIDADES.forEach(a => {
    cupos[a.id] = {
      primaria:   a.primaria,
      secundaria: a.secundaria,
      inicial:    a.inicial,
    };
  });
  return cupos;
}

// ── Exportar Excel con SheetJS ────────────────────────────────────────────────
async function exportarExcel(inscripciones, cupos) {
  const XLSX = await import("https://cdn.sheetjs.com/xlsx-0.20.0/package/xlsx.mjs");

  // Hoja 1: inscripciones detalladas
  const rows1 = [["#","Nombre","Apellido","Nivel","Grado/Año","Actividad","Fecha Inscripción"]];
  inscripciones.forEach((ins, i) => {
    rows1.push([
      i + 1,
      ins.nombre,
      ins.apellido,
      ins.nivel,
      ins.grado,
      ins.actividad,
      ins.fecha,
    ]);
  });

  // Hoja 2: resumen por actividad
  const rows2 = [["Actividad","Nivel","Inscriptos","Cupo Máx","Disponible"]];
  ACTIVIDADES.forEach(a => {
    NIVELES.forEach(niv => {
      const key = niv.toLowerCase();
      const max = a[key];
      if (max === null || max === undefined) return;
      const inscritos = inscripciones.filter(
        i => i.actividad === a.nombre && i.nivel === niv
      ).length;
      const disponible = (cupos[a.id]?.[key] ?? max);
      rows2.push([a.nombre, niv, inscritos, max, disponible]);
    });
  });

  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows1), "Inscripciones");
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows2), "Resumen Cupos");
  XLSX.writeFile(wb, "inscripciones_actividades.xlsx");
}

// ── Componente Principal ──────────────────────────────────────────────────────
export default function App() {
  const [inscripciones, setInscripciones] = useState([]);
  const [cupos, setCupos] = useState(null);
  const [loading, setLoading] = useState(true);
  const [vista, setVista] = useState("form"); // "form" | "admin"
  const [form, setForm] = useState({
    nombre: "", apellido: "", nivel: "", grado: "", actividad: ""
  });
  const [toast, setToast] = useState(null);
  const [enviado, setEnviado] = useState(false);

  const cerrado = new Date() > FECHA_CIERRE;

  // Cargar datos al iniciar
  useEffect(() => {
    (async () => {
      const savedIns = await loadData(STORAGE_KEY_INSCRIPCIONES);
      const savedCupos = await loadData(STORAGE_KEY_CUPOS);
      setInscripciones(savedIns || []);
      setCupos(savedCupos || initCupos());
      setLoading(false);
    })();
  }, []);

  const showToast = (msg, tipo = "error") => {
    setToast({ msg, tipo });
    setTimeout(() => setToast(null), 4000);
  };

  const handleChange = (field, val) => {
    setForm(prev => ({ ...prev, [field]: val, ...(field === "nivel" ? { actividad: "" } : {}) }));
  };

  const actividadesDisponibles = ACTIVIDADES.filter(a => {
    if (!form.nivel) return false;
    const key = form.nivel.toLowerCase();
    return a[key] !== null && a[key] !== undefined;
  });

  const handleSubmit = async () => {
    if (!form.nombre || !form.apellido || !form.nivel || !form.grado || !form.actividad) {
      showToast("⚠️ Por favor completá todos los campos.", "warn");
      return;
    }
    const act = ACTIVIDADES.find(a => a.nombre === form.actividad);
    const key = form.nivel.toLowerCase();
    const cuposAct = cupos[act.id]?.[key];

    if (cuposAct !== null && cuposAct <= 0) {
      showToast(`❌ Ya no existen cupos disponibles en ${form.actividad} para ${form.nivel}.`, "error");
      return;
    }

    const nuevaIns = {
      ...form,
      fecha: new Date().toLocaleString("es-AR"),
      id: Date.now(),
    };

    const newIns = [...inscripciones, nuevaIns];
    const newCupos = {
      ...cupos,
      [act.id]: {
        ...cupos[act.id],
        [key]: cuposAct - 1,
      },
    };

    await saveData(STORAGE_KEY_INSCRIPCIONES, newIns);
    await saveData(STORAGE_KEY_CUPOS, newCupos);

    setInscripciones(newIns);
    setCupos(newCupos);
    setEnviado(true);
    showToast(`✅ ¡Inscripción exitosa en ${form.actividad}!`, "success");
    setForm({ nombre: "", apellido: "", nivel: "", grado: "", actividad: "" });
  };

  if (loading) return (
    <div style={s.loadWrap}>
      <div style={s.spinner}></div>
      <p style={{ color: "#6C8EBF", marginTop: 16, fontFamily: "Georgia, serif" }}>Cargando...</p>
    </div>
  );

  return (
    <div style={s.root}>
      {/* Fondo decorativo */}
      <div style={s.bgCircle1} />
      <div style={s.bgCircle2} />

      {/* Toast */}
      {toast && (
        <div style={{ ...s.toast, background: toast.tipo === "success" ? "#2D6A4F" : toast.tipo === "warn" ? "#B08D2B" : "#8B1A1A" }}>
          {toast.msg}
        </div>
      )}

      {/* Header */}
      <header style={s.header}>
        <div style={s.schoolBadge}>🏫</div>
        <h1 style={s.title}>Inscripción a Actividades Extracurriculares</h1>
        <p style={s.subtitle}>Ciclo Lectivo 2026 · Cupos limitados</p>
        <div style={s.closingBadge}>
          {cerrado
            ? "🔴 Inscripción cerrada"
            : `⏳ Cierre: ${FECHA_CIERRE.toLocaleDateString("es-AR", { day: "2-digit", month: "long", year: "numeric" })}`}
        </div>
        <div style={s.tabs}>
          <button onClick={() => { setVista("form"); setEnviado(false); }} style={{ ...s.tab, ...(vista === "form" ? s.tabActive : {}) }}>📝 Inscribirse</button>
          <button onClick={() => setVista("admin")} style={{ ...s.tab, ...(vista === "admin" ? s.tabActive : {}) }}>📊 Ver Cupos</button>
        </div>
      </header>

      {/* Formulario */}
      {vista === "form" && (
        <main style={s.card}>
          {cerrado ? (
            <div style={s.cerradoBox}>
              <div style={{ fontSize: 56 }}>🔒</div>
              <h2 style={{ color: "#8B1A1A", fontFamily: "Georgia, serif", marginBottom: 8 }}>Inscripción Cerrada</h2>
              <p style={{ color: "#555" }}>El período de inscripción ha finalizado.</p>
            </div>
          ) : enviado ? (
            <div style={s.cerradoBox}>
              <div style={{ fontSize: 56 }}>🎉</div>
              <h2 style={{ color: "#2D6A4F", fontFamily: "Georgia, serif" }}>¡Inscripción Realizada!</h2>
              <p style={{ color: "#555", marginBottom: 20 }}>Tu lugar está reservado.</p>
              <button onClick={() => setEnviado(false)} style={s.btnPrimary}>Inscribir otro alumno</button>
            </div>
          ) : (
            <>
              <h2 style={s.cardTitle}>Datos del Alumno</h2>

              <div style={s.grid2}>
                <div style={s.field}>
                  <label style={s.label}>Nombre *</label>
                  <input style={s.input} placeholder="Ej: María" value={form.nombre} onChange={e => handleChange("nombre", e.target.value)} />
                </div>
                <div style={s.field}>
                  <label style={s.label}>Apellido *</label>
                  <input style={s.input} placeholder="Ej: González" value={form.apellido} onChange={e => handleChange("apellido", e.target.value)} />
                </div>
              </div>

              <div style={s.grid2}>
                <div style={s.field}>
                  <label style={s.label}>Nivel *</label>
                  <select style={s.select} value={form.nivel} onChange={e => handleChange("nivel", e.target.value)}>
                    <option value="">— Seleccioná —</option>
                    {NIVELES.map(n => <option key={n}>{n}</option>)}
                  </select>
                </div>
                <div style={s.field}>
                  <label style={s.label}>Grado / Año *</label>
                  <input style={s.input} placeholder="Ej: 3° A" value={form.grado} onChange={e => handleChange("grado", e.target.value)} />
                </div>
              </div>

              {form.nivel && (
                <>
                  <h2 style={{ ...s.cardTitle, marginTop: 28 }}>Elegí tu Actividad</h2>
                  <div style={s.actGrid}>
                    {actividadesDisponibles.map(a => {
                      const key = form.nivel.toLowerCase();
                      const disp = cupos[a.id]?.[key] ?? 0;
                      const max = a[key];
                      const pct = max > 0 ? Math.round(((max - disp) / max) * 100) : 100;
                      const sinCupo = disp <= 0;
                      const selected = form.actividad === a.nombre;
                      return (
                        <div
                          key={a.id}
                          onClick={() => !sinCupo && handleChange("actividad", a.nombre)}
                          style={{
                            ...s.actCard,
                            ...(selected ? s.actCardSelected : {}),
                            ...(sinCupo ? s.actCardFull : {}),
                            cursor: sinCupo ? "not-allowed" : "pointer",
                          }}
                        >
                          <div style={s.actName}>{a.nombre}</div>
                          <div style={s.actCupos}>
                            {sinCupo ? "❌ Sin cupos" : `✅ ${disp} cupos disponibles`}
                          </div>
                          {/* Barra de ocupación */}
                          <div style={s.barWrap}>
                            <div style={{ ...s.barFill, width: `${pct}%`, background: pct > 80 ? "#8B1A1A" : pct > 50 ? "#B08D2B" : "#2D6A4F" }} />
                          </div>
                          <div style={s.actPct}>{pct}% ocupado</div>
                        </div>
                      );
                    })}
                  </div>
                </>
              )}

              <button onClick={handleSubmit} style={s.btnPrimary}>
                Confirmar Inscripción →
              </button>
            </>
          )}
        </main>
      )}

      {/* Panel admin */}
      {vista === "admin" && (
        <main style={s.card}>
          <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", flexWrap: "wrap", gap: 12, marginBottom: 24 }}>
            <h2 style={s.cardTitle}>Panel de Cupos y Registros</h2>
            <div style={{ display: "flex", gap: 10 }}>
              <span style={s.badge}>{inscripciones.length} inscripciones</span>
              <button onClick={() => exportarExcel(inscripciones, cupos)} style={s.btnExport}>
                📥 Exportar Excel
              </button>
            </div>
          </div>

          {/* Tabla de cupos */}
          <div style={{ overflowX: "auto", marginBottom: 32 }}>
            <table style={s.table}>
              <thead>
                <tr>
                  <th style={s.th}>Actividad</th>
                  {NIVELES.map(n => <th key={n} style={s.th}>{n}</th>)}
                </tr>
              </thead>
              <tbody>
                {ACTIVIDADES.map((a, i) => (
                  <tr key={a.id} style={{ background: i % 2 === 0 ? "#F8F6F0" : "#fff" }}>
                    <td style={s.td}><strong>{a.nombre}</strong></td>
                    {NIVELES.map(niv => {
                      const key = niv.toLowerCase();
                      const max = a[key];
                      if (max === null || max === undefined) return <td key={niv} style={{ ...s.td, color: "#bbb", textAlign: "center" }}>—</td>;
                      const disp = cupos[a.id]?.[key] ?? max;
                      const pct = max > 0 ? Math.round(((max - disp) / max) * 100) : 100;
                      return (
                        <td key={niv} style={{ ...s.td, textAlign: "center" }}>
                          <span style={{ color: disp <= 0 ? "#8B1A1A" : "#2D6A4F", fontWeight: 700 }}>{disp}</span>
                          <span style={{ color: "#999", fontSize: 12 }}> / {max}</span>
                          <div style={s.barWrap}>
                            <div style={{ ...s.barFill, width: `${pct}%`, background: pct > 80 ? "#8B1A1A" : pct > 50 ? "#B08D2B" : "#2D6A4F" }} />
                          </div>
                        </td>
                      );
                    })}
                  </tr>
                ))}
              </tbody>
            </table>
          </div>

          {/* Lista de inscriptos */}
          <h3 style={{ fontFamily: "Georgia, serif", color: "#3A2A1A", marginBottom: 12 }}>Listado de Inscriptos</h3>
          {inscripciones.length === 0 ? (
            <p style={{ color: "#999", textAlign: "center", padding: 24 }}>Aún no hay inscripciones registradas.</p>
          ) : (
            <div style={{ overflowX: "auto" }}>
              <table style={s.table}>
                <thead>
                  <tr>
                    <th style={s.th}>#</th>
                    <th style={s.th}>Nombre</th>
                    <th style={s.th}>Apellido</th>
                    <th style={s.th}>Nivel</th>
                    <th style={s.th}>Grado</th>
                    <th style={s.th}>Actividad</th>
                    <th style={s.th}>Fecha</th>
                  </tr>
                </thead>
                <tbody>
                  {inscripciones.map((ins, i) => (
                    <tr key={ins.id} style={{ background: i % 2 === 0 ? "#F8F6F0" : "#fff" }}>
                      <td style={{ ...s.td, color: "#999", fontSize: 12 }}>{i + 1}</td>
                      <td style={s.td}>{ins.nombre}</td>
                      <td style={s.td}>{ins.apellido}</td>
                      <td style={s.td}><span style={{ ...s.nivelBadge, background: ins.nivel === "Primaria" ? "#2D5F8A22" : ins.nivel === "Secundaria" ? "#2D6A4F22" : "#8B4A0022" }}>{ins.nivel}</span></td>
                      <td style={s.td}>{ins.grado}</td>
                      <td style={{ ...s.td, fontWeight: 600 }}>{ins.actividad}</td>
                      <td style={{ ...s.td, fontSize: 11, color: "#888" }}>{ins.fecha}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}
        </main>
      )}

      <footer style={s.footer}>
        Formulario válido hasta el {FECHA_CIERRE.toLocaleDateString("es-AR")} · Los cupos son limitados y se asignan por orden de llegada
      </footer>

      <style>{`
        @import url('https://fonts.googleapis.com/css2?family=Playfair+Display:wght@600;700&family=Lato:wght@300;400;700&display=swap');
        * { box-sizing: border-box; margin: 0; padding: 0; }
        @keyframes spin { to { transform: rotate(360deg); } }
        @keyframes slideIn { from { transform: translateY(-20px); opacity: 0; } to { transform: translateY(0); opacity: 1; } }
        @keyframes fadeUp { from { transform: translateY(30px); opacity: 0; } to { transform: translateY(0); opacity: 1; } }
        input:focus, select:focus { outline: none; border-color: #2D5F8A !important; box-shadow: 0 0 0 3px #2D5F8A22; }
      `}</style>
    </div>
  );
}

// ── Estilos ────────────────────────────────────────────────────────────────────
const s = {
  root: { minHeight: "100vh", background: "#F4F0E8", fontFamily: "'Lato', sans-serif", position: "relative", overflow: "hidden", paddingBottom: 60, justifyContent: "center" },
  bgCircle1: { position: "fixed", top: -120, right: -120, width: 400, height: 400, borderRadius: "50%", background: "radial-gradient(circle, #2D5F8A18, transparent)", pointerEvents: "none" },
  bgCircle2: { position: "fixed", bottom: -100, left: -100, width: 350, height: 350, borderRadius: "50%", background: "radial-gradient(circle, #2D6A4F18, transparent)", pointerEvents: "none" },
  loadWrap: { minHeight: "100vh", display: "flex", flexDirection: "column", alignItems: "center", justifyContent: "center", background: "#F4F0E8" },
  spinner: { width: 40, height: 40, border: "4px solid #ddd", borderTopColor: "#2D5F8A", borderRadius: "50%", animation: "spin 0.8s linear infinite" },
  toast: { position: "fixed", top: 20, left: "50%", transform: "translateX(-50%)", color: "#fff", padding: "14px 28px", borderRadius: 12, fontWeight: 700, fontSize: 14, zIndex: 9999, animation: "slideIn 0.3s ease", boxShadow: "0 8px 32px rgba(0,0,0,0.25)", maxWidth: "90vw", textAlign: "center" },
  header: { background: "linear-gradient(135deg, #1A3A5C 0%, #2D5F8A 60%, #1E6B5E 100%)", color: "#fff", padding: "48px 24px 0", textAlign: "center", position: "relative" },
  schoolBadge: { fontSize: 48, marginBottom: 8 },
  title: { fontFamily: "'Playfair Display', Georgia, serif", fontSize: "clamp(22px, 4vw, 36px)", fontWeight: 700, letterSpacing: 0.5, marginBottom: 8 },
  subtitle: { fontSize: 15, opacity: 0.8, marginBottom: 14 },
  closingBadge: { display: "inline-block", background: "rgba(255,255,255,0.15)", border: "1px solid rgba(255,255,255,0.3)", borderRadius: 20, padding: "6px 18px", fontSize: 13, marginBottom: 24 },
  tabs: { display: "flex", justifyContent: "center", gap: 4 },
  tab: { background: "transparent", border: "none", color: "rgba(255,255,255,0.7)", padding: "12px 28px", fontSize: 14, fontWeight: 600, cursor: "pointer", borderBottom: "3px solid transparent", transition: "all 0.2s", fontFamily: "'Lato', sans-serif" },
  tabActive: { color: "#fff", borderBottom: "3px solid #FFD166" },
  card: { maxWidth: 860, margin: "32px auto", background: "#fff", borderRadius: 20, boxShadow: "0 20px 60px rgba(0,0,0,0.1)", padding: "36px 32px", animation: "fadeUp 0.4s ease" },
  cardTitle: { fontFamily: "'Playfair Display', Georgia, serif", fontSize: 22, color: "#1A3A5C", marginBottom: 20 },
  grid2: { display: "grid", gridTemplateColumns: "1fr 1fr", gap: 16, marginBottom: 16 },
  field: { display: "flex", flexDirection: "column", gap: 6 },
  label: { fontSize: 12, fontWeight: 700, color: "#555", textTransform: "uppercase", letterSpacing: 0.8 },
  input: { border: "2px solid #E0D8CC", borderRadius: 10, padding: "12px 14px", fontSize: 15, color: "#333", background: "#FAFAF7", transition: "all 0.2s" },
  select: { border: "2px solid #E0D8CC", borderRadius: 10, padding: "12px 14px", fontSize: 15, color: "#333", background: "#FAFAF7", cursor: "pointer", transition: "all 0.2s" },
  actGrid: { display: "grid", gridTemplateColumns: "repeat(auto-fill, minmax(160px, 1fr))", gap: 14, marginBottom: 28 },
  actCard: { border: "2px solid #E0D8CC", borderRadius: 14, padding: "14px 12px", transition: "all 0.2s", background: "#FAFAF7" },
  actCardSelected: { border: "2px solid #2D5F8A", background: "#EBF2FA", boxShadow: "0 4px 16px #2D5F8A22" },
  actCardFull: { opacity: 0.5, background: "#F5F0F0" },
  actName: { fontWeight: 700, fontSize: 15, color: "#1A3A5C", marginBottom: 4 },
  actCupos: { fontSize: 12, color: "#666", marginBottom: 8 },
  barWrap: { height: 4, background: "#E0D8CC", borderRadius: 2, overflow: "hidden", margin: "4px 0" },
  barFill: { height: "100%", borderRadius: 2, transition: "width 0.5s ease" },
  actPct: { fontSize: 11, color: "#999", marginTop: 2 },
  btnPrimary: { width: "100%", padding: "16px", background: "linear-gradient(135deg, #1A3A5C, #2D5F8A)", color: "#fff", border: "none", borderRadius: 12, fontSize: 16, fontWeight: 700, cursor: "pointer", marginTop: 8, letterSpacing: 0.5, fontFamily: "'Lato', sans-serif" },
  btnExport: { padding: "8px 18px", background: "#2D6A4F", color: "#fff", border: "none", borderRadius: 8, fontSize: 13, fontWeight: 700, cursor: "pointer", fontFamily: "'Lato', sans-serif" },
  cerradoBox: { textAlign: "center", padding: "48px 24px", display: "flex", flexDirection: "column", alignItems: "center", gap: 12 },
  badge: { background: "#1A3A5C", color: "#fff", borderRadius: 20, padding: "6px 14px", fontSize: 13, fontWeight: 700, display: "flex", alignItems: "center" },
  table: { width: "100%", borderCollapse: "collapse", fontSize: 14 },
  th: { background: "#1A3A5C", color: "#fff", padding: "10px 14px", textAlign: "left", fontSize: 12, fontWeight: 700, letterSpacing: 0.5, textTransform: "uppercase" },
  td: { padding: "9px 14px", borderBottom: "1px solid #EEE", color: "#333" },
  nivelBadge: { padding: "3px 10px", borderRadius: 20, fontSize: 12, fontWeight: 700, color: "#333" },
  footer: { textAlign: "center", color: "#999", fontSize: 12, padding: "20px", marginTop: 16 },
};
