const { useEffect, useMemo, useRef, useState } = React;

const DEFAULT_CONFIG = {
  suDefaultCapacity: 1,
  suHeightCapacityOverrides: { "02": 2, "03": 2 },
  estPalletCapacity: 1,
  boxesPerPallet: 20,
  brAisles: ["12", "13", "14", "15"],
  familyMixAllowed: false,
  assignmentPriority: ["same-family", "empty-first", "aisle-order"],
  familyColors: {},
};

const STATUS_COLORS = {
  vacia: "bg-gray-100",
  ocupada: "bg-blue-100",
  simulada: "bg-indigo-200",
  bloqueada: "bg-red-100",
  inhabilitada: "bg-red-200",
};

const parseCode = (code, config) => {
  const m = String(code || "").trim().toUpperCase().match(/^(SU|EST)-(\d{2})-(\d{2})-(\d{2})-(\d{2})$/);
  if (!m) return { valid: false, error: `Formato inválido: ${code}` };
  const [, rawType, aisle, module, column, height] = m;
  const type = rawType === "EST" && config.brAisles.includes(aisle) ? "BR" : rawType;
  return { valid: true, rawType, type, aisle, module, column, height, code: m[0] };
};

const normalizeStatus = (v) => {
  const s = String(v || "vacia").toLowerCase().trim();
  if (["ocupada", "ocupado"].includes(s)) return "ocupada";
  if (["bloqueada", "bloqueado"].includes(s)) return "bloqueada";
  if (["inhabilitada", "inhabilitado"].includes(s)) return "inhabilitada";
  return "vacia";
};

const safeNum = (v, d = 0) => {
  const n = Number(v);
  return Number.isFinite(n) ? n : d;
};

const capacityFor = (loc, config) => {
  if (loc.type === "BR") return 1;
  if (loc.type === "EST") return config.estPalletCapacity;
  if (loc.type === "SU") {
    return config.suHeightCapacityOverrides[loc.height] || config.suDefaultCapacity;
  }
  return 1;
};

const getFamilyColor = (family, config) => {
  if (!family) return "#94a3b8";
  if (config.familyColors[family]) return config.familyColors[family];
  const palette = ["#2563eb", "#14b8a6", "#8b5cf6", "#f59e0b", "#10b981", "#ef4444", "#06b6d4"];
  const idx = family.split("").reduce((a, c) => a + c.charCodeAt(0), 0) % palette.length;
  return palette[idx];
};

function App() {
  const [locations, setLocations] = useState([]);
  const [simulated, setSimulated] = useState([]);
  const [errors, setErrors] = useState([]);
  const [zoom, setZoom] = useState(1);
  const [filters, setFilters] = useState({ type: "ALL", aisle: "ALL", family: "ALL", state: "ALL" });
  const [config, setConfig] = useState(() => {
    const saved = localStorage.getItem("warehouse_config_v1");
    return saved ? { ...DEFAULT_CONFIG, ...JSON.parse(saved) } : DEFAULT_CONFIG;
  });
  const [incoming, setIncoming] = useState({
    family: "FAMILIA_A",
    color: "#2563eb",
    quantity: 20,
    desiredType: "SU",
    priority: "same-family",
    allowBR: false,
    includeAisles: "",
    excludeAisles: "",
    onlyEmpty: true,
  });

  useEffect(() => localStorage.setItem("warehouse_config_v1", JSON.stringify(config)), [config]);

  const allData = useMemo(() => {
    const simMap = new Map(simulated.map((x) => [x.code, x]));
    return locations.map((loc) => {
      const sim = simMap.get(loc.code);
      return sim ? { ...loc, simulatedUnits: sim.simulatedUnits, simFamily: sim.simFamily } : { ...loc, simulatedUnits: 0, simFamily: null };
    });
  }, [locations, simulated]);

  const families = useMemo(() => [...new Set(allData.map((l) => l.family || "Sin familia"))], [allData]);
  const aisles = useMemo(() => [...new Set(allData.map((l) => l.aisle))].sort(), [allData]);

  const filtered = useMemo(() => {
    return allData.filter((l) => {
      const st = l.inhabilitada ? "inhabilitada" : l.bloqueada ? "bloqueada" : (l.currentUnits + l.simulatedUnits > 0 ? "ocupada" : "vacia");
      if (filters.type !== "ALL" && l.type !== filters.type) return false;
      if (filters.aisle !== "ALL" && l.aisle !== filters.aisle) return false;
      if (filters.family !== "ALL" && (l.family || "Sin familia") !== filters.family && (l.simFamily || "Sin familia") !== filters.family) return false;
      if (filters.state !== "ALL" && st !== filters.state) return false;
      return true;
    });
  }, [allData, filters]);

  const grouped = useMemo(() => {
    const map = new Map();
    filtered.forEach((l) => {
      if (!map.has(l.aisle)) map.set(l.aisle, []);
      map.get(l.aisle).push(l);
    });
    return [...map.entries()].sort((a, b) => a[0].localeCompare(b[0]));
  }, [filtered]);

  const kpi = useMemo(() => {
    const total = allData.length;
    let occupiedCurrent = 0, occupiedSim = 0, blocked = 0, disabled = 0, empty = 0;
    allData.forEach((l) => {
      if (l.bloqueada) blocked += 1;
      if (l.inhabilitada) disabled += 1;
      if (l.currentUnits > 0) occupiedCurrent += 1;
      if (l.currentUnits + l.simulatedUnits > 0) occupiedSim += 1;
      if (l.currentUnits + l.simulatedUnits === 0 && !l.bloqueada && !l.inhabilitada) empty += 1;
    });
    const cap = { SU: 0, EST: 0, BR: 0 };
    const used = { SU: 0, EST: 0, BR: 0 };
    allData.forEach((l) => {
      cap[l.type] += l.capacity;
      used[l.type] += l.currentUnits + l.simulatedUnits;
    });
    return {
      total, occupiedCurrent, occupiedSim, empty, blocked: blocked + disabled,
      occCurrentPct: total ? Math.round((occupiedCurrent / total) * 100) : 0,
      occSimPct: total ? Math.round((occupiedSim / total) * 100) : 0,
      cap, used,
    };
  }, [allData]);

  const loadExcel = (file) => {
    const fr = new FileReader();
    fr.onload = (e) => {
      const wb = XLSX.read(e.target.result, { type: "array" });
      const ws = wb.Sheets[wb.SheetNames[0]];
      const rows = XLSX.utils.sheet_to_json(ws, { defval: "" });
      const errs = [];
      const locs = rows.map((r, i) => {
        const codeRaw = r.codigo || r.CODIGO || r.ubicacion || r.UBICACION;
        const p = parseCode(codeRaw, config);
        if (!p.valid) {
          errs.push(`Fila ${i + 2}: ${p.error}`);
          return null;
        }
        const status = normalizeStatus(r.estado || r.ESTADO);
        const family = String(r.familia || r.FAMILIA || "").trim() || null;
        const currentUnits = safeNum(r.ocupacion || r.OCUPACION || (status === "ocupada" ? 1 : 0));
        const bloqueada = status === "bloqueada";
        const inhabilitada = status === "inhabilitada";
        const capacity = safeNum(r.capacidad || r.CAPACIDAD, capacityFor(p, config));
        return { ...p, family, currentUnits, bloqueada, inhabilitada, capacity };
      }).filter(Boolean);
      setErrors(errs);
      setLocations(locs);
      setSimulated([]);
    };
    fr.readAsArrayBuffer(file);
  };

  const toggleBlock = (code) => {
    setLocations((prev) => prev.map((l) => l.code === code ? { ...l, bloqueada: !l.bloqueada } : l));
  };

  const assignSimulation = () => {
    const qty = safeNum(incoming.quantity, 0);
    if (!qty || qty <= 0) return;

    const includeSet = new Set(incoming.includeAisles.split(",").map((x) => x.trim()).filter(Boolean));
    const excludeSet = new Set(incoming.excludeAisles.split(",").map((x) => x.trim()).filter(Boolean));

    const pool = allData.filter((l) => {
      if (l.inhabilitada || l.bloqueada) return false;
      if (l.type !== incoming.desiredType && !(incoming.allowBR && l.type === "BR")) return false;
      if (includeSet.size && !includeSet.has(l.aisle)) return false;
      if (excludeSet.has(l.aisle)) return false;
      if (incoming.onlyEmpty && l.currentUnits + l.simulatedUnits > 0) return false;
      if (!config.familyMixAllowed && l.currentUnits + l.simulatedUnits > 0) {
        const fam = l.simFamily || l.family;
        if (fam && fam !== incoming.family) return false;
      }
      return l.currentUnits + l.simulatedUnits < l.capacity;
    });

    const sorted = pool.sort((a, b) => {
      const aSame = (a.simFamily || a.family) === incoming.family ? 1 : 0;
      const bSame = (b.simFamily || b.family) === incoming.family ? 1 : 0;
      if (incoming.priority === "same-family" && aSame !== bSame) return bSame - aSame;
      const aFree = a.currentUnits + a.simulatedUnits === 0 ? 1 : 0;
      const bFree = b.currentUnits + b.simulatedUnits === 0 ? 1 : 0;
      if (aFree !== bFree) return bFree - aFree;
      return a.aisle.localeCompare(b.aisle) || a.module.localeCompare(b.module) || a.column.localeCompare(b.column) || a.height.localeCompare(b.height);
    });

    let remaining = qty;
    const simMap = new Map(simulated.map((s) => [s.code, { ...s }]));
    sorted.forEach((l) => {
      if (remaining <= 0) return;
      const already = l.simulatedUnits;
      const available = l.capacity - l.currentUnits - already;
      if (available <= 0) return;
      const assign = Math.min(available, remaining);
      remaining -= assign;
      const prev = simMap.get(l.code) || { code: l.code, simulatedUnits: 0, simFamily: incoming.family };
      prev.simulatedUnits += assign;
      prev.simFamily = incoming.family;
      simMap.set(l.code, prev);
    });

    setSimulated([...simMap.values()]);
    if (remaining > 0) {
      alert(`No se pudo ubicar toda la mercancía. Pendiente: ${remaining}`);
    }
  };

  useEffect(() => {
    const el = document.getElementById("chart-1");
    if (!el) return;
    const byFamily = {};
    allData.forEach((l) => {
      const fam = l.simFamily || l.family || "Sin familia";
      byFamily[fam] = (byFamily[fam] || 0) + l.currentUnits + l.simulatedUnits;
    });
    const chart = new Chart(el, {
      type: "bar",
      data: {
        labels: Object.keys(byFamily),
        datasets: [{ label: "Ocupación por familia", data: Object.values(byFamily), backgroundColor: Object.keys(byFamily).map((f) => getFamilyColor(f, config)) }],
      },
      options: { responsive: true, plugins: { legend: { display: false } } },
    });
    return () => chart.destroy();
  }, [allData]);

  const exportSimulation = () => {
    const rows = allData.map((l) => ({
      codigo: l.code, tipo: l.type, pasillo: l.aisle, modulo: l.module, columna: l.column, altura: l.height,
      familia_actual: l.family || "", familia_simulada: l.simFamily || "",
      capacidad: l.capacity, ocupacion_actual: l.currentUnits, ocupacion_simulada: l.simulatedUnits,
      bloqueada: l.bloqueada ? "SI" : "NO", inhabilitada: l.inhabilitada ? "SI" : "NO",
    }));
    const ws = XLSX.utils.json_to_sheet(rows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "simulacion");
    XLSX.writeFile(wb, "resultado_simulacion.xlsx");
  };

  const exportPDF = async () => {
    const target = document.getElementById("map-section");
    const canvas = await html2canvas(target, { scale: 2 });
    const img = canvas.toDataURL("image/png");
    const pdf = new jspdf.jsPDF({ orientation: "landscape" });
    const w = pdf.internal.pageSize.getWidth();
    const h = (canvas.height * w) / canvas.width;
    pdf.addImage(img, "PNG", 5, 5, w - 10, Math.min(h, pdf.internal.pageSize.getHeight() - 10));
    pdf.save("mapa_almacen.pdf");
  };

  return (
    <div className="min-h-screen p-4 text-slate-800">
      <header className="bg-blue-700 text-white rounded-xl p-4 mb-4 shadow">
        <h1 className="text-2xl font-bold">Simulador de Ocupación de Ubicaciones en Almacén</h1>
        <p className="opacity-90">Carga Excel, simula entrada de mercancía y analiza KPIs en tiempo real.</p>
      </header>

      <section className="grid lg:grid-cols-4 gap-3 mb-4">
        {[
          ["Total ubicaciones", kpi.total], ["Ocupadas actuales", kpi.occupiedCurrent], ["Ocupadas simuladas", kpi.occupiedSim],
          ["Vacías", kpi.empty], ["Bloqueadas/Inhabilitadas", kpi.blocked], ["% ocupación actual", `${kpi.occCurrentPct}%`],
          ["% ocupación simulada", `${kpi.occSimPct}%`], ["Cap. libre SU", kpi.cap.SU - kpi.used.SU],
        ].map(([t, v]) => (
          <div key={t} className="bg-white rounded-xl border p-3 shadow-sm"><div className="text-sm text-slate-500">{t}</div><div className="text-2xl font-semibold">{v}</div></div>
        ))}
      </section>

      <section className="grid lg:grid-cols-3 gap-4 mb-4">
        <div className="bg-white rounded-xl border p-4">
          <h2 className="font-semibold mb-2">1) Carga de datos (Excel)</h2>
          <input type="file" accept=".xlsx,.xls" onChange={(e) => e.target.files[0] && loadExcel(e.target.files[0])} />
          <p className="text-xs mt-2">Columnas recomendadas: codigo, estado, familia, ocupacion, capacidad.</p>
          {errors.length > 0 && <div className="text-red-600 text-xs mt-2 max-h-20 overflow-auto">{errors.map((e) => <div key={e}>{e}</div>)}</div>}
        </div>

        <div className="bg-white rounded-xl border p-4">
          <h2 className="font-semibold mb-2">3) Simulación de llegada</h2>
          <div className="grid grid-cols-2 gap-2 text-sm">
            <input className="border rounded p-1" value={incoming.family} onChange={(e) => setIncoming({ ...incoming, family: e.target.value })} placeholder="Familia" />
            <input className="border rounded p-1" type="color" value={incoming.color} onChange={(e) => setIncoming({ ...incoming, color: e.target.value })} />
            <input className="border rounded p-1" type="number" value={incoming.quantity} onChange={(e) => setIncoming({ ...incoming, quantity: e.target.value })} placeholder="Cantidad" />
            <select className="border rounded p-1" value={incoming.desiredType} onChange={(e) => setIncoming({ ...incoming, desiredType: e.target.value })}><option>SU</option><option>EST</option><option>BR</option></select>
            <input className="border rounded p-1" value={incoming.includeAisles} onChange={(e) => setIncoming({ ...incoming, includeAisles: e.target.value })} placeholder="Pasillos permitidos 01,02" />
            <input className="border rounded p-1" value={incoming.excludeAisles} onChange={(e) => setIncoming({ ...incoming, excludeAisles: e.target.value })} placeholder="Pasillos excluidos" />
          </div>
          <div className="flex gap-4 mt-2 text-sm">
            <label><input type="checkbox" checked={incoming.allowBR} onChange={(e) => setIncoming({ ...incoming, allowBR: e.target.checked })} /> Usar BR</label>
            <label><input type="checkbox" checked={incoming.onlyEmpty} onChange={(e) => setIncoming({ ...incoming, onlyEmpty: e.target.checked })} /> Solo vacías</label>
          </div>
          <button className="mt-3 bg-blue-600 text-white px-3 py-2 rounded" onClick={assignSimulation}>Ejecutar simulación</button>
        </div>

        <div className="bg-white rounded-xl border p-4">
          <h2 className="font-semibold mb-2">10) Configuración</h2>
          <div className="grid grid-cols-2 gap-2 text-sm">
            <label>Cap. SU<input className="border rounded p-1 w-full" type="number" value={config.suDefaultCapacity} onChange={(e) => setConfig({ ...config, suDefaultCapacity: safeNum(e.target.value, 1) })} /></label>
            <label>Cajas/palet<input className="border rounded p-1 w-full" type="number" value={config.boxesPerPallet} onChange={(e) => setConfig({ ...config, boxesPerPallet: safeNum(e.target.value, 20) })} /></label>
            <label>Pasillos BR<input className="border rounded p-1 w-full" value={config.brAisles.join(",")} onChange={(e) => setConfig({ ...config, brAisles: e.target.value.split(",").map((x) => x.trim()).filter(Boolean) })} /></label>
            <label>Mezcla familias<input type="checkbox" checked={config.familyMixAllowed} onChange={(e) => setConfig({ ...config, familyMixAllowed: e.target.checked })} /></label>
          </div>
          <button className="mt-2 bg-slate-700 text-white px-3 py-2 rounded" onClick={() => localStorage.setItem("warehouse_config_v1", JSON.stringify(config))}>Guardar config</button>
        </div>
      </section>

      <section className="bg-white rounded-xl border p-4 mb-4">
        <div className="flex flex-wrap gap-2 items-end">
          <div><label className="text-xs">Tipo</label><select className="border rounded p-1 block" value={filters.type} onChange={(e) => setFilters({ ...filters, type: e.target.value })}><option value="ALL">Todos</option><option>SU</option><option>EST</option><option>BR</option></select></div>
          <div><label className="text-xs">Pasillo</label><select className="border rounded p-1 block" value={filters.aisle} onChange={(e) => setFilters({ ...filters, aisle: e.target.value })}><option value="ALL">Todos</option>{aisles.map((a) => <option key={a}>{a}</option>)}</select></div>
          <div><label className="text-xs">Familia</label><select className="border rounded p-1 block" value={filters.family} onChange={(e) => setFilters({ ...filters, family: e.target.value })}><option value="ALL">Todas</option>{families.map((f) => <option key={f}>{f}</option>)}</select></div>
          <div><label className="text-xs">Estado</label><select className="border rounded p-1 block" value={filters.state} onChange={(e) => setFilters({ ...filters, state: e.target.value })}><option value="ALL">Todos</option><option value="vacia">Vacías</option><option value="ocupada">Ocupadas</option><option value="bloqueada">Bloqueadas</option><option value="inhabilitada">Inhabilitadas</option></select></div>
          <div><label className="text-xs">Zoom</label><input className="block" type="range" min="0.5" max="2" step="0.1" value={zoom} onChange={(e) => setZoom(Number(e.target.value))} /></div>
          <button className="bg-emerald-600 text-white px-3 py-2 rounded" onClick={exportSimulation}>Exportar Excel</button>
          <button className="bg-amber-500 text-white px-3 py-2 rounded" onClick={exportPDF}>Exportar PDF mapa</button>
        </div>
      </section>

      <section id="map-section" className="bg-white rounded-xl border p-4 mb-4 overflow-auto">
        <h2 className="font-semibold mb-2">2) Mapa de almacén</h2>
        <div className="zoom-grid" style={{ transform: `scale(${zoom})` }}>
          {grouped.map(([aisle, rows]) => {
            const heights = [...new Set(rows.map((r) => r.height))].sort((a, b) => Number(b) - Number(a));
            const cols = [...new Set(rows.map((r) => `${r.module}-${r.column}`))].sort();
            const map = new Map(rows.map((r) => [`${r.height}-${r.module}-${r.column}`, r]));
            return (
              <div key={aisle} className="mb-6 border rounded p-2">
                <h3 className="bg-blue-50 px-2 py-1 rounded font-semibold">Pasillo {aisle}</h3>
                <table className="text-xs border-collapse mt-2">
                  <thead>
                    <tr>
                      <th className="border p-1 bg-slate-50">Altura\\Mód-Col</th>
                      {cols.map((c) => <th key={c} className="border p-1 bg-slate-50">{c}</th>)}
                    </tr>
                  </thead>
                  <tbody>
                    {heights.map((h) => (
                      <tr key={h}>
                        <td className="border p-1 font-semibold bg-slate-50">{h}</td>
                        {cols.map((c) => {
                          const [m, col] = c.split("-");
                          const l = map.get(`${h}-${m}-${col}`);
                          if (!l) return <td key={c} className="border p-1 w-14 h-10 bg-slate-50" />;
                          const totalOcc = l.currentUnits + l.simulatedUnits;
                          const fam = l.simFamily || l.family;
                          const bg = l.bloqueada || l.inhabilitada ? "#fecaca" : totalOcc ? getFamilyColor(fam, config) : "#f8fafc";
                          return (
                            <td
                              key={c}
                              className={`border p-1 w-14 h-10 cursor-pointer ${l.bloqueada || l.inhabilitada ? "blocked-cell" : ""}`}
                              style={{ background: bg }}
                              title={`${l.code}\nTipo:${l.type} Pasillo:${l.aisle} M:${l.module} C:${l.column} H:${l.height}\nFamilia:${fam || "-"}\nEstado:${l.bloqueada ? "bloqueada" : l.inhabilitada ? "inhabilitada" : "activa"}\nCap:${l.capacity} Actual:${l.currentUnits} Sim:${l.simulatedUnits}`}
                              onDoubleClick={() => toggleBlock(l.code)}
                            >
                              <div className="text-[10px] leading-tight">{l.currentUnits}/{l.capacity}</div>
                              {l.simulatedUnits > 0 && <div className="text-[10px] font-semibold">+{l.simulatedUnits}</div>}
                            </td>
                          );
                        })}
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            );
          })}
        </div>
      </section>

      <section className="bg-white rounded-xl border p-4 mb-6">
        <h2 className="font-semibold mb-2">6) Gráficos</h2>
        <canvas id="chart-1" height="100"></canvas>
      </section>

      <footer className="text-xs text-slate-500">Tip: doble clic sobre una celda para bloquear/desbloquear ubicación.</footer>
    </div>
  );
}

ReactDOM.createRoot(document.getElementById("root")).render(<App />);
