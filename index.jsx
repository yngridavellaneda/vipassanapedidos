import { useState, useMemo, useCallback } from "react";
import * as XLSX from "xlsx";

// ─────────────────────────────────────────────────────────────────
// REFERENCIA BASE: Curso 30 · 80 personas (aprox)
// cantP1 = cantidad para días 0-5 · cantP2 = cantidad para días 6-10
// ─────────────────────────────────────────────────────────────────
const PERSONAS_BASE = 80;

const CATALOGO = [
  // FRUTAS
  { id:"mandarina",      nombre:"Mandarina",              unidad:"un.",    cat:"Fruta",      cantP1:90,    cantP2:120  },
  { id:"manzana",        nombre:"Manzana",                unidad:"un.",    cat:"Fruta",      cantP1:150,   cantP2:100  },
  { id:"pera",           nombre:"Pera",                   unidad:"un.",    cat:"Fruta",      cantP1:50,    cantP2:50   },
  { id:"durazno",        nombre:"Durazno",                unidad:"un.",    cat:"Fruta",      cantP1:50,    cantP2:50   },
  { id:"naranja",        nombre:"Naranja",                unidad:"un.",    cat:"Fruta",      cantP1:15,    cantP2:0    },
  { id:"papaya",         nombre:"Papaya",                 unidad:"un.",    cat:"Fruta",      cantP1:0,     cantP2:6    },
  { id:"pina",           nombre:"Piña",                   unidad:"un.",    cat:"Fruta",      cantP1:0,     cantP2:9    },
  { id:"platano_seda",   nombre:"Plátano seda",           unidad:"un.",    cat:"Fruta",      cantP1:150,   cantP2:150  },
  { id:"melon",          nombre:"Melón",                  unidad:"un.",    cat:"Fruta",      cantP1:6,     cantP2:0    },
  { id:"sandia",         nombre:"Sandía (~6 kg)",         unidad:"un.",    cat:"Fruta",      cantP1:2,     cantP2:0    },
  { id:"membrillo",      nombre:"Membrillo",              unidad:"kg",     cat:"Fruta",      cantP1:0,     cantP2:1.2  },
  // VERDURAS
  { id:"ajo",            nombre:"Ajo pelado entero",      unidad:"kg",     cat:"Verdura",    cantP1:0.57,  cantP2:0.57 },
  { id:"albahaca",       nombre:"Albahaca",               unidad:"kg",     cat:"Verdura",    cantP1:0.3,   cantP2:0.25 },
  { id:"apio",           nombre:"Apio",                   unidad:"kg",     cat:"Verdura",    cantP1:2.15,  cantP2:4    },
  { id:"arverjas",       nombre:"Arverjas frescas",       unidad:"kg",     cat:"Verdura",    cantP1:0,     cantP2:2    },
  { id:"beterraga",      nombre:"Beterraga",              unidad:"kg",     cat:"Verdura",    cantP1:3,     cantP2:0    },
  { id:"brocoli",        nombre:"Brócoli",                unidad:"kg",     cat:"Verdura",    cantP1:5.5,   cantP2:5.5  },
  { id:"camote",         nombre:"Camote amarillo",        unidad:"kg",     cat:"Verdura",    cantP1:10,    cantP2:0    },
  { id:"cebolla",        nombre:"Cebolla",                unidad:"kg",     cat:"Verdura",    cantP1:8.1,   cantP2:7.5  },
  { id:"cebolla_china",  nombre:"Cebolla china",          unidad:"kg",     cat:"Verdura",    cantP1:0,     cantP2:1    },
  { id:"choclo",         nombre:"Choclo",                 unidad:"un.",    cat:"Verdura",    cantP1:26,    cantP2:0    },
  { id:"culantro",       nombre:"Culantro",               unidad:"kg",     cat:"Verdura",    cantP1:0.1,   cantP2:0.1  },
  { id:"espinaca",       nombre:"Espinaca",               unidad:"kg",     cat:"Verdura",    cantP1:2.4,   cantP2:1.7  },
  { id:"habas",          nombre:"Habas verdes",           unidad:"kg",     cat:"Verdura",    cantP1:3.7,   cantP2:0    },
  { id:"huacatay",       nombre:"Huacatay",               unidad:"kg",     cat:"Verdura",    cantP1:0.15,  cantP2:0    },
  { id:"kion",           nombre:"Kion",                   unidad:"kg",     cat:"Verdura",    cantP1:0,     cantP2:0.25 },
  { id:"lechuga_am",     nombre:"Lechuga americana",      unidad:"un.",    cat:"Verdura",    cantP1:8,     cantP2:8    },
  { id:"lechuga_org",    nombre:"Lechuga orgánica",       unidad:"un.",    cat:"Verdura",    cantP1:8,     cantP2:8    },
  { id:"limon",          nombre:"Limón",                  unidad:"kg",     cat:"Verdura",    cantP1:4,     cantP2:2    },
  { id:"nabo",           nombre:"Nabo",                   unidad:"kg",     cat:"Verdura",    cantP1:0.8,   cantP2:0.82 },
  { id:"palta",          nombre:"Palta",                  unidad:"un.",    cat:"Verdura",    cantP1:20,    cantP2:20   },
  { id:"papa_blanca",    nombre:"Papa blanca",            unidad:"kg",     cat:"Verdura",    cantP1:3.6,   cantP2:9    },
  { id:"papa_amarilla",  nombre:"Papa amarilla",          unidad:"kg",     cat:"Verdura",    cantP1:1.1,   cantP2:0    },
  { id:"pepino",         nombre:"Pepino",                 unidad:"kg",     cat:"Verdura",    cantP1:6,     cantP2:5    },
  { id:"perejil",        nombre:"Perejil",                unidad:"atado",  cat:"Verdura",    cantP1:0.1,   cantP2:0.3  },
  { id:"pimiento",       nombre:"Pimiento",               unidad:"un.",    cat:"Verdura",    cantP1:18,    cantP2:19   },
  { id:"poro",           nombre:"Poro",                   unidad:"un.",    cat:"Verdura",    cantP1:6.5,   cantP2:7    },
  { id:"tomate",         nombre:"Tomate",                 unidad:"kg",     cat:"Verdura",    cantP1:11,    cantP2:14.5 },
  { id:"vainita",        nombre:"Vainita",                unidad:"kg",     cat:"Verdura",    cantP1:3,     cantP2:0    },
  { id:"zanahoria",      nombre:"Zanahoria",              unidad:"kg",     cat:"Verdura",    cantP1:10.6,  cantP2:8.5  },
  { id:"zapallo",        nombre:"Zapallo",                unidad:"kg",     cat:"Verdura",    cantP1:14.25, cantP2:3.25 },
  { id:"zuquini",        nombre:"Zuquini",                unidad:"kg",     cat:"Verdura",    cantP1:0,     cantP2:11.8 },
  // LÁCTEOS
  { id:"mantequilla",    nombre:"Mantequilla Gloria 390g",unidad:"un.",    cat:"Lácteo",     cantP1:13,    cantP2:6    },
  { id:"queso",          nombre:"Queso fresco",           unidad:"kg",     cat:"Lácteo",     cantP1:9.1,   cantP2:6    },
  // ABARROTES / SECOS
  { id:"ac_oliva",       nombre:"Aceite de oliva (1 lt)", unidad:"botella",cat:"Secos",      cantP1:0.75,  cantP2:0.6  },
  { id:"ac_vegetal",     nombre:"Aceite vegetal (900 ml)",unidad:"botella",cat:"Secos",      cantP1:0.625, cantP2:0.74 },
  { id:"aceituna",       nombre:"Aceituna negra s/pepa",  unidad:"kg",     cat:"Secos",      cantP1:7.25,  cantP2:3    },
  { id:"alpiste",        nombre:"Alpiste para humanos",   unidad:"kg",     cat:"Secos",      cantP1:1,     cantP2:2.4  },
  { id:"arroz_bl",       nombre:"Arroz blanco",           unidad:"kg",     cat:"Secos",      cantP1:2.8,   cantP2:11   },
  { id:"arroz_int",      nombre:"Arroz integral",         unidad:"kg",     cat:"Secos",      cantP1:5.6,   cantP2:0    },
  { id:"avena",          nombre:"Avena integral",         unidad:"kg",     cat:"Secos",      cantP1:10.9,  cantP2:10   },
  { id:"azucar_bl",      nombre:"Azúcar blanca",          unidad:"kg",     cat:"Secos",      cantP1:2,     cantP2:2    },
  { id:"azucar_rub",     nombre:"Azúcar rubia",           unidad:"kg",     cat:"Secos",      cantP1:3,     cantP2:2.5  },
  { id:"cafe_ceb",       nombre:"Café de cebada (lata)",  unidad:"lata",   cat:"Secos",      cantP1:2,     cantP2:2    },
  { id:"chancaca",       nombre:"Chancaca (paq 6 tapas)", unidad:"paq.",   cat:"Secos",      cantP1:6,     cantP2:4    },
  { id:"coco",           nombre:"Coco rayado",            unidad:"kg",     cat:"Secos",      cantP1:0.7,   cantP2:0.8  },
  { id:"emoliente",      nombre:"Emoliente (paquete)",    unidad:"paq.",   cat:"Secos",      cantP1:4,     cantP2:4    },
  { id:"frijol",         nombre:"Frijol negro",           unidad:"kg",     cat:"Secos",      cantP1:5,     cantP2:0    },
  { id:"garbanzo",       nombre:"Garbanzo",               unidad:"kg",     cat:"Secos",      cantP1:5,     cantP2:0    },
  { id:"harina_camote",  nombre:"Harina de camote",       unidad:"kg",     cat:"Secos",      cantP1:0,     cantP2:0.7  },
  { id:"higo",           nombre:"Higo seco",              unidad:"kg",     cat:"Secos",      cantP1:1.3,   cantP2:0.7  },
  { id:"hongos",         nombre:"Hongos secos",           unidad:"kg",     cat:"Secos",      cantP1:0,     cantP2:0.3  },
  { id:"laurel",         nombre:"Laurel hoja",            unidad:"kg",     cat:"Secos",      cantP1:0,     cantP2:0.03 },
  { id:"lenteja",        nombre:"Lenteja bebé",           unidad:"kg",     cat:"Secos",      cantP1:0,     cantP2:5.75 },
  { id:"linaza",         nombre:"Linaza",                 unidad:"kg",     cat:"Secos",      cantP1:1.55,  cantP2:0.85 },
  { id:"maicena",        nombre:"Maicena",                unidad:"kg",     cat:"Secos",      cantP1:0,     cantP2:1    },
  { id:"maiz_mor",       nombre:"Maíz morado",            unidad:"kg",     cat:"Secos",      cantP1:0,     cantP2:3.5  },
  { id:"mermelada",      nombre:"Mermelada (frasco 1 kg)",unidad:"frasco", cat:"Secos",      cantP1:6,     cantP2:0    },
  { id:"nueces",         nombre:"Nueces de temporada",    unidad:"kg",     cat:"Secos",      cantP1:0.6,   cantP2:0.25 },
  { id:"oregano",        nombre:"Orégano seco",           unidad:"kg",     cat:"Secos",      cantP1:0.1,   cantP2:0.2  },
  { id:"pasas",          nombre:"Pasas de uva",           unidad:"kg",     cat:"Secos",      cantP1:2.2,   cantP2:2.2  },
  { id:"pasta",          nombre:"Pasta tornillo",         unidad:"kg",     cat:"Secos",      cantP1:3.8,   cantP2:5.5  },
  { id:"quinua",         nombre:"Quinua",                 unidad:"kg",     cat:"Secos",      cantP1:7.3,   cantP2:3.8  },
  { id:"sal",            nombre:"Sal",                    unidad:"kg",     cat:"Secos",      cantP1:2.03,  cantP2:0.12 },
  { id:"salsa_tom",      nombre:"Salsa de tomate",        unidad:"kg",     cat:"Secos",      cantP1:1.8,   cantP2:2.25 },
  { id:"semilla_gir",    nombre:"Semilla de girasol",     unidad:"kg",     cat:"Secos",      cantP1:2,     cantP2:2    },
  { id:"ajonjoli",       nombre:"Semilla de ajonjolí",    unidad:"kg",     cat:"Secos",      cantP1:1,     cantP2:0.8  },
  { id:"sillao",         nombre:"Sillao",                 unidad:"lt.",    cat:"Secos",      cantP1:0,     cantP2:0.85 },
  { id:"soya",           nombre:"Soya deshidratada",      unidad:"kg",     cat:"Secos",      cantP1:1.5,   cantP2:1.5  },
  { id:"vinagre_manz",   nombre:"Vinagre de manzana",     unidad:"lt.",    cat:"Secos",      cantP1:1,     cantP2:0    },
  { id:"vinagre_rojo",   nombre:"Vinagre rojo",           unidad:"lt.",    cat:"Secos",      cantP1:1,     cantP2:0    },
  { id:"curcuma",        nombre:"Cúrcuma en polvo",       unidad:"kg",     cat:"Secos",      cantP1:0,     cantP2:0.05 },
  { id:"pimienta",       nombre:"Pimienta negra molida",  unidad:"kg",     cat:"Secos",      cantP1:0,     cantP2:0.01 },
  { id:"romero",         nombre:"Romero seco molido",     unidad:"kg",     cat:"Secos",      cantP1:0,     cantP2:0.02 },
  { id:"comino",         nombre:"Comino molido",          unidad:"kg",     cat:"Secos",      cantP1:0.02,  cantP2:0    },
  // HIERBAS
  { id:"muna",           nombre:"Muña",                   unidad:"manojo", cat:"Hierbas",    cantP1:0.5,   cantP2:0    },
  { id:"anis",           nombre:"Anís",                   unidad:"manojo", cat:"Hierbas",    cantP1:0.5,   cantP2:0    },
  { id:"menta",          nombre:"Menta",                  unidad:"manojo", cat:"Hierbas",    cantP1:0.5,   cantP2:0    },
  { id:"h_luisa",        nombre:"Hierba Luisa",           unidad:"manojo", cat:"Hierbas",    cantP1:0.5,   cantP2:0    },
  { id:"manzanilla",     nombre:"Manzanilla",             unidad:"manojo", cat:"Hierbas",    cantP1:0.5,   cantP2:0    },
  { id:"ruda",           nombre:"Ruda",                   unidad:"manojo", cat:"Hierbas",    cantP1:1,     cantP2:0    },
  // LIMPIEZA
  { id:"bicarb",         nombre:"Bicarbonato de sodio",   unidad:"kg",     cat:"Limpieza",   cantP1:5,     cantP2:0,   escala:false },
  { id:"desengras",      nombre:"Desengrasante",          unidad:"lt.",    cat:"Limpieza",   cantP1:2,     cantP2:0,   escala:false },
  { id:"detergente",     nombre:"Detergente en polvo",    unidad:"kg",     cat:"Limpieza",   cantP1:3,     cantP2:0,   escala:false },
  { id:"esponja",        nombre:"Esponja verde",          unidad:"un.",    cat:"Limpieza",   cantP1:6,     cantP2:0,   escala:false },
  { id:"guantes",        nombre:"Guantes (par)",          unidad:"par",    cat:"Limpieza",   cantP1:8,     cantP2:0,   escala:false },
  { id:"jabon_ropa",     nombre:"Jabón para ropa",        unidad:"barra",  cat:"Limpieza",   cantP1:3,     cantP2:0,   escala:false },
  { id:"lava_vajilla",   nombre:"Lava vajilla (Ayudín)",  unidad:"lt.",    cat:"Limpieza",   cantP1:6.8,   cantP2:0,   escala:false },
  { id:"lavamanos",      nombre:"Lavamanos",              unidad:"lt.",    cat:"Limpieza",   cantP1:7,     cantP2:0,   escala:false },
  { id:"lejia",          nombre:"Lejía",                  unidad:"lt.",    cat:"Limpieza",   cantP1:18,    cantP2:0,   escala:false },
  { id:"limpia_todo",    nombre:"Limpia todo / desinfect.",unidad:"lt.",   cat:"Limpieza",   cantP1:6.8,   cantP2:0,   escala:false },
  { id:"pano_am",        nombre:"Paño amarillo",          unidad:"un.",    cat:"Limpieza",   cantP1:3,     cantP2:0,   escala:false },
  { id:"servilletas",    nombre:"Servilletas (paq. x500)",unidad:"paq.",   cat:"Limpieza",   cantP1:1.5,   cantP2:0,   escala:false },
  { id:"vin_bl",         nombre:"Vinagre blanco",         unidad:"lt.",    cat:"Limpieza",   cantP1:10,    cantP2:0,   escala:false },
  // ASEO PERSONAL
  { id:"cepillo",        nombre:"Cepillo dental",         unidad:"un.",    cat:"Aseo",       cantP1:4,     cantP2:0,   escala:false },
  { id:"desodorante",    nombre:"Desodorante",            unidad:"un.",    cat:"Aseo",       cantP1:10,    cantP2:0,   escala:false },
  { id:"jabon_toc",      nombre:"Jabón de tocador",       unidad:"un.",    cat:"Aseo",       cantP1:7,     cantP2:0,   escala:false },
  { id:"papel_hig",      nombre:"Papel higiénico Noble",  unidad:"rollo",  cat:"Aseo",       cantP1:18,    cantP2:0,   escala:false },
  { id:"pasta_d",        nombre:"Pasta de dientes",       unidad:"un.",    cat:"Aseo",       cantP1:8,     cantP2:0,   escala:false },
  { id:"repelente",      nombre:"Repelente",              unidad:"un.",    cat:"Aseo",       cantP1:3,     cantP2:0,   escala:false },
  { id:"shampoo",        nombre:"Sachet shampoo",         unidad:"un.",    cat:"Aseo",       cantP1:18,    cantP2:0,   escala:false },
  { id:"toallas_hig",    nombre:"Toallas higiénicas (x10)",unidad:"paq.", cat:"Aseo",       cantP1:35,    cantP2:0,   escala:false },
];

const UNIDADES = [
  "un.", "kg", "lt.", "botella", "paquete", "paq.", "rollo",
  "barra", "par", "manojo", "atado", "frasco", "lata", "sobre",
  "caja", "bolsa", "tarro", "galón",
];

const CAT_CFG = {
  Fruta:    { emoji:"🍎", color:"#c85a1a", bg:"#fff5ef", label:"Frutas" },
  Verdura:  { emoji:"🥦", color:"#2d8a50", bg:"#eef8f2", label:"Verduras" },
  Lácteo:   { emoji:"🧀", color:"#b8860b", bg:"#fdf8ec", label:"Lácteos" },
  Secos:    { emoji:"🌾", color:"#7a4f2a", bg:"#faf3ec", label:"Abarrotes / Secos" },
  Hierbas:  { emoji:"🌿", color:"#4a7a2a", bg:"#eef6e8", label:"Hierbas" },
  Limpieza: { emoji:"🧹", color:"#1a65a8", bg:"#edf4fc", label:"Limpieza" },
  Aseo:     { emoji:"🪥", color:"#7a3a9a", bg:"#f5eefb", label:"Aseo Personal" },
};

const redondear = (n, esEntero) => {
  if (esEntero) return Math.ceil(n);
  return Math.round(n * 100) / 100;
};

const fmt = (n) => {
  if (n === 0) return "–";
  return Number.isInteger(n) ? String(n) : n.toFixed(2).replace(/\.?0+$/, "");
};

// ─── Genera Excel y descarga ──────────────────────────────────────
function descargarExcel(items, pedidoNum, nombreCurso) {
  const catOrder = ["Fruta","Verdura","Lácteo","Secos","Hierbas","Limpieza","Aseo"];

  // Encabezado
  const rows = [
    [`PEDIDO ${pedidoNum} — ${nombreCurso || "Curso Vipassana"}`],
    [`Días: ${pedidoNum === 1 ? "0 al 5" : "6 al 10"}`],
    [],
    ["Producto", "Categoría", "Cantidad", "Unidad"],
  ];

  catOrder.forEach(cat => {
    const catItems = items.filter(i => i.cat === cat && i.cant > 0);
    if (!catItems.length) return;
    rows.push([`── ${CAT_CFG[cat]?.label || cat} ──`, "", "", ""]);
    catItems.forEach(i => rows.push([i.nombre, CAT_CFG[cat]?.label || cat, i.cant, i.unidad]));
    rows.push([]);
  });

  const ws = XLSX.utils.aoa_to_sheet(rows);

  // Estilos básicos de ancho
  ws["!cols"] = [{ wch: 38 }, { wch: 22 }, { wch: 12 }, { wch: 12 }];

  // Negrita en encabezados
  ["A1","A2","A4","B4","C4","D4"].forEach(addr => {
    if (ws[addr]) ws[addr].s = { font: { bold: true } };
  });

  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, `Pedido ${pedidoNum}`);
  const fname = `Pedido_${pedidoNum}_${(nombreCurso||"Vipassana").replace(/\s+/g,"_")}.xlsx`;
  XLSX.writeFile(wb, fname);
}

// ─── COMPONENTE PRINCIPAL ─────────────────────────────────────────
export default function App() {
  const [paso, setPaso] = useState(1); // 1=config, 2=revisión, 3=listo
  const [personas, setPersonas] = useState("");
  const [nombreCurso, setNombreCurso] = useState("");
  const [tipoCurso, setTipoCurso] = useState("10dias");
  const [estacion, setEstacion] = useState("verano");

  // ajustes manuales por item { id: { p1: override, p2: override } }
  const [ajustes, setAjustes] = useState({});
  const [catActiva, setCatActiva] = useState("Todas");
  const [expandida, setExpandida] = useState(null);

  const factor = personas ? parseFloat(personas) / PERSONAS_BASE : 1;

  // Cantidades calculadas = base × factor, luego override si hay ajuste
  const itemsCalculados = useMemo(() => {
    return CATALOGO.map(item => {
      const escalar = item.escala !== false;
      const f = escalar ? factor : 1;
      const esUnidad = ["un.", "atado", "manojo", "paq.", "frasco", "lata", "botella", "par", "rollo", "barra"].includes(item.unidad);

      const baseP1 = item.cantP1;
      const baseP2 = item.cantP2;

      // Si es curso de 3 días, solo usamos P1 y reducimos
      const factorTipo = tipoCurso === "3dias" ? 0.3 : tipoCurso === "avanzado" ? 0.6 : 1;

      let p1 = redondear(baseP1 * f * factorTipo, escalar && esUnidad);
      let p2 = tipoCurso === "3dias" ? 0 : redondear(baseP2 * f, escalar && esUnidad);

      // Ajustes manuales
      if (ajustes[item.id]) {
        if (ajustes[item.id].p1 !== undefined) p1 = parseFloat(ajustes[item.id].p1) || 0;
        if (ajustes[item.id].p2 !== undefined) p2 = parseFloat(ajustes[item.id].p2) || 0;
      }

      const unidad = ajustes[item.id]?.unidad ?? item.unidad;
      return { ...item, p1, p2, unidad };
    });
  }, [factor, ajustes, tipoCurso]);

  const setAjuste = useCallback((id, campo, valor) => {
    setAjustes(prev => ({
      ...prev,
      [id]: { ...(prev[id] || {}), [campo]: valor }
    }));
  }, []);

  const resetAjuste = useCallback((id) => {
    setAjustes(prev => { const n = {...prev}; delete n[id]; return n; });
  }, []);

  const cats = ["Todas", ...Object.keys(CAT_CFG)];

  const itemsFiltrados = useMemo(() =>
    itemsCalculados.filter(i =>
      catActiva === "Todas" || i.cat === catActiva
    ), [itemsCalculados, catActiva]);

  // Items para pedidos (cant > 0)
  const itemsPed1 = useMemo(() => itemsCalculados.filter(i => i.p1 > 0).map(i => ({ ...i, cant: i.p1 })), [itemsCalculados]);
  const itemsPed2 = useMemo(() => itemsCalculados.filter(i => i.p2 > 0).map(i => ({ ...i, cant: i.p2 })), [itemsCalculados]);

  const numAjustes = Object.keys(ajustes).length;

  // ── STEP 1: Configuración ────────────────────────────────────────
  if (paso === 1) return (
    <div style={S.page}>
      <Header />
      <div style={{ maxWidth: 600, margin: "0 auto", padding: "32px 16px" }}>

        <div style={S.card}>
          <h2 style={S.cardTitle}>🧘 Configurar nuevo curso</h2>
          <p style={{ color:"#666", fontSize:14, marginBottom:24, lineHeight:1.6 }}>
            Completa estos datos y el sistema calculará automáticamente todos los insumos necesarios.
          </p>

          <label style={S.label}>Nombre o número del curso</label>
          <input
            style={S.input}
            placeholder="Ej: Curso 31 — Enero 2026"
            value={nombreCurso}
            onChange={e => setNombreCurso(e.target.value)}
          />

          <label style={S.label}>Tipo de curso</label>
          <div style={{ display:"flex", gap:10, marginBottom:20, flexWrap:"wrap" }}>
            {[
              { v:"10dias", label:"10 días", desc:"Curso completo" },
              { v:"3dias",  label:"3 días",  desc:"Curso corto" },
              { v:"avanzado", label:"Avanzado", desc:"Pocos participantes" },
            ].map(op => (
              <button key={op.v} onClick={() => setTipoCurso(op.v)} style={{
                ...S.optBtn,
                borderColor: tipoCurso === op.v ? "#2d5a3d" : "#ddd",
                background: tipoCurso === op.v ? "#eef8f2" : "white",
                color: tipoCurso === op.v ? "#2d5a3d" : "#555",
              }}>
                <strong>{op.label}</strong>
                <span style={{ fontSize:11, display:"block", opacity:0.7 }}>{op.desc}</span>
              </button>
            ))}
          </div>

          <label style={S.label}>Estación del año</label>
          <div style={{ display:"flex", gap:10, marginBottom:20, flexWrap:"wrap" }}>
            {[
              { v:"verano", label:"☀️ Verano", desc:"Dic – Mar" },
              { v:"otono",  label:"🍂 Otoño",  desc:"Abr – Jun" },
              { v:"invierno",label:"❄️ Invierno",desc:"Jul – Sep" },
              { v:"primavera",label:"🌸 Primavera",desc:"Oct – Nov" },
            ].map(op => (
              <button key={op.v} onClick={() => setEstacion(op.v)} style={{
                ...S.optBtn,
                borderColor: estacion === op.v ? "#c85a1a" : "#ddd",
                background: estacion === op.v ? "#fff5ef" : "white",
                color: estacion === op.v ? "#c85a1a" : "#555",
              }}>
                <strong>{op.label}</strong>
                <span style={{ fontSize:11, display:"block", opacity:0.7 }}>{op.desc}</span>
              </button>
            ))}
          </div>

          <label style={S.label}>
            Número de personas en el curso
            <span style={{ fontSize:11, color:"#888", marginLeft:8 }}>
              (base de referencia: {PERSONAS_BASE} personas)
            </span>
          </label>
          <div style={{ display:"flex", alignItems:"center", gap:12, marginBottom:8 }}>
            <input
              type="number"
              min="1"
              style={{ ...S.input, maxWidth:140, textAlign:"center", fontSize:22, fontWeight:"bold", color:"#2d5a3d", marginBottom:0 }}
              placeholder="0"
              value={personas}
              onChange={e => setPersonas(e.target.value)}
            />
            <span style={{ fontSize:13, color:"#888" }}>personas</span>
          </div>
          {personas && (
            <div style={{ background:"#eef8f2", border:"1px solid #b8dfc9", borderRadius:8, padding:"10px 14px", fontSize:13, color:"#2d5a3d", marginBottom:16 }}>
              ✅ Factor de escala: <strong>×{factor.toFixed(2)}</strong> — las cantidades se ajustan automáticamente.
            </div>
          )}

          <button
            onClick={() => personas ? setPaso(2) : null}
            disabled={!personas}
            style={{
              ...S.btnPrimario,
              opacity: personas ? 1 : 0.4,
              cursor: personas ? "pointer" : "not-allowed",
              width: "100%",
              marginTop: 8,
            }}
          >
            Revisar y ajustar cantidades →
          </button>
        </div>
      </div>
    </div>
  );

  // ── STEP 2: Revisión / ajuste de cantidades ──────────────────────
  if (paso === 2) return (
    <div style={S.page}>
      <Header />
      <div style={{ maxWidth: 980, margin: "0 auto", padding: "24px 16px" }}>

        {/* Barra de info */}
        <div style={{ display:"flex", gap:12, alignItems:"center", flexWrap:"wrap", marginBottom:20 }}>
          <button onClick={() => setPaso(1)} style={S.btnSec}>← Volver</button>
          <div style={{ flex:1, background:"#eef8f2", borderRadius:10, padding:"10px 16px", fontSize:13, color:"#2d5a3d" }}>
            <strong>{nombreCurso || "Nuevo curso"}</strong> · {personas} personas · Factor ×{factor.toFixed(2)}
            {numAjustes > 0 && <span style={{ marginLeft:12, background:"#fff5ef", color:"#c85a1a", borderRadius:6, padding:"2px 8px", fontSize:12 }}>{numAjustes} ajustes manuales</span>}
          </div>
          <button
            onClick={() => setPaso(3)}
            style={{ ...S.btnPrimario, whiteSpace:"nowrap" }}
          >
            ✅ Generar pedidos →
          </button>
        </div>

        <div style={{ background:"#fffbe6", border:"1px solid #f0d060", borderRadius:10, padding:"12px 16px", marginBottom:20, fontSize:13, color:"#7a5a00" }}>
          💡 <strong>Revisa las cantidades.</strong> Están calculadas para {personas} personas. Si algo no corresponde al menú de esta estación, edítalo directamente en la columna. Los cambios se guardan solos.
        </div>

        {/* Filtros por categoría */}
        <div style={{ display:"flex", gap:8, flexWrap:"wrap", marginBottom:20 }}>
          {cats.map(cat => {
            const cfg = CAT_CFG[cat];
            return (
              <button key={cat} onClick={() => setCatActiva(cat)} style={{
                padding:"6px 14px", borderRadius:16, border:"2px solid",
                borderColor: catActiva === cat ? (cfg?.color || "#2d5a3d") : "#ddd",
                background: catActiva === cat ? (cfg?.bg || "#eef8f2") : "white",
                color: catActiva === cat ? (cfg?.color || "#2d5a3d") : "#666",
                cursor:"pointer", fontSize:12, fontFamily:"inherit",
                fontWeight: catActiva === cat ? "bold" : "normal",
              }}>
                {cfg ? `${cfg.emoji} ${cfg.label}` : "🗂 Todas"}
              </button>
            );
          })}
        </div>

        {/* Tabla */}
        <div style={{ background:"white", borderRadius:14, overflow:"hidden", boxShadow:"0 2px 12px rgba(0,0,0,0.06)" }}>
          {/* Cabecera */}
          <div style={{ display:"grid", gridTemplateColumns:"1fr 90px 90px 95px 36px", gap:0, background:"#2d5a3d", color:"white", padding:"10px 16px", fontSize:12, fontWeight:"bold", letterSpacing:0.5 }}>
            <span>PRODUCTO</span>
            <span style={{ textAlign:"center" }}>📦 PEDIDO 1<br/><span style={{fontWeight:"normal",opacity:0.8}}>Días 0–5</span></span>
            <span style={{ textAlign:"center" }}>📦 PEDIDO 2<br/><span style={{fontWeight:"normal",opacity:0.8}}>Días 6–10</span></span>
            <span style={{ textAlign:"center" }}>UNIDAD ✏️</span>
            <span></span>
          </div>

          {itemsFiltrados.map((item, idx) => {
            const cfg = CAT_CFG[item.cat] || {};
            const hasAjuste = !!ajustes[item.id];
            const isExp = expandida === item.id;
            return (
              <div key={item.id}>
                <div style={{
                  display:"grid",
                  gridTemplateColumns:"1fr 90px 90px 95px 36px",
                  gap:0,
                  padding:"9px 16px",
                  alignItems:"center",
                  background: idx%2===0 ? "white" : "#fafaf8",
                  borderLeft: hasAjuste ? `3px solid ${cfg.color||"#c85a1a"}` : "3px solid transparent",
                  transition:"background 0.15s",
                }}>
                  {/* Nombre */}
                  <div style={{ display:"flex", alignItems:"center", gap:6 }}>
                    <span style={{ fontSize:15 }}>{cfg.emoji}</span>
                    <span style={{ fontSize:13, color:"#2c2416" }}>{item.nombre}</span>
                    {hasAjuste && <span style={{ fontSize:10, background:"#fff5ef", color:"#c85a1a", borderRadius:4, padding:"1px 5px" }}>editado</span>}
                  </div>

                  {/* P1 */}
                  <input
                    type="number" min="0" step="0.1"
                    value={ajustes[item.id]?.p1 !== undefined ? ajustes[item.id].p1 : item.p1}
                    onChange={e => setAjuste(item.id, "p1", e.target.value)}
                    style={{
                      ...S.inputTabla,
                      color: item.p1 > 0 ? cfg.color || "#2d5a3d" : "#bbb",
                      background: item.p1 > 0 ? cfg.bg || "#eef8f2" : "#f8f8f8",
                    }}
                  />

                  {/* P2 */}
                  <input
                    type="number" min="0" step="0.1"
                    value={ajustes[item.id]?.p2 !== undefined ? ajustes[item.id].p2 : item.p2}
                    onChange={e => setAjuste(item.id, "p2", e.target.value)}
                    style={{
                      ...S.inputTabla,
                      color: item.p2 > 0 ? cfg.color || "#2d5a3d" : "#bbb",
                      background: item.p2 > 0 ? cfg.bg || "#eef8f2" : "#f8f8f8",
                    }}
                  />

                  {/* Unidad — selector */}
                  <select
                    value={ajustes[item.id]?.unidad ?? item.unidad}
                    onChange={e => setAjuste(item.id, "unidad", e.target.value)}
                    style={{
                      width:"100%", padding:"5px 4px", borderRadius:8,
                      border:`1px solid ${ajustes[item.id]?.unidad ? cfg.color||"#c85a1a" : "#ddd"}`,
                      fontSize:11, fontFamily:"inherit", textAlign:"center",
                      background: ajustes[item.id]?.unidad ? cfg.bg||"#fff5ef" : "white",
                      color: ajustes[item.id]?.unidad ? cfg.color||"#c85a1a" : "#666",
                      cursor:"pointer", outline:"none", appearance:"none",
                      WebkitAppearance:"none", fontWeight: ajustes[item.id]?.unidad ? "bold" : "normal",
                    }}
                  >
                    {/* Si la unidad actual no está en la lista, añadirla como opción */}
                    {!UNIDADES.includes(ajustes[item.id]?.unidad ?? item.unidad) && (
                      <option value={ajustes[item.id]?.unidad ?? item.unidad}>
                        {ajustes[item.id]?.unidad ?? item.unidad}
                      </option>
                    )}
                    {UNIDADES.map(u => <option key={u} value={u}>{u}</option>)}
                  </select>

                  {/* Reset */}
                  <button
                    onClick={() => resetAjuste(item.id)}
                    title="Restaurar valores calculados"
                    style={{ background:"none", border:"none", cursor: hasAjuste ? "pointer" : "default", fontSize:14, opacity: hasAjuste ? 1 : 0.2, padding:0 }}
                  >↩️</button>
                </div>
              </div>
            );
          })}
        </div>

        <div style={{ textAlign:"right", marginTop:20 }}>
          <button onClick={() => setPaso(3)} style={{ ...S.btnPrimario, fontSize:15, padding:"12px 32px" }}>
            ✅ Todo listo — Generar pedidos →
          </button>
        </div>
      </div>
    </div>
  );

  // ── STEP 3: Descarga ─────────────────────────────────────────────
  return (
    <div style={S.page}>
      <Header />
      <div style={{ maxWidth: 700, margin: "0 auto", padding: "32px 16px" }}>

        <div style={{ textAlign:"center", marginBottom:32 }}>
          <div style={{ fontSize:56, marginBottom:8 }}>🎉</div>
          <h2 style={{ fontSize:22, fontWeight:"normal", color:"#1a3a2a", margin:0 }}>¡Pedidos listos!</h2>
          <p style={{ color:"#666", fontSize:14, marginTop:8 }}>
            {nombreCurso || "Curso Vipassana"} · {personas} personas
          </p>
        </div>

        {/* Resumen */}
        <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:16, marginBottom:32 }}>
          {[
            { num:1, items:itemsPed1, dias:"Días 0 al 5", color:"#2d5a3d", bg:"#eef8f2", border:"#b8dfc9" },
            { num:2, items:itemsPed2, dias:"Días 6 al 10", color:"#b8860b", bg:"#fdf8ec", border:"#e8d59a" },
          ].map(ped => (
            <div key={ped.num} style={{ background:ped.bg, border:`1px solid ${ped.border}`, borderRadius:16, padding:24, textAlign:"center" }}>
              <div style={{ fontSize:32, marginBottom:8 }}>🛒</div>
              <h3 style={{ margin:0, fontSize:17, color:ped.color }}>Pedido {ped.num}</h3>
              <p style={{ margin:"4px 0 16px", fontSize:13, color:"#666" }}>{ped.dias}</p>
              <p style={{ margin:"0 0 20px", fontSize:28, fontWeight:"bold", color:ped.color }}>
                {ped.items.length}
                <span style={{ fontSize:13, fontWeight:"normal", marginLeft:4 }}>productos</span>
              </p>
              <button
                onClick={() => descargarExcel(ped.items, ped.num, nombreCurso)}
                style={{
                  width:"100%", padding:"11px 0", borderRadius:24, border:"none",
                  background:ped.color, color:"white", fontSize:14, cursor:"pointer",
                  fontFamily:"inherit", fontWeight:"bold", display:"flex",
                  alignItems:"center", justifyContent:"center", gap:8,
                }}
              >
                📥 Descargar Excel
              </button>
            </div>
          ))}
        </div>

        {/* Vista previa colapsable por categoría */}
        <h3 style={{ fontSize:14, color:"#666", letterSpacing:1, textTransform:"uppercase", marginBottom:14 }}>Vista previa de los pedidos</h3>
        {["Pedido 1", "Pedido 2"].map((label, pi) => {
          const items = pi === 0 ? itemsPed1 : itemsPed2;
          const porCat = {};
          items.forEach(i => { if(!porCat[i.cat]) porCat[i.cat]=[]; porCat[i.cat].push(i); });
          return (
            <div key={label} style={{ marginBottom:20 }}>
              <div style={{ fontWeight:"bold", fontSize:14, color:"#1a3a2a", marginBottom:10, padding:"8px 14px", background:"#eef8f2", borderRadius:8 }}>
                🛒 {label} · {pi===0?"Días 0–5":"Días 6–10"} · {items.length} productos
              </div>
              {Object.entries(porCat).map(([cat, catItems]) => {
                const cfg = CAT_CFG[cat] || {};
                return (
                  <div key={cat} style={{ marginBottom:8 }}>
                    <div style={{ fontSize:12, fontWeight:"bold", color:cfg.color, padding:"4px 14px", borderBottom:`1px solid ${cfg.color}22` }}>
                      {cfg.emoji} {cfg.label || cat}
                    </div>
                    {catItems.map(item => (
                      <div key={item.id} style={{ display:"flex", justifyContent:"space-between", padding:"6px 14px", fontSize:13, borderBottom:"1px solid #f0ede8" }}>
                        <span style={{ color:"#333" }}>{item.nombre}</span>
                        <span style={{ fontWeight:"bold", color:cfg.color }}>{fmt(item.cant)} <span style={{ fontWeight:"normal", color:"#888" }}>{item.unidad}</span></span>
                      </div>
                    ))}
                  </div>
                );
              })}
            </div>
          );
        })}

        <div style={{ display:"flex", gap:12, marginTop:24 }}>
          <button onClick={() => { setPaso(2); }} style={{ ...S.btnSec, flex:1 }}>← Volver a editar</button>
          <button onClick={() => { setPaso(1); setAjustes({}); setPersonas(""); setNombreCurso(""); }} style={{ ...S.btnPrimario, flex:1 }}>
            + Nuevo curso
          </button>
        </div>
      </div>
    </div>
  );
}

function Header() {
  return (
    <header style={{
      background:"linear-gradient(135deg, #1a3a2a 0%, #2d5a3d 60%, #3d7a52 100%)",
      padding:"18px 32px", color:"white",
      boxShadow:"0 4px 20px rgba(0,0,0,0.2)",
    }}>
      <div style={{ maxWidth:980, margin:"0 auto", display:"flex", alignItems:"center", gap:14 }}>
        <span style={{ fontSize:32 }}>🧘</span>
        <div>
          <h1 style={{ margin:0, fontSize:18, fontWeight:"normal", letterSpacing:2, textTransform:"uppercase" }}>
            Centro Vipassana
          </h1>
          <p style={{ margin:0, fontSize:12, opacity:0.75, letterSpacing:1 }}>
            Sistema de Insumos · Gestión de Pedidos
          </p>
        </div>
      </div>
    </header>
  );
}

const S = {
  page: { fontFamily:"'Georgia','Times New Roman',serif", minHeight:"100vh", backgroundColor:"#faf8f4", color:"#2c2416" },
  card: { background:"white", borderRadius:16, padding:32, boxShadow:"0 4px 20px rgba(0,0,0,0.07)" },
  cardTitle: { margin:"0 0 8px", fontSize:19, fontWeight:"normal", color:"#1a3a2a" },
  label: { display:"block", fontSize:13, fontWeight:"bold", color:"#555", marginBottom:8, letterSpacing:0.3 },
  input: { width:"100%", padding:"11px 14px", borderRadius:10, border:"2px solid #ddd", fontSize:15, fontFamily:"inherit", outline:"none", marginBottom:20, boxSizing:"border-box", transition:"border-color 0.2s" },
  inputTabla: { width:"80px", padding:"5px 6px", borderRadius:8, border:"1px solid #ddd", fontSize:13, fontFamily:"inherit", textAlign:"center", fontWeight:"bold", outline:"none", display:"block", margin:"0 auto" },
  optBtn: { padding:"10px 16px", borderRadius:10, border:"2px solid", cursor:"pointer", fontSize:13, fontFamily:"inherit", textAlign:"left", minWidth:100, transition:"all 0.15s" },
  btnPrimario: { padding:"11px 24px", borderRadius:24, border:"none", cursor:"pointer", background:"#1a3a2a", color:"white", fontSize:14, fontFamily:"inherit", fontWeight:"bold", transition:"opacity 0.2s" },
  btnSec: { padding:"11px 20px", borderRadius:24, border:"2px solid #ccc", cursor:"pointer", background:"white", color:"#555", fontSize:14, fontFamily:"inherit", transition:"all 0.2s" },
};
