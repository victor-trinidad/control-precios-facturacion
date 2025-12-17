import { useMemo, useState } from "react";
import * as XLSX from "xlsx";

function App() {
  // =========================
  // ESTRUCTURA FIJA DEL EXCEL
  // =========================
  const SHEET_FACT = "Facturacion";
  const SHEET_PRECIOS = "Listado de Precios";

  // Facturación
  const RAW_COL_FECHA = "Fecha factura";
  const RAW_COL_ALMACEN = "Almacen";
  const RAW_COL_ZONA_VENTA = "Zona de Venta";
  const RAW_COL_SOLICITANTE = "Solicitante";
  const RAW_COL_CODIGO_FACT = "Codigo";
  const RAW_COL_PRECIO_NETO_FACT = "Precio Neto";
  const RAW_COL_COSTO = "Costo";
  const RAW_COL_DESC_APLICADO = "% Desc";

  // Lista de precios
  const RAW_COL_CODIGO_LISTA = "Codigo";
  const RAW_COL_CATEGORIA_LISTA = "Categoria";
  const RAW_COL_IVA_LISTA = "IVA";
  const RAW_COL_PVP_LISTA = "Precio de Venta al Publico";
  const RAW_COL_PRECIO_FACTURA_LISTA = "Precio de Factura con Descuento";

  // Columnas agregadas por el sistema
  const COL_PRECIO_LISTA_NETO_CALC = "Precio Lista Neto (Calculado)";
  const COL_PRECIO_ESPERADO_NETO = "Precio Esperado Neto (Política)";
  const COL_DIFERENCIA = "Diferencia";
  const COL_ESTADO = "Estado";
  const COL_OBS = "Observación";

  // =========================
  // Etiquetas (solo visual)
  // =========================
  const DISPLAY_LABELS = useMemo(
    () => ({
      [RAW_COL_FECHA]: "Fecha Factura",
      "Nombre 1": "Razón Social - Cliente",
      "No poder": "Cantidad",
      "Precio neto": "Precio Neto",
      "Valor neto": "Valor Neto",
      "Valor V": "Valor Venta",
    }),
    []
  );
  const getDisplayLabel = (col) => DISPLAY_LABELS[col] || col;

  // =========================
  // Tema institucional
  // =========================
  const THEME = useMemo(
    () => ({
      brand: "#36B7BA",
      brandDark: "#1B5A5C",
      brandMid: "#28888A",
      brandLight: "#81D8DA",
      brandUltraLight: "#D5F1F2",
      gray: "#BFBFBF",

      appBg: "#F0F2F5",
      cardBg: "#FFFFFF",
      text: "#111111",
      text2: "#444444",
      text3: "#666666",

      tableHeadBg: "#36B7BA",
      tableHeadText: "#FFFFFF",

      ok: "#D6F5D6",
      warn: "#FFF4C2",
      err: "#FFD6D6",

      zebra: "#F2FBFB",
      shadow: "0 1px 3px rgba(0,0,0,0.08)",
    }),
    []
  );

  // =========================
  // Estado UI
  // =========================
  const [rows, setRows] = useState([]);
  const [summary, setSummary] = useState(null);
  const [fileName, setFileName] = useState("");
  const [tolerancia, setTolerancia] = useState(0);
  const [errorMsg, setErrorMsg] = useState("");
  const [estadoFiltro, setEstadoFiltro] = useState("TOTAL"); // TOTAL | OK | WARN | DESVIO
  const [colFilters, setColFilters] = useState({});

  // =========================
  // Helpers
  // =========================
  const toNumberOrNull = (v) => {
    const n = Number(v);
    return Number.isFinite(n) ? n : null;
  };

  const round0 = (n) => {
    const x = Number(n);
    if (!Number.isFinite(x)) return null;
    return Math.round(x);
  };

  const normalizeIva = (ivaRaw) => {
    const x = Number(ivaRaw);
    if (!Number.isFinite(x)) return null;
    if (x >= 1) return x / 100;
    return x;
  };

  const isLikelyExcelDateSerial = (n) =>
    Number.isFinite(n) && n >= 20000 && n <= 80000;

  const formatDateSerial = (n) => {
    try {
      return XLSX.SSF.format("dd/mm/yyyy", n);
    } catch {
      return String(n);
    }
  };

  const isNumericValue = (v) => Number.isFinite(Number(v));

  const formatNumber = (v) => {
    if (v === null || v === undefined || v === "") return "";
    const n = Number(v);
    if (!Number.isFinite(n)) return String(v);
    return n.toLocaleString("es-ES", {
      minimumFractionDigits: 0,
      maximumFractionDigits: 0,
    });
  };

  // IDs: NO formatear con separador
  const isIdColumn = (colKey) => {
    const c = String(colKey || "").toLowerCase();
    return (
      c.includes("factura") ||
      c.includes("referencia") ||
      c.includes("solicitante") ||
      c.includes("codigo")
    );
  };

  const isWrapColumn = (colKey) => {
    const c = String(colKey || "").toLowerCase();
    return (
      c.includes("observ") ||
      c.includes("razón") ||
      c.includes("material") ||
      c.includes("nombre")
    );
  };

  // =========================
  // Estados
  // =========================
  const ESTADOS = useMemo(
    () => ({
      ok: "Ok",
      okOfertas: "Ok Ofertas",
      oferta30: "Oferta 30% – Verificación Requerida",
      revManualControlado: "Revisión Manual – Producto Controlado",
      difPrecio: "Diferencia de Precio",
      difPrecioOfertas: "Diferencia de Precio – Ofertas",
      porDebajoCosto: "Por Debajo del Costo",
      descNoAut: "Descuento No Autorizado",
      sinPrecio: "Sin Precio en Lista",
      datosInsuf: "Datos Insuficientes",
    }),
    []
  );

  const bucketEstado = (estado) => {
    if (estado === ESTADOS.ok || estado === ESTADOS.okOfertas) return "OK";
    if (estado === ESTADOS.oferta30 || estado === ESTADOS.revManualControlado)
      return "WARN";
    return "DESVIO";
  };

  const estadoBg = (estado) => {
    const b = bucketEstado(estado);
    if (b === "OK") return THEME.ok;
    if (b === "WARN") return THEME.warn;
    return THEME.err;
  };

  // =========================
  // Reglas negocio
  // =========================
  const ZONAS_SIN_DESCUENTO = useMemo(
    () => new Set(["MEDICOS_PARTICULARES", "EMPLEADOS LQF"]),
    []
  );

  const INTERCOMPANY = useMemo(
    () => ({
      "200046": {
        Leches: 0.1,
        "Importado No Contr.": 0.11,
        "Importado Controlado": 0.11,
      },
      "200173": {
        Leches: 0.1,
        "Importado No Contr.": 0.11,
        "Importado Controlado": 0.07,
      },
    }),
    []
  );

  const DESCUENTO_BASE_FARMACIAS = 0.25;
  const DESCUENTO_CAT_GENERAL = {
    Leches: 0.06,
    "Importado No Contr.": 0.07,
  };

  const computeNetFromGross = (grossConIva, iva) => {
    if (grossConIva === null || iva === null) return null;
    return round0(grossConIva / (1 + iva));
  };

  const computeExpectedNetFromPvp = ({ pvp, iva, descTotal }) => {
    if (pvp === null || iva === null || descTotal === null) return null;
    const brutoConIva = pvp * (1 - descTotal);
    return computeNetFromGross(brutoConIva, iva);
  };

  const computeExpectedNetFarmaciaGeneral = ({ pvp, iva, categoria }) => {
    if (pvp === null || iva === null) return null;
    const pvf = pvp * (1 - DESCUENTO_BASE_FARMACIAS);
    const add = DESCUENTO_CAT_GENERAL[categoria];
    if (add === undefined) return null;
    const brutoConIva = pvf * (1 - add);
    return computeNetFromGross(brutoConIva, iva);
  };

  const computeExpectedNetIntercompany = ({ pvp, iva, categoria, solicitante }) => {
    if (pvp === null || iva === null) return null;
    const key = String(solicitante);
    const map = INTERCOMPANY[key];
    if (!map) return null;

    const pvf = pvp * (1 - DESCUENTO_BASE_FARMACIAS);
    const add = map[categoria];
    if (add === undefined) return null;

    const brutoConIva = pvf * (1 - add);
    return computeNetFromGross(brutoConIva, iva);
  };

  const approxPct = (pctApplied, targetPct, pctTol = 0.5) => {
    const a = Number(pctApplied);
    if (!Number.isFinite(a)) return false;
    return Math.abs(a - targetPct) <= pctTol;
  };

  // =========================
  // Column widths: 89px exactos
  // =========================
  const FIXED_89 = useMemo(
    () =>
      new Set([
        "Fecha factura",
        "Almacen",
        "Factura",
        "Referencia",
        "Solicitante",
        "Codigo",
        "Cant",
        "Costo",
        "Precio",
        "Precio Bruto",
        "Precio Neto",
        "Valor V",
        "Iva",
        "% Desc",
        "Valor Descuento",
        "Valor neto",
        "Utilidad",
        COL_PRECIO_LISTA_NETO_CALC,
        COL_PRECIO_ESPERADO_NETO,
        COL_DIFERENCIA,
      ]),
    []
  );

  const getColWidthPx = (colKey) => {
    if (FIXED_89.has(colKey)) return 89;
    if (colKey === COL_ESTADO) return 220;
    if (String(colKey || "").toLowerCase().includes("observ")) return 360;

    const d = getDisplayLabel(colKey).toLowerCase();
    if (
      d.includes("razón social") ||
      d.includes("material") ||
      d.includes("nombre")
    )
      return 260;

    return 140;
  };

  // =========================
  // Filtros
  // =========================
  const normalizeForFilter = (v) => String(v ?? "").toLowerCase().trim();

  const filteredRows = useMemo(() => {
    let base = rows;

    if (estadoFiltro !== "TOTAL") {
      base = base.filter((r) => bucketEstado(r[COL_ESTADO]) === estadoFiltro);
    }

    const activeFilters = Object.entries(colFilters).filter(
      ([, v]) => String(v || "").trim() !== ""
    );

    if (activeFilters.length) {
      base = base.filter((r) => {
        for (const [col, val] of activeFilters) {
          const cell = r[col];
          const q = normalizeForFilter(val);
          if (!normalizeForFilter(cell).includes(q)) return false;
        }
        return true;
      });
    }

    return base;
  }, [rows, estadoFiltro, colFilters]);

  const clearFilters = () => setColFilters({});

  // =========================
  // Render celdas
  // =========================
  const renderCell = (colKey, value) => {
    if (colKey === RAW_COL_FECHA) {
      const n = Number(value);
      if (isLikelyExcelDateSerial(n)) return formatDateSerial(n);
    }

    if (isIdColumn(colKey)) return value ?? "";

    if (isNumericValue(value)) return formatNumber(value);

    return value ?? "";
  };

  const thStyle = {
    background: THEME.tableHeadBg,
    color: THEME.tableHeadText,
    padding: "8px 10px",
    fontWeight: 900,
    fontSize: "12px",
    textAlign: "center",
    whiteSpace: "normal",
    wordBreak: "break-word",
    lineHeight: 1.15,
    verticalAlign: "middle",
    borderBottom: `2px solid ${THEME.brandDark}`,
  };

  const filterThStyle = {
    background: THEME.cardBg,
    padding: "8px 8px",
    borderBottom: `1px solid ${THEME.gray}`,
  };

  const cellStyle = (colKey, value, rowIndex) => {
    const base = {
      padding: "6px 10px",
      verticalAlign: "top",
      color: THEME.text,
      fontSize: "11px",
      lineHeight: 1.2,
      borderBottom: `1px solid rgba(0,0,0,0.06)`,
      background: rowIndex % 2 === 0 ? THEME.cardBg : THEME.zebra,
    };

    if (colKey === COL_ESTADO) {
      return {
        ...base,
        background: estadoBg(value),
        fontWeight: 400,
        whiteSpace: "normal",
        wordBreak: "break-word",
      };
    }

    if (colKey === RAW_COL_FECHA) {
      return { ...base, whiteSpace: "nowrap", textAlign: "center" };
    }

    const wrap = isWrapColumn(colKey);
    const numeric = isNumericValue(value) && !isIdColumn(colKey);

    return {
      ...base,
      whiteSpace: wrap ? "normal" : "nowrap",
      wordBreak: wrap ? "break-word" : "normal",
      textAlign: numeric ? "right" : "left",
    };
  };

  // =========================
  // Validación estructura
  // =========================
  const validateStructure = (factRows, preRows) => {
    const requiredFact = [
      RAW_COL_ALMACEN,
      RAW_COL_ZONA_VENTA,
      RAW_COL_SOLICITANTE,
      RAW_COL_CODIGO_FACT,
      RAW_COL_PRECIO_NETO_FACT,
    ];
    const requiredPre = [
      RAW_COL_CODIGO_LISTA,
      RAW_COL_CATEGORIA_LISTA,
      RAW_COL_IVA_LISTA,
      RAW_COL_PVP_LISTA,
      RAW_COL_PRECIO_FACTURA_LISTA,
    ];

    const factCols = new Set(Object.keys(factRows?.[0] || {}));
    const preCols = new Set(Object.keys(preRows?.[0] || {}));

    const missingFact = requiredFact.filter((c) => !factCols.has(c));
    const missingPre = requiredPre.filter((c) => !preCols.has(c));

    const warnings = [];
    if (!factCols.has(RAW_COL_COSTO))
      warnings.push(
        `(Opcional) No se encontró "${RAW_COL_COSTO}" en Facturación: "Productos de Acceso" queda limitada.`
      );
    if (!factCols.has(RAW_COL_DESC_APLICADO))
      warnings.push(
        `(Opcional) No se encontró "${RAW_COL_DESC_APLICADO}" en Facturación: en Ofertas 1012 se inferirá 15%/30% por cercanía de precio.`
      );

    return { missingFact, missingPre, warnings };
  };

  // =========================
  // Procesamiento archivo
  // =========================
  const handleFileUpload = (e) => {
    const file = e.target.files?.[0];
    if (!file) return;

    setErrorMsg("");
    setRows([]);
    setSummary(null);
    setFileName(file.name);
    setEstadoFiltro("TOTAL");
    setColFilters({});

    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const data = evt.target.result;
        const workbook = XLSX.read(data, { type: "array" });

        const shFact = workbook.Sheets[SHEET_FACT];
        const shPre = workbook.Sheets[SHEET_PRECIOS];

        if (!shFact || !shPre) {
          setErrorMsg(
            `No se encontraron las hojas esperadas: "${SHEET_FACT}" y/o "${SHEET_PRECIOS}".`
          );
          return;
        }

        const factRows = XLSX.utils.sheet_to_json(shFact, { defval: null });
        const preRows = XLSX.utils.sheet_to_json(shPre, { defval: null });

        if (!factRows.length || !preRows.length) {
          setErrorMsg("El archivo parece vacío (una o ambas hojas no tienen registros).");
          return;
        }

        const { missingFact, missingPre, warnings } = validateStructure(factRows, preRows);
        if (missingFact.length || missingPre.length) {
          const parts = [];
          if (missingFact.length)
            parts.push(`Faltan columnas en "${SHEET_FACT}": ${missingFact.join(", ")}`);
          if (missingPre.length)
            parts.push(`Faltan columnas en "${SHEET_PRECIOS}": ${missingPre.join(", ")}`);
          if (warnings.length) parts.push(warnings.join(" "));
          setErrorMsg(parts.join(" | "));
          return;
        }

        const preMap = new Map();
        for (const r of preRows) {
          const cod = r[RAW_COL_CODIGO_LISTA];
          if (cod !== null && cod !== undefined && cod !== "") preMap.set(cod, r);
        }

        const tol = Number(tolerancia) || 0;

        const out = factRows.map((r) => {
          const codigo = r[RAW_COL_CODIGO_FACT];
          const almacen = r[RAW_COL_ALMACEN];
          const zona = r[RAW_COL_ZONA_VENTA];
          const solicitante = r[RAW_COL_SOLICITANTE];

          const precioNetoFact = toNumberOrNull(r[RAW_COL_PRECIO_NETO_FACT]);
          const costo = toNumberOrNull(r[RAW_COL_COSTO]);
          const descAplicado = toNumberOrNull(r[RAW_COL_DESC_APLICADO]);

          const pre = preMap.get(codigo);

          let precioListaNetoCalc = null;
          let precioEsperadoNeto = null;
          let diferencia = null;
          let estado = ESTADOS.difPrecio;
          let obs = "Diferencia con precio esperado según política.";

          if (!pre) {
            estado = ESTADOS.sinPrecio;
            obs = "Producto no encontrado en lista de precios.";
            return {
              ...r,
              [COL_PRECIO_LISTA_NETO_CALC]: precioListaNetoCalc,
              [COL_PRECIO_ESPERADO_NETO]: precioEsperadoNeto,
              [COL_DIFERENCIA]: diferencia,
              [COL_ESTADO]: estado,
              [COL_OBS]: obs,
            };
          }

          const iva = normalizeIva(pre[RAW_COL_IVA_LISTA]);
          const pvp = toNumberOrNull(pre[RAW_COL_PVP_LISTA]);
          const categoria = String(pre[RAW_COL_CATEGORIA_LISTA] ?? "");
          const precioFacturaListaConIva = toNumberOrNull(pre[RAW_COL_PRECIO_FACTURA_LISTA]);

          if (iva !== null && precioFacturaListaConIva !== null) {
            precioListaNetoCalc = computeNetFromGross(precioFacturaListaConIva, iva);
          }

          if (precioNetoFact === null) {
            estado = ESTADOS.datosInsuf;
            obs = `No se pudo leer "${RAW_COL_PRECIO_NETO_FACT}" como número en Facturación.`;
            return {
              ...r,
              [COL_PRECIO_LISTA_NETO_CALC]: precioListaNetoCalc,
              [COL_PRECIO_ESPERADO_NETO]: precioEsperadoNeto,
              [COL_DIFERENCIA]: diferencia,
              [COL_ESTADO]: estado,
              [COL_OBS]: obs,
            };
          }
          if (iva === null || pvp === null) {
            estado = ESTADOS.datosInsuf;
            obs = "Falta IVA o PVP en Lista de Precios para calcular precio esperado.";
            return {
              ...r,
              [COL_PRECIO_LISTA_NETO_CALC]: precioListaNetoCalc,
              [COL_PRECIO_ESPERADO_NETO]: precioEsperadoNeto,
              [COL_DIFERENCIA]: diferencia,
              [COL_ESTADO]: estado,
              [COL_OBS]: obs,
            };
          }

          // ===== REGLA 1012 OFERTAS =====
          const isOfertas = String(almacen) === "1012" || Number(almacen) === 1012;
          if (isOfertas) {
            const expected15 = computeExpectedNetFromPvp({ pvp, iva, descTotal: 0.15 });
            const expected30 = computeExpectedNetFromPvp({ pvp, iva, descTotal: 0.3 });
            const hasPct = descAplicado !== null;

            if (hasPct && approxPct(descAplicado, 15)) {
              precioEsperadoNeto = expected15;
              diferencia =
                precioEsperadoNeto !== null ? round0(precioNetoFact - precioEsperadoNeto) : null;

              if (diferencia !== null && Math.abs(diferencia) <= tol) {
                estado = ESTADOS.okOfertas;
                obs = "Oferta 15% validada según política.";
              } else {
                estado = ESTADOS.difPrecioOfertas;
                obs = "Descuento 15% indicado, pero el precio no coincide con lo esperado.";
              }
            } else if (hasPct && approxPct(descAplicado, 30)) {
              precioEsperadoNeto = expected30;
              diferencia =
                precioEsperadoNeto !== null ? round0(precioNetoFact - precioEsperadoNeto) : null;

              if (diferencia !== null && Math.abs(diferencia) <= tol) {
                estado = ESTADOS.oferta30;
                obs = "Oferta 30% detectada: verificar autorización vigente.";
              } else {
                estado = ESTADOS.difPrecioOfertas;
                obs = "Descuento 30% indicado, pero el precio no coincide con lo esperado.";
              }
            } else {
              if (expected15 !== null && expected30 !== null) {
                const use15 =
                  Math.abs(precioNetoFact - expected15) <= Math.abs(precioNetoFact - expected30);
                precioEsperadoNeto = use15 ? expected15 : expected30;
                diferencia = round0(precioNetoFact - precioEsperadoNeto);

                if (Math.abs(diferencia) <= tol) {
                  estado = use15 ? ESTADOS.okOfertas : ESTADOS.oferta30;
                  obs = use15
                    ? "Oferta 15% validada según política (inferida por precio)."
                    : "Oferta 30% detectada (inferida por precio): verificar autorización.";
                } else {
                  estado = ESTADOS.difPrecioOfertas;
                  obs = "Precio fuera de parámetros esperados para ofertas (15% / 30%).";
                }
              } else {
                estado = ESTADOS.datosInsuf;
                obs = "No se pudo calcular precio esperado de ofertas.";
              }
            }

            return {
              ...r,
              [COL_PRECIO_LISTA_NETO_CALC]: precioListaNetoCalc,
              [COL_PRECIO_ESPERADO_NETO]: precioEsperadoNeto,
              [COL_DIFERENCIA]: diferencia,
              [COL_ESTADO]: estado,
              [COL_OBS]: obs,
            };
          }

          // ===== CLIENTES SIN DESCUENTO =====
          if (ZONAS_SIN_DESCUENTO.has(String(zona))) {
            precioEsperadoNeto = computeExpectedNetFromPvp({ pvp, iva, descTotal: 0.0 });
            diferencia =
              precioEsperadoNeto !== null ? round0(precioNetoFact - precioEsperadoNeto) : null;

            const tieneDesc = descAplicado !== null && Math.abs(descAplicado) > 0.0001;
            if (tieneDesc) {
              estado = ESTADOS.descNoAut;
              obs = "Descuento aplicado sin autorización para el tipo de cliente.";
            } else if (diferencia !== null && Math.abs(diferencia) <= tol) {
              estado = ESTADOS.ok;
              obs = "Precio acorde a política vigente (sin descuento).";
            } else {
              estado = ESTADOS.difPrecio;
              obs = "Diferencia con precio esperado (sin descuento).";
            }

            return {
              ...r,
              [COL_PRECIO_LISTA_NETO_CALC]: precioListaNetoCalc,
              [COL_PRECIO_ESPERADO_NETO]: precioEsperadoNeto,
              [COL_DIFERENCIA]: diferencia,
              [COL_ESTADO]: estado,
              [COL_OBS]: obs,
            };
          }

          // ===== PRODUCTOS DE ACCESO =====
          if (categoria === "PRODUCTOS DE ACCESO") {
            if (costo !== null && precioNetoFact < costo) {
              estado = ESTADOS.porDebajoCosto;
              obs = "Precio por debajo del costo: condición no permitida.";
            } else {
              if (precioListaNetoCalc !== null) {
                diferencia = round0(precioNetoFact - precioListaNetoCalc);
                if (Math.abs(diferencia) <= tol) {
                  estado = ESTADOS.ok;
                  obs = "Precio acorde a lista vigente (neto sin IVA).";
                } else {
                  estado = ESTADOS.difPrecio;
                  obs = "Diferencia con lista vigente (neto sin IVA).";
                }
              } else {
                estado = ESTADOS.datosInsuf;
                obs = "No se pudo calcular referencia de precio para Productos de Acceso.";
              }
            }

            return {
              ...r,
              [COL_PRECIO_LISTA_NETO_CALC]: precioListaNetoCalc,
              [COL_PRECIO_ESPERADO_NETO]: precioEsperadoNeto,
              [COL_DIFERENCIA]: diferencia,
              [COL_ESTADO]: estado,
              [COL_OBS]: obs,
            };
          }

          // ===== INTERCOMPANY =====
          const solicitanteKey = String(solicitante);
          const isIntercompany = Object.prototype.hasOwnProperty.call(INTERCOMPANY, solicitanteKey);

          if (isIntercompany) {
            precioEsperadoNeto = computeExpectedNetIntercompany({
              pvp,
              iva,
              categoria,
              solicitante: solicitanteKey,
            });

            if (precioEsperadoNeto === null) {
              if (precioListaNetoCalc !== null) {
                diferencia = round0(precioNetoFact - precioListaNetoCalc);
                if (Math.abs(diferencia) <= tol) {
                  estado = ESTADOS.ok;
                  obs = "Precio acorde a lista vigente (neto sin IVA).";
                } else {
                  estado = ESTADOS.difPrecio;
                  obs = "Diferencia con lista vigente (neto sin IVA).";
                }
              } else {
                estado = ESTADOS.datosInsuf;
                obs = "No se pudo calcular precio esperado intercompany (categoría sin regla).";
              }
            } else {
              diferencia = round0(precioNetoFact - precioEsperadoNeto);
              if (Math.abs(diferencia) <= tol) {
                estado = ESTADOS.ok;
                obs = "Precio acorde a política vigente (intercompany).";
              } else {
                estado = ESTADOS.difPrecio;
                obs = "Diferencia con precio esperado según política intercompany.";
              }
            }

            return {
              ...r,
              [COL_PRECIO_LISTA_NETO_CALC]: precioListaNetoCalc,
              [COL_PRECIO_ESPERADO_NETO]: precioEsperadoNeto,
              [COL_DIFERENCIA]: diferencia,
              [COL_ESTADO]: estado,
              [COL_OBS]: obs,
            };
          }

          // ===== CONTROLADOS =====
          if (categoria === "Importado Controlado") {
            estado = ESTADOS.revManualControlado;
            obs = "Producto controlado: validar descuento manualmente.";

            if (precioListaNetoCalc !== null) {
              diferencia = round0(precioNetoFact - precioListaNetoCalc);
            }

            return {
              ...r,
              [COL_PRECIO_LISTA_NETO_CALC]: precioListaNetoCalc,
              [COL_PRECIO_ESPERADO_NETO]: precioEsperadoNeto,
              [COL_DIFERENCIA]: diferencia,
              [COL_ESTADO]: estado,
              [COL_OBS]: obs,
            };
          }

          // ===== REGLA GENERAL =====
          precioEsperadoNeto = computeExpectedNetFarmaciaGeneral({ pvp, iva, categoria });

          if (precioEsperadoNeto === null) {
            if (precioListaNetoCalc !== null) {
              diferencia = round0(precioNetoFact - precioListaNetoCalc);
              if (Math.abs(diferencia) <= tol) {
                estado = ESTADOS.ok;
                obs = "Precio acorde a lista vigente (neto sin IVA).";
              } else {
                estado = ESTADOS.difPrecio;
                obs = "Diferencia con lista vigente (neto sin IVA).";
              }
            } else {
              estado = ESTADOS.datosInsuf;
              obs = "No se pudo calcular precio esperado (sin referencia).";
            }
          } else {
            diferencia = round0(precioNetoFact - precioEsperadoNeto);
            if (Math.abs(diferencia) <= tol) {
              estado = ESTADOS.ok;
              obs = "Precio acorde a política vigente.";
            } else {
              estado = ESTADOS.difPrecio;
              obs = "Diferencia con precio esperado según política.";
            }
          }

          return {
            ...r,
            [COL_PRECIO_LISTA_NETO_CALC]: precioListaNetoCalc,
            [COL_PRECIO_ESPERADO_NETO]: precioEsperadoNeto,
            [COL_DIFERENCIA]: diferencia,
            [COL_ESTADO]: estado,
            [COL_OBS]: obs,
          };
        });

        setRows(out);

        let ok = 0,
          warn = 0,
          desvio = 0;
        for (const rr of out) {
          const b = bucketEstado(rr[COL_ESTADO]);
          if (b === "OK") ok++;
          else if (b === "WARN") warn++;
          else desvio++;
        }
        setSummary({ total: out.length, ok, advertencias: warn, desvios: desvio });

        if (warnings?.length) setErrorMsg(warnings.join(" "));
      } catch (err) {
        setErrorMsg(`Error al procesar el archivo: ${err?.message || String(err)}`);
      }
    };

    reader.readAsArrayBuffer(file);
  };

  // =========================
  // Columnas
  // =========================
  const columns = useMemo(() => (rows.length ? Object.keys(rows[0]) : []), [rows]);

  // =========================
  // UI
  // =========================
  return (
    <div
      style={{
        minHeight: "100vh",
        background: THEME.appBg,
        color: THEME.text,
        fontFamily: "Arial, system-ui, -apple-system, Segoe UI, sans-serif",
        padding: "0.85rem",
        maxWidth: "100vw",
        overflowX: "hidden",
        boxSizing: "border-box",
      }}
    >
      <div style={{ width: "100%", margin: "0 auto" }}>
        <header style={{ marginBottom: "0.85rem" }}>
          <h1
            style={{
              fontSize: "2rem",
              margin: 0,
              color: THEME.brandDark,
              textAlign: "center",
              letterSpacing: "0.2px",
            }}
          >
            Tablero de Control de Facturación
          </h1>
          <p style={{ margin: "0.35rem 0 0", textAlign: "center", color: THEME.text2 }}>
            Referencias: <b>Facturación</b> y <b>Listado de Precios</b>
          </p>
        </header>

        {/* Carga */}
        <section
          style={{
            background: THEME.cardBg,
            border: `1px solid ${THEME.gray}`,
            borderRadius: 14,
            boxShadow: THEME.shadow,
            padding: "1rem",
            marginBottom: "1rem",
          }}
        >
          <div
            style={{
              background: THEME.brandUltraLight,
              border: `1px solid ${THEME.brandLight}`,
              borderRadius: 14,
              padding: "1rem",
              display: "flex",
              gap: "1rem",
              alignItems: "center",
              justifyContent: "space-between",
              flexWrap: "wrap",
            }}
          >
            <div style={{ fontWeight: 900, color: THEME.brandDark, fontSize: "1.05rem" }}>
              {fileName ? `Archivo: ${fileName}` : "Seleccioná el Excel para procesar"}
            </div>

            <div style={{ display: "flex", gap: "0.75rem", alignItems: "center", flexWrap: "wrap" }}>
              <label style={{ color: THEME.brandDark, fontWeight: 800 }}>
                Tolerancia (Gs)
                <input
                  type="number"
                  value={tolerancia}
                  onChange={(e) => setTolerancia(e.target.value)}
                  style={{
                    marginLeft: 10,
                    width: 120,
                    padding: "0.45rem 0.55rem",
                    borderRadius: 10,
                    border: `1px solid ${THEME.gray}`,
                    outline: "none",
                    boxSizing: "border-box",
                    fontFamily: "inherit",
                    fontSize: "12px",
                    background: THEME.cardBg,
                    color: THEME.text,
                  }}
                />
              </label>

              <input type="file" accept=".xlsx,.xls" onChange={handleFileUpload} />
            </div>
          </div>

          {errorMsg && (
            <div
              style={{
                marginTop: "0.75rem",
                background: THEME.err,
                border: `1px solid ${THEME.gray}`,
                borderRadius: 12,
                padding: "0.75rem 1rem",
                color: THEME.text,
                fontWeight: 700,
              }}
            >
              {errorMsg}
            </div>
          )}
        </section>

        {/* Resumen */}
        {summary && (
          <section style={{ marginBottom: "1rem" }}>
            {/* Grid 3 columnas, 2 filas:
                - Col1/Col2: tarjetas
                - Col3: gráfico ocupa 2 filas (alineación perfecta) */}
            <div
              style={{
                display: "grid",
                gridTemplateColumns: "minmax(220px, 1fr) minmax(220px, 1fr) minmax(260px, 360px)",
                gridTemplateRows: "1fr 1fr",
                gap: 12,
                alignItems: "stretch",
              }}
            >
              <KpiCard
                theme={THEME}
                label="Total"
                value={summary.total}
                active={estadoFiltro === "TOTAL"}
                tone="total"
                onClick={() => setEstadoFiltro("TOTAL")}
              />
              <KpiCard
                theme={THEME}
                label="Sin diferencias"
                value={summary.ok}
                active={estadoFiltro === "OK"}
                tone="ok"
                onClick={() => setEstadoFiltro("OK")}
              />
              <div style={{ gridColumn: 3, gridRow: "1 / span 2" }}>
                <PieOnly ok={summary.ok} warn={summary.advertencias} err={summary.desvios} theme={THEME} />
              </div>

              <KpiCard
                theme={THEME}
                label="Advertencias"
                value={summary.advertencias}
                active={estadoFiltro === "WARN"}
                tone="warn"
                onClick={() => setEstadoFiltro("WARN")}
              />
              <KpiCard
                theme={THEME}
                label="Desvíos"
                value={summary.desvios}
                active={estadoFiltro === "DESVIO"}
                tone="err"
                onClick={() => setEstadoFiltro("DESVIO")}
              />
            </div>

            <div style={{ marginTop: 10, display: "flex", justifyContent: "flex-end" }}>
              <button
                onClick={clearFilters}
                style={{
                  background: THEME.cardBg,
                  border: `1px solid ${THEME.gray}`,
                  color: THEME.brandDark,
                  padding: "0.65rem 0.95rem",
                  borderRadius: 12,
                  fontWeight: 900,
                  cursor: "pointer",
                  boxShadow: THEME.shadow,
                }}
              >
                Limpiar Filtros
              </button>
            </div>
          </section>
        )}

        {/* Tabla */}
        {filteredRows.length > 0 && (
          <section
            style={{
              background: THEME.cardBg,
              border: `1px solid ${THEME.gray}`,
              borderRadius: 14,
              boxShadow: THEME.shadow,
              padding: "1rem",
            }}
          >
            <h2 style={{ margin: 0, fontSize: "1.1rem", color: THEME.brandDark }}>
              Detalle (primeras {Math.min(filteredRows.length, 200)} filas)
            </h2>

            <div
              style={{
                marginTop: "0.75rem",
                width: "100%",
                maxWidth: "100%",
                overflowX: "auto",
                overflowY: "hidden",
                borderRadius: 14,
                border: `1px solid rgba(0,0,0,0.08)`,
              }}
            >
              <table
                style={{
                  width: "max-content",
                  minWidth: "100%",
                  borderCollapse: "separate",
                  borderSpacing: 0,
                  tableLayout: "fixed",
                }}
              >
                <colgroup>
                  {columns.map((col) => (
                    <col
                      key={`col-${col}`}
                      style={{
                        width: `${getColWidthPx(col)}px`,
                        minWidth: `${getColWidthPx(col)}px`,
                        maxWidth: `${getColWidthPx(col)}px`,
                      }}
                    />
                  ))}
                </colgroup>

                <thead>
                  <tr>
                    {columns.map((col) => (
                      <th key={col} style={thStyle}>
                        {getDisplayLabel(col)}
                      </th>
                    ))}
                  </tr>

                  <tr>
                    {columns.map((col) => (
                      <th key={col + "_filter"} style={filterThStyle}>
                        <input
                          value={colFilters[col] ?? ""}
                          onChange={(e) =>
                            setColFilters((prev) => ({ ...prev, [col]: e.target.value }))
                          }
                          placeholder="Filtrar…"
                          style={{
                            width: "100%",
                            padding: "0.3rem 0.45rem",
                            borderRadius: 10,
                            border: `1px solid rgba(0,0,0,0.18)`,
                            outline: "none",
                            boxSizing: "border-box",
                            fontSize: "11px",
                            fontFamily: "inherit",
                            background: "#fff",
                            color: "#000",
                          }}
                        />
                      </th>
                    ))}
                  </tr>
                </thead>

                <tbody>
                  {filteredRows.slice(0, 200).map((row, i) => (
                    <tr key={i}>
                      {columns.map((col) => (
                        <td key={col} style={cellStyle(col, row[col], i)}>
                          {renderCell(col, row[col])}
                        </td>
                      ))}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </section>
        )}
      </div>
    </div>
  );
}

// =========================
// COMPONENTES
// =========================
function KpiCard({ theme, label, value, active, tone, onClick }) {
  const tones = {
    total: { bg: theme.brandUltraLight, border: theme.brandLight },
    ok: { bg: theme.ok, border: theme.brandLight },
    warn: { bg: theme.warn, border: theme.brandLight },
    err: { bg: theme.err, border: theme.brandLight },
  };
  const t = tones[tone] || tones.total;

  return (
    <button
      onClick={onClick}
      style={{
        width: "100%",
        minHeight: 110,
        borderRadius: 14,
        padding: "14px 16px",
        border: `2px solid ${active ? theme.brandDark : t.border}`,
        background: t.bg,
        cursor: "pointer",
        boxShadow: theme.shadow,
        display: "flex",
        alignItems: "center",
        justifyContent: "space-between",
        gap: "10px",
        textAlign: "left",
      }}
    >
      <div style={{ display: "flex", flexDirection: "column", gap: 6 }}>
        <div style={{ fontSize: 12, fontWeight: 900, color: theme.brandDark }}>{label}</div>
        <div style={{ fontSize: 30, fontWeight: 1000, color: theme.brandDark, lineHeight: 1 }}>
          {value}
        </div>
      </div>

      <div
        style={{
          width: 44,
          height: 44,
          borderRadius: 12,
          background: "rgba(255,255,255,0.65)",
          border: `1px solid rgba(0,0,0,0.08)`,
          display: "grid",
          placeItems: "center",
          fontSize: 18,
          color: theme.brandDark,
          fontWeight: 900,
        }}
        title="Filtro"
      >
        ⌁
      </div>
    </button>
  );
}

// Gráfico SOLO visual (sin título / sin leyenda / sin total)
function PieOnly({ ok, warn, err, theme }) {
  const total = ok + warn + err;

  // más “premium”: rueda más gruesa
  const size = 190;
  const r = 62;
  const strokeW = 26;

  const cx = size / 2;
  const cy = size / 2;
  const circ = 2 * Math.PI * r;

  const seg = (value) => (total > 0 ? (value / total) * circ : 0);

  const okLen = seg(ok);
  const warnLen = seg(warn);
  const errLen = seg(err);

  const strokeBase = { fill: "transparent", strokeWidth: strokeW, strokeLinecap: "butt" };

  return (
    <div
      style={{
        height: "100%",
        background: theme.cardBg,
        border: `1px solid ${theme.gray}`,
        borderRadius: 14,
        boxShadow: theme.shadow,
        padding: 14,
        display: "grid",
        placeItems: "center",
      }}
    >
      <svg width={size} height={size}>
        {/* base */}
        <circle cx={cx} cy={cy} r={r} style={{ ...strokeBase, stroke: "rgba(0,0,0,0.06)" }} />

        {/* OK */}
        <circle
          cx={cx}
          cy={cy}
          r={r}
          style={{
            ...strokeBase,
            stroke: theme.ok,
            strokeDasharray: `${okLen} ${circ - okLen}`,
            strokeDashoffset: 0,
          }}
          transform={`rotate(-90 ${cx} ${cy})`}
        />

        {/* WARN */}
        <circle
          cx={cx}
          cy={cy}
          r={r}
          style={{
            ...strokeBase,
            stroke: theme.warn,
            strokeDasharray: `${warnLen} ${circ - warnLen}`,
            strokeDashoffset: -okLen,
          }}
          transform={`rotate(-90 ${cx} ${cy})`}
        />

        {/* ERR */}
        <circle
          cx={cx}
          cy={cy}
          r={r}
          style={{
            ...strokeBase,
            stroke: theme.err,
            strokeDasharray: `${errLen} ${circ - errLen}`,
            strokeDashoffset: -(okLen + warnLen),
          }}
          transform={`rotate(-90 ${cx} ${cy})`}
        />
      </svg>
    </div>
  );
}

export default App;
