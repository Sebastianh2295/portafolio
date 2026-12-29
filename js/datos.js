/* Capa de acceso a datos: la ÚNICA parte de la app que habla con Excel.
   Tres modos de conexión, misma interfaz:
   - panel:   la app corre en el panel lateral de Excel y usa Office.js directo.
   - ventana: la app corre en la ventana grande y le pide los datos al panel (puente).
   - demo:    la app se abre fuera de Excel y usa datos de prueba en memoria. */
/* global Excel, Office */
(function () {
  // Tablas que la app espera. Si falta alguna, se crea sola (hoja + tabla con encabezados).
  const ESTRUCTURA = {
    Proyectos: null, Hitos: null, Seguimientos: null, Riesgos: null, Usuarios: null, Catalogos: null,
    Compromisos: ["ID_Compromiso", "ID_Proyecto", "ID_Seguimiento", "Compromiso", "Responsable", "Fecha_Compromiso", "Estado", "Fecha_Cierre", "Registrado_Por"],
    // Archivos (actas en PDF) guardados por partes en una hoja oculta. No se lee con leerTodo por su tamaño.
    Archivos: ["ID_Archivo", "Parte", "Total", "Nombre", "Tipo", "Datos"],
    // Hilo de comentarios de cada compromiso, hasta cerrarlo.
    Comentarios: ["ID_Comentario", "ID_Compromiso", "ID_Proyecto", "Fecha_Hora", "Autor", "Texto"],
    // Personas clave de cada proyecto (Sponsor, Líder funcional, Product Owner…). El rol sale del catálogo Rol_Stakeholder.
    Stakeholders: ["ID_Stakeholder", "ID_Proyecto", "Rol", "Nombre", "Cargo", "Area", "Correo", "Telefono", "ID_Proveedor"],
    // Maestro de proveedores; cada proyecto guarda los suyos en Proyectos.Proveedores.
    Proveedores: ["ID_Proveedor", "Nombre", "NIT", "Servicio", "Contacto", "Correo", "Telefono", "Activo"],
    // Tickets de la plataforma helpdesk asociados a cada proyecto.
    Tickets: ["ID_Ticket", "ID_Proyecto", "Numero", "Titulo", "Estado", "Prioridad", "Registrado_Por", "Fecha_Registro"],
    // Control de cambios (alcance, tiempo, costo, recursos) con aprobación.
    Cambios: ["ID_Cambio", "ID_Proyecto", "Fecha", "Tipo", "Descripcion", "Justificacion", "Impacto", "Nueva_Fecha_Fin", "Nuevo_Presupuesto", "Estado", "Solicitado_Por", "Decidido_Por", "Fecha_Decision", "Comentario_Decision"],
    // Lecciones aprendidas.
    Lecciones: ["ID_Leccion", "ID_Proyecto", "Fecha", "Categoria", "Tipo", "Situacion", "Leccion", "Recomendacion", "Registrado_Por"],
    // Matriz RACI: una fila por entregable; Asignaciones = JSON { "PM" | ID_Stakeholder: "R" | "A" | "C" | "I" }.
    RACI: ["ID_RACI", "ID_Proyecto", "Entregable", "Asignaciones"],
    // Dependencias: ID_Proyecto depende de Depende_De.
    Dependencias: ["ID_Dependencia", "ID_Proyecto", "Depende_De", "Tipo", "Descripcion"],
    // Directorio único de personas (recursos) del portafolio.
    Recursos: ["ID_Recurso", "Nombre", "Correo", "Cargo", "Area", "Telefono", "ID_Proveedor", "Capacidad", "Activo"],
    // Backlog de demanda: iniciativas asignadas por Gestión de la Demanda (llave: código Almera).
    Demandas: ["ID_Demanda", "Codigo_Almera", "Nombre", "Descripcion", "Beneficio", "Area", "Solicitante", "Sponsor", "Fecha_Recepcion", "Fecha_Deseada", "Tipo", "Categoria", "Tamano", "Obligatorio",
      "Costo_Estimado", "PM_Asignado", "Valor", "Alineacion", "Impacto_Paciente", "Urgencia", "Riesgo_Prio", "Esfuerzo", "Estado", "Fecha_Estado", "Fecha_Decision", "Decidido_Por", "Comentario_Decision", "ID_Proyecto", "Registrado_Por"],
    // Enlaces a documentos de cada proyecto (SharePoint, OneDrive, Teams…), para encontrarlos rápido.
    Documentos: ["ID_Documento", "ID_Proyecto", "Nombre", "URL", "Tipo", "Descripcion", "Registrado_Por", "Fecha_Registro"],
    // Líneas base del proyecto (LB0 = original; cada re-planeación aprobada crea una nueva).
    // Recomendaciones del Analista PMO que se marcaron como hechas o se descartaron (con motivo).
    Recomendaciones: ["ID_Rec", "ID_Proyecto", "Clave", "Huella", "Titulo", "Estado", "Motivo", "Fecha", "Registrado_Por"],
    LineasBase: ["ID_LB", "ID_Proyecto", "Numero", "Fecha", "Fecha_Inicio", "Fecha_Fin", "Presupuesto", "Motivo", "ID_Cambio", "Registrado_Por"],
    // Cronograma importado (Planner en Excel o MS Project en XML): una fila por tarea; se reemplaza en cada importación.
    Tareas: ["ID_Tarea", "ID_Proyecto", "Orden", "EDT", "Nivel", "Nombre", "Grupo", "Inicio", "Fin", "Duracion_Dias", "Pct_Completado", "Hito", "Resumen", "Responsable", "Inicio_Base", "Fin_Base", "Predecesoras", "Origen", "Fecha_Importacion"],
    // Versiones del cronograma (una por cada carga), con su corte, sesión asociada y avance de ese momento.
    Cronogramas: ["ID_Version", "ID_Proyecto", "Numero", "Fecha_Corte", "Fecha_Importacion", "Origen", "Archivo", "ID_Seguimiento", "Tareas", "Avance_Real", "Avance_Plan", "Inicio", "Fin", "Atrasadas", "Hitos", "Nota", "Registrado_Por"],
    // Otras actividades (no de proyecto) que consumen capacidad: operación, comités, demanda, ausencias…
    Actividades: ["ID_Actividad", "Correo", "Nombre", "ID_Recurso", "Tipo", "Descripcion", "Dedicacion", "Fecha_Inicio", "Fecha_Fin", "Registrado_Por", "Fecha_Registro"],
    // Beneficios de cada proyecto (valor para la FSFB) y sus mediciones en el tiempo.
    Beneficios: ["ID_Beneficio", "ID_Proyecto", "Dimension", "Importancia", "Beneficio_Esperado", "Valor_FSFB", "Indicador", "Unidad", "Tipo_Medida", "Linea_Base", "Meta", "Medir_Desde", "Fecha_Meta", "Frecuencia_Medicion", "Dueno", "Registrado_Por", "Fecha_Registro"],
    Mediciones: ["ID_Medicion", "ID_Beneficio", "ID_Proyecto", "Fecha", "Valor", "Comentario", "Registrado_Por"],
    // Agenda de seguimiento: sesiones recurrentes de cada proyecto (días L-V, hora, duración).
    Agenda: ["ID_Sesion", "ID_Proyecto", "Tipo", "Dias", "Frecuencia", "Hora", "Duracion_Min", "Lugar", "Participantes", "Desde", "Hasta", "Activa", "Registrado_Por"],
    // Esfuerzo: dailies ✓/✕ y registros rápidos (reuniones no agendadas, gestiones). Minutos por persona, día y proyecto (vacío = gestión general).
    Esfuerzo: ["ID_Esfuerzo", "Fecha", "Correo", "Nombre", "ID_Proyecto", "Tipo", "Minutos", "Origen", "ID_Sesion", "Nota", "Registrado_Por", "Fecha_Registro", "Estado", "Motivo", "Fecha_Nueva"],
    // «Mi semana»: horas por persona, semana (lunes) y fila (proyecto, _GEST o _OTRAS). Solo se guardan las editadas y, al cerrar, toda la semana.
    HorasSemana: ["ID_Fila", "Fecha_Semana", "Correo", "Nombre", "Fila", "L", "M", "X", "J", "V", "Editadas", "Actualizado_Por", "Actualizado_El"],
    CierresSemana: ["ID_Cierre", "Fecha_Semana", "Correo", "Nombre", "Horas", "Disponible", "Cerrada_El", "Cerrada_Por"],
    // Sugerencias de mejora de la app (cualquier usuario las registra; Admin/PMO las gestionan).
    Sugerencias: ["ID_Sugerencia", "Fecha_Hora", "Usuario", "Modulo", "Contexto", "ID_Proyecto", "Tipo", "Prioridad", "Descripcion", "URL_Referencia", "Adjuntos", "Estado", "Respuesta", "Version_App", "Version_Implementada", "Actualizado_Por", "Actualizado_El"],
    // Registro de auditoría: quién cambió qué y cuándo.
    Auditoria: ["Fecha_Hora", "Usuario", "Tabla", "ID_Registro", "ID_Proyecto", "Accion", "Detalle"],
    // Filtros guardados por cada usuario (y los que Admin/PMO comparten con todos).
    Filtros: ["ID_Filtro", "Usuario", "Nombre", "PM", "Proyecto", "Estado", "Metodologia", "Semaforo", "Texto", "Predeterminado", "Compartido"],
  };
  const SOLO_BAJO_DEMANDA = ["Archivos", "Auditoria"];
  const HOJAS_OCULTAS = ["Archivos"];
  const TABLAS = Object.keys(ESTRUCTURA);
  // Columnas agregadas en versiones posteriores: si faltan en el Excel, se crean al final de la tabla.
  const COLUMNAS_NUEVAS = {
    Proyectos: ["URL_Repositorio", "URL_Documentos", "Proveedores", "Codigo_Almera", "Dedicacion_PM", "Fecha_Fin_Base", "Presupuesto_Base", "Fecha_Inicio_Base", "Valor", "Urgencia", "Riesgo_Prio", "Esfuerzo", "Alineacion", "Impacto_Paciente", "Cronograma_Origen", "Cronograma_Archivo", "Cronograma_Fecha", "Cronograma_Por", "Beneficio_Esperado", "Valor_FSFB", "Nivel_Valor", "Impacto_Valor", "Meta_Cumplimiento", "Tolerancia_Dias", "Fecha_Estado", "Causa_Desviacion", "Detalle_Desviacion", "Plan_Accion", "Responsable_Plan", "ID_Recurso_Plan", "Tipo_Proyecto", "Objetivo", "Alcance", "URL_Epica", "Epica_Archivo", "Categoria_Proyecto"],
    Stakeholders: ["Dedicacion", "ID_Recurso"],
    Riesgos: ["ID_Seguimiento", "Origen", "Fecha_Identificacion"],
    Seguimientos: ["Fecha_Acta", "URL_Acta", "Acta_Archivo", "Ejecutado", "Avance_Planeado", "Tipo_Sesion", "Nombre_Sesion", "Duracion_Min", "Preparacion_Min", "ID_Sesion"],
    Recursos: ["Tarifa_Hora"],
    Agenda: ["Correo", "Titulo", "Fila", "Hecha_Con", "Exige_Acta", "Cuenta_Estado", "Suma_Horas", "Reprograma_De"],
    Esfuerzo: ["Estado", "Motivo", "Fecha_Nueva"],
    Compromisos: ["Correo_Responsable", "Dias_Alerta", "ID_Recurso", "Fecha_Creacion", "Plazo", "Plazo_Ref"],
    Comentarios: ["Adjuntos", "Editado_El"],
    Cambios: ["Numero_CC", "URL_Documento"],
    Tareas: ["ID_Version", "ID_Externo"],
    Cronogramas: ["Archivo_Guardado", "Compactada"],
  };
  const COLS_FECHA = ["Inicio", "Fin", "Inicio_Base", "Fin_Base", "Fecha_Importacion", "Cronograma_Fecha", "Fecha_Inicio_Base", "Fecha_Creacion", "Editado_El", "Fecha_Recepcion", "Fecha_Deseada", "Fecha_Estado", "Fecha_Identificacion", "Fecha_Fin_Base", "Nueva_Fecha_Fin", "Fecha_Decision", "Fecha", "Fecha_Registro", "Fecha_Inicio", "Fecha_Fin_Plan", "Actualizado_El", "Fecha_Plan", "Fecha_Real", "Fecha_Corte", "Fecha_Compromiso", "Fecha_Cierre", "Fecha_Acta"];

  const ES_COL_FECHA = /(^|_)(Fecha|Inicio|Fin|Corte)(_|$)|_El$/;
  // Excel puede convertir "2026-09-28" en número de serie; aquí se devuelve a texto ISO.
  const serialAISO = (v) => new Date(Math.round((v - 25569) * 86400000)).toISOString().slice(0, 10);
  function normalizar(col, v) {
    if (v === null || v === undefined) return "";
    if (col === "Fecha_Hora" && typeof v === "number" && v > 20000) return new Date(Math.round((v - 25569) * 86400000)).toISOString().slice(0, 16).replace("T", " ");
    // Cualquier columna de fecha (también las que se agreguen después: Fecha_*, *_Fin, Inicio, *_Base…).
    if (typeof v === "number" && v > 20000 && v < 90000 && (COLS_FECHA.includes(col) || ES_COL_FECHA.test(col))) return serialAISO(v);
    return v;
  }
  const vacia = (fila) => fila.every((c) => c === "" || c === null);
  const letra = (n) => { let s = ""; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; };
  const coincide = (cols, fila, criterios) => Object.entries(criterios).every(([k, v]) => String(fila[cols.indexOf(k)]) === String(v));

  async function crearTablasFaltantes(ctx, existentes) {
    const faltantes = TABLAS.filter((n) => !existentes.includes(n) && ESTRUCTURA[n]);
    if (!faltantes.length) return;
    for (const n of faltantes) {
      let hoja = ctx.workbook.worksheets.getItemOrNullObject(n);
      await ctx.sync();
      if (hoja.isNullObject) hoja = ctx.workbook.worksheets.add(n);
      const cols = ESTRUCTURA[n];
      const rango = hoja.getRange(`A1:${letra(cols.length)}1`);
      rango.values = [cols];
      const t = hoja.tables.add(rango, true);
      t.name = n;
      if (HOJAS_OCULTAS.includes(n)) hoja.visibility = "Hidden";
    }
    await ctx.sync();
  }

  async function crearColumnasFaltantes(ctx) {
    const cabeceras = Object.keys(COLUMNAS_NUEVAS).map((n) => ({ n, h: ctx.workbook.tables.getItem(n).getHeaderRowRange().load("values") }));
    await ctx.sync();
    let cambios = false;
    for (const { n, h } of cabeceras) {
      const existentes = h.values[0];
      for (const col of COLUMNAS_NUEVAS[n]) if (!existentes.includes(col)) { ctx.workbook.tables.getItem(n).columns.add(null, null, col); cambios = true; }
    }
    if (cambios) await ctx.sync();
  }

  let estructuraRevisada = false;   // tablas y columnas faltantes: se revisan solo en la primera lectura
  const bufferArchivos = new Map();
  const OpsExcel = {
    // Prueba rápida de conexión con el libro.
    async ping() {
      return Excel.run(async (ctx) => {
        const wb = ctx.workbook;
        try { wb.load("name"); await ctx.sync(); return { libro: wb.name || "" }; }
        catch (e) { const h = wb.worksheets.load("items/name"); await ctx.sync(); return { libro: "", hojas: h.items.length }; }
      });
    },
    async leerTodo() {
      return Excel.run(async (ctx) => {
        const lista = ctx.workbook.tables.load("items/name");
        await ctx.sync();
        let existentes = lista.items.map((t) => t.name);
        if (!estructuraRevisada || TABLAS.some((n) => !existentes.includes(n) && ESTRUCTURA[n])) {
          try { await crearTablasFaltantes(ctx, existentes); existentes = TABLAS; await crearColumnasFaltantes(ctx); estructuraRevisada = true; }
          catch (e) { /* usuario sin permiso de edición: se lee lo que exista */ }
        }
        // Se lee por grupos de tablas (peticiones más pequeñas: Excel en línea falla con respuestas muy grandes).
        const nombres = TABLAS.filter((n) => existentes.includes(n) && !SOLO_BAJO_DEMANDA.includes(n));
        const res = Object.fromEntries(TABLAS.filter((n) => !SOLO_BAJO_DEMANDA.includes(n)).map((n) => [n, []]));
        for (let g = 0; g < nombres.length; g += 5) {
          const cargas = nombres.slice(g, g + 5).map((n) => {
            const t = ctx.workbook.tables.getItem(n);
            return { n, h: t.getHeaderRowRange().load("values"), b: t.getDataBodyRange().load("values") };
          });
          await ctx.sync();
          for (const { n, h, b } of cargas) {
            const cols = h.values[0];
            res[n] = b.values.filter((r) => !vacia(r)).map((r) => Object.fromEntries(cols.map((k, i) => [k, normalizar(k, r[i])])));
          }
        }
        return res;
      });
    },

    // Lee una tabla que no se carga con leerTodo (p. ej. Auditoria).
    async leerTabla(nombre) {
      return Excel.run(async (ctx) => {
        const t = ctx.workbook.tables.getItemOrNullObject(nombre);
        await ctx.sync();
        if (t.isNullObject) return [];
        const h = t.getHeaderRowRange().load("values"), b = t.getDataBodyRange().load("values");
        await ctx.sync();
        const cols = h.values[0];
        return b.values.filter((r) => !vacia(r)).map((r) => Object.fromEntries(cols.map((k, i) => [k, normalizar(k, r[i])])));
      });
    },

    // Agrega una o varias filas en una sola operación.
    async agregarFilas(tabla, objs) {
      return Excel.run(async (ctx) => {
        const t = ctx.workbook.tables.getItem(tabla);
        const h = t.getHeaderRowRange().load("values");
        const b = t.getDataBodyRange().load("rowCount");               // solo el conteo: no se lee toda la tabla
        await ctx.sync();
        const filas = objs.map((obj) => h.values[0].map((k) => (obj[k] === undefined || obj[k] === null ? "" : obj[k])));
        let primeraVacia = false;
        if (b.rowCount === 1) { const r0 = b.getRow(0).load("values"); await ctx.sync(); primeraVacia = vacia(r0.values[0]); }
        if (primeraVacia) {                                             // tabla vacía: se usa la fila en blanco
          b.getRow(0).values = [filas[0]];
          if (filas.length > 1) t.rows.add(null, filas.slice(1));
        } else t.rows.add(null, filas);
        await ctx.sync();
        return true;
      });
    },
    async agregarFila(tabla, obj) { return OpsExcel.agregarFilas(tabla, [obj]); },

    // Actualiza varias filas buscándolas por ID (nunca por posición: la tabla pudo ser ordenada).
    async actualizarVarios(tabla, colId, cambiosPorId) {
      return Excel.run(async (ctx) => {
        // Solo se leen los encabezados y la columna ID; se escriben únicamente las celdas que cambian.
        const t = ctx.workbook.tables.getItem(tabla);
        const h = t.getHeaderRowRange().load("values");
        const ids = t.columns.getItem(colId).getDataBodyRange().load("values");
        await ctx.sync();
        const cols = h.values[0];
        const cuerpo = t.getDataBodyRange();
        for (const { id, cambios } of cambiosPorId) {
          const idx = ids.values.findIndex((r) => String(r[0]) === String(id));
          if (idx < 0) throw new Error(`No se encontró ${id} en ${tabla}. Recargue e intente de nuevo.`);
          const fila = cuerpo.getRow(idx);
          cols.forEach((k, i) => { if (k in cambios) fila.getCell(0, i).values = [[cambios[k] === null || cambios[k] === undefined ? "" : cambios[k]]]; });
        }
        await ctx.sync();
        return true;
      });
    },
    async actualizarPorId(tabla, colId, id, cambios) { return OpsExcel.actualizarVarios(tabla, colId, [{ id, cambios }]); },

    // ---- Archivos por partes (cada celda de Excel admite hasta 32.767 caracteres) ----
    async guardarParte(fila) {
      return Excel.run(async (ctx) => {
        const t = ctx.workbook.tables.getItem("Archivos");
        const cuerpo = t.getDataBodyRange().load("rowCount");
        const h = t.getHeaderRowRange().load("values");
        await ctx.sync();
        const valores = [h.values[0].map((k) => (fila[k] === undefined ? "" : fila[k]))];
        let vacia = false;
        if (cuerpo.rowCount === 1) { const r0 = cuerpo.getRow(0).load("values"); await ctx.sync(); vacia = r0.values[0].every((c) => c === "" || c === null); }
        if (vacia) cuerpo.getRow(0).values = valores; else t.rows.add(null, valores);
        await ctx.sync();
        return true;
      });
    },
    // Archivos grandes: las partes se acumulan en memoria del panel (sin tocar Excel) y luego se escriben
    // todas en una sola operación, por lotes. Antes era una operación de Excel por cada parte.
    async bufferParte(fila) { const l = bufferArchivos.get(fila.ID_Archivo) || []; l[fila.Parte] = fila; bufferArchivos.set(fila.ID_Archivo, l); return true; },
    async escribirPartes(id) {
      const filas = (bufferArchivos.get(id) || []).filter(Boolean);
      if (!filas.length) return 0;
      const n = await Excel.run(async (ctx) => {
        const t = ctx.workbook.tables.getItem("Archivos");
        const h = t.getHeaderRowRange().load("values");
        const cuerpo = t.getDataBodyRange().load("rowCount");
        await ctx.sync();
        const cols = h.values[0];
        let vals = filas.map((f) => cols.map((k) => (f[k] === undefined ? "" : f[k])));
        if (cuerpo.rowCount === 1) {
          const r0 = cuerpo.getRow(0).load("values"); await ctx.sync();
          if (r0.values[0].every((c) => c === "" || c === null)) { cuerpo.getRow(0).values = [vals[0]]; vals = vals.slice(1); }
        }
        const LOTE = 25;   // ~750 KB por envío
        for (let i = 0; i < vals.length; i += LOTE) { if (vals.slice(i, i + LOTE).length) t.rows.add(null, vals.slice(i, i + LOTE)); await ctx.sync(); }
        return filas.length;
      });
      bufferArchivos.delete(id);
      return n;
    },
    async _filasArchivo(ctx, id) {
      const t = ctx.workbook.tables.getItem("Archivos");
      const ids = t.columns.getItem("ID_Archivo").getDataBodyRange().load("values");
      const partes = t.columns.getItem("Parte").getDataBodyRange().load("values");
      await ctx.sync();
      return { t, filas: ids.values.map((r, i) => ({ i, id: String(r[0]), parte: Number(partes.values[i][0]) })).filter((x) => x.id === String(id)) };
    },
    async borrarArchivo(id) { return OpsExcel.borrarArchivos([id]); },
    // Borra todas las partes de uno o varios archivos en una sola operación (antes era una llamada por archivo).
    async borrarArchivos(ids) {
      if (!ids || !ids.length) return 0;
      return Excel.run(async (ctx) => {
        const t = ctx.workbook.tables.getItemOrNullObject("Archivos");
        await ctx.sync();
        if (t.isNullObject) return 0;
        const col = t.columns.getItem("ID_Archivo").getDataBodyRange().load("values");
        await ctx.sync();
        const buscar = new Set(ids.map(String));
        const indices = col.values.map((r, i) => (buscar.has(String(r[0])) ? i : -1)).filter((i) => i >= 0).sort((a, b) => b - a);
        if (!indices.length) return 0;
        let quedan = col.values.length;
        for (const i of indices) {
          if (quedan === 1) { const r = t.getDataBodyRange().getRow(0); r.load("columnCount"); await ctx.sync(); r.values = [Array(r.columnCount).fill("")]; }
          else { t.rows.getItemAt(i).delete(); quedan -= 1; }
        }
        await ctx.sync();
        return indices.length;
      });
    },
    // Qué partes hay guardadas de un archivo (para verificar que quedó completo).
    async partesArchivo(id) {
      return Excel.run(async (ctx) => {
        const t = ctx.workbook.tables.getItemOrNullObject("Archivos");
        await ctx.sync();
        if (t.isNullObject) return [];
        const ids = t.columns.getItem("ID_Archivo").getDataBodyRange().load("values");
        const partes = t.columns.getItem("Parte").getDataBodyRange().load("values");
        const totales = t.columns.getItem("Total").getDataBodyRange().load("values");
        await ctx.sync();
        return ids.values.map((r, i) => ({ id: String(r[0]), parte: Number(partes.values[i][0]), total: Number(totales.values[i][0]) })).filter((x) => x.id === String(id)).map(({ parte, total }) => ({ parte, total }));
      });
    },
    async leerParte(id, parte) {
      return Excel.run(async (ctx) => {
        const { t, filas } = await OpsExcel._filasArchivo(ctx, id);
        const f = filas.find((x) => x.parte === Number(parte));
        if (!f) throw new Error("No se encontró el acta guardada.");
        const h = t.getHeaderRowRange().load("values");
        const r = t.getDataBodyRange().getRow(f.i).load("values");
        await ctx.sync();
        const fila = Object.fromEntries(h.values[0].map((k, i) => [k, r.values[0][i]]));
        return { Datos: String(fila.Datos || ""), Total: Number(fila.Total) || 1, Nombre: fila.Nombre, Tipo: fila.Tipo };
      });
    },

    // Borra todas las filas cuyo colId esté en ids (de abajo hacia arriba para no mover índices).
    async eliminarFilas(tabla, colId, ids) {
      return Excel.run(async (ctx) => {
        const t = ctx.workbook.tables.getItem(tabla);
        const col = t.columns.getItem(colId).getDataBodyRange().load("values");
        const cuerpo = t.getDataBodyRange().load("columnCount");
        await ctx.sync();
        const buscar = new Set(ids.map(String));
        const idx = col.values.map((r, i) => (buscar.has(String(r[0])) ? i : -1)).filter((i) => i >= 0);
        if (!idx.length) return 0;
        const total = col.values.length, todas = idx.length === total;
        // Filas seguidas se borran como un solo bloque (borrar cientos de filas una a una hace fallar a Excel en línea).
        const bloques = [];
        idx.sort((a, b) => a - b).forEach((i) => { const u = bloques[bloques.length - 1]; if (u && i === u[0] + u[1]) u[1] += 1; else bloques.push([i, 1]); });
        bloques.reverse();                                              // de abajo hacia arriba: los índices de arriba no cambian
        let ops = 0;
        for (const [ini, n] of bloques) {
          let a = ini, c = n;
          if (todas && a === 0) { a = 1; c = n - 1; }                   // la tabla no puede quedar sin filas: la primera se deja en blanco
          if (c > 0) { t.getDataBodyRange().getRow(a).getResizedRange(c - 1, 0).delete(Excel.DeleteShiftDirection.up); ops += 1; }
          if (ops >= 20) { await ctx.sync(); ops = 0; }
        }
        if (todas) t.getDataBodyRange().getRow(0).values = [Array(cuerpo.columnCount).fill("")];
        await ctx.sync();
        return idx.length;
      });
    },

    // Borra la fila cuyas columnas coinciden con todos los criterios ({ Lista: "Fase", Valor: "Cierre" }).
    async eliminarFila(tabla, criterios) {
      return Excel.run(async (ctx) => {
        const t = ctx.workbook.tables.getItem(tabla);
        const h = t.getHeaderRowRange().load("values");
        const b = t.getDataBodyRange().load("values");
        await ctx.sync();
        const cols = h.values[0];
        const idx = b.values.findIndex((r) => coincide(cols, r, criterios));
        if (idx < 0) throw new Error(`No se encontró el registro en ${tabla}. Recargue e intente de nuevo.`);
        if (b.values.length === 1) b.values = [cols.map(() => "")]; // una tabla de Excel no puede quedar sin filas
        else t.rows.getItemAt(idx).delete();
        await ctx.sync();
        return true;
      });
    },
  };

  // Reintentos ante fallas pasajeras de Excel en línea (servidor ocupado, libro bloqueado por otra persona que edita, límites de uso).
  // Las lecturas se reintentan siempre; las escrituras solo cuando Excel avisa que no aplicó el cambio (bloqueo o límite).
  const espera = (ms) => new Promise((r) => setTimeout(r, ms));
  const txtErr = (e) => `${(e && e.code) || ""} ${(e && e.message) || ""}`;
  const pasajera = (e) => /GeneralException|InternalError|ServiceNotAvailable|RequestAborted|ActivityLimitReached|EditModeCannotAcquireLock|Conflict|timeout|try again|vuelva a intentar|inténtelo de nuevo/i.test(txtErr(e));
  const noAplicada = (e) => /EditModeCannotAcquireLock|ActivityLimitReached|ServiceNotAvailable/i.test(txtErr(e));
  const LECTURAS = ["ping", "leerTodo", "leerTabla", "partesArchivo", "leerParte"];
  Object.keys(OpsExcel).forEach((op) => {
    const f = OpsExcel[op];
    if (typeof f !== "function") return;
    OpsExcel[op] = async (...a) => {
      for (let i = 0; ; i += 1) {
        try { return await f(...a); }
        catch (e) {
          const reintentar = i < 2 && (LECTURAS.includes(op) ? pasajera(e) : noAplicada(e));
          if (!reintentar) { if (e && e.code && !String(e.message || "").includes(e.code)) e.message = `${e.message || "Error de Excel"} [${e.code}]`; throw e; }
          await espera(800 * (i + 1) * (i + 1));
        }
      }
    };
  });

  function demo() {
    const db = JSON.parse(JSON.stringify(window.DEMO_DATA || {}));
    TABLAS.forEach((n) => { db[n] = db[n] || []; });
    const copia = (x) => JSON.parse(JSON.stringify(x));
    const buscar = (tabla, colId, id) => {
      const r = db[tabla].find((x) => String(x[colId]) === String(id));
      if (!r) throw new Error(`No se encontró ${id} en ${tabla}.`);
      return r;
    };
    const archivos = {};
    const api = {
      async ping() { return { libro: "Demostración" }; },
      async leerTodo() { const r = copia(db); SOLO_BAJO_DEMANDA.forEach((n) => delete r[n]); return r; },
      async leerTabla(nombre) { return copia(db[nombre] || []); },
      async guardarParte(f) { (archivos[f.ID_Archivo] = archivos[f.ID_Archivo] || [])[f.Parte] = copia(f); return true; },
      async bufferParte(f) { (archivos[f.ID_Archivo] = archivos[f.ID_Archivo] || [])[f.Parte] = copia(f); return true; },
      async escribirPartes(id) { return (archivos[id] || []).filter(Boolean).length; },
      async borrarArchivo(id) { delete archivos[id]; return true; },
      async borrarArchivos(ids) { ids.forEach((id) => delete archivos[id]); return ids.length; },
      async partesArchivo(id) { return (archivos[id] || []).filter(Boolean).map((f) => ({ parte: Number(f.Parte), total: Number(f.Total) })); },
      async leerParte(id, parte) { const f = (archivos[id] || [])[parte]; if (!f) throw new Error("En modo demostración el acta solo existe mientras la página está abierta."); return f; },
      async agregarFilas(tabla, objs) { db[tabla].push(...copia(objs)); return true; },
      async agregarFila(tabla, obj) { return api.agregarFilas(tabla, [obj]); },
      async actualizarVarios(tabla, colId, lista) { lista.forEach(({ id, cambios }) => Object.assign(buscar(tabla, colId, id), copia(cambios))); return true; },
      async actualizarPorId(tabla, colId, id, cambios) { return api.actualizarVarios(tabla, colId, [{ id, cambios }]); },
      async eliminarFilas(tabla, colId, ids) {
        const buscar = new Set(ids.map(String));
        const antes = db[tabla].length;
        db[tabla] = db[tabla].filter((r) => !buscar.has(String(r[colId])));
        return antes - db[tabla].length;
      },
      async eliminarFila(tabla, criterios) {
        const i = db[tabla].findIndex((r) => Object.entries(criterios).every(([k, v]) => String(r[k]) === String(v)));
        if (i < 0) throw new Error(`No se encontró el registro en ${tabla}.`);
        db[tabla].splice(i, 1);
        return true;
      },
    };
    return api;
  }

  // Las operaciones contra Excel se ejecutan de a una (en fila): varias a la vez hacían que Excel en la web se quedara pegado.
  let cola = Promise.resolve();
  function enCola(op, fn) {
    const limite = op === "leerTodo" || op === "leerTabla" || op === "escribirPartes" ? 180000 : 60000;
    const p = cola.then(() => new Promise((res, rej) => {
      const t = setTimeout(() => rej(new Error("Excel tardó demasiado en responder. Intente de nuevo; si persiste, cierre y abra el complemento.")), limite);
      Promise.resolve().then(fn).then((v) => { clearTimeout(t); res(v); }, (e) => { clearTimeout(t); rej(e); });
    }));
    cola = p.catch(() => {});
    return p;
  }
  const OPERACIONES = ["ping", "leerTodo", "leerTabla", "agregarFila", "agregarFilas", "actualizarPorId", "actualizarVarios", "eliminarFila", "eliminarFilas", "guardarParte", "bufferParte", "escribirPartes", "borrarArchivo", "borrarArchivos", "partesArchivo", "leerParte"];

  async function puente() {
    let seq = 0;
    const pendientes = new Map();
    await new Promise((listo) => {
      Office.context.ui.addHandlerAsync(Office.EventType.DialogParentMessageReceived, (arg) => {
        let m;
        try { m = JSON.parse(arg.message); } catch (e) { return; }
        const p = pendientes.get(m.id);
        if (!p) return;
        pendientes.delete(m.id);
        clearTimeout(p.t);
        if (m.ok) p.res(m.result); else p.rej(new Error(m.error));
      }, () => listo());
    });
    const llamar = (op, args = [], ms) => new Promise((res, rej) => {
      const id = ++seq;
      const t = setTimeout(() => {
        pendientes.delete(id);
        rej(new Error("Excel no respondió. Usa «Reconectar con Excel»; si sigue igual, abre de nuevo el portafolio desde el panel lateral."));
      }, ms || (op === "leerTodo" || op === "leerTabla" || op === "escribirPartes" ? 200000 : 90000));
      pendientes.set(id, { res, rej, t });
      try { Office.context.ui.messageParent(JSON.stringify({ id, op, args })); }
      catch (e) { clearTimeout(t); pendientes.delete(id); rej(new Error("Se perdió la conexión con el panel lateral de Excel.")); }
    });
    const api = Object.fromEntries(OPERACIONES.map((op) => [op, (...a) => llamar(op, a)]));
    api.ping = () => llamar("ping", [], 15000);
    // Reconectar: se cancelan los pedidos que quedaron esperando y se vuelve a escuchar al panel.
    api.reiniciar = () => {
      pendientes.forEach((p) => { clearTimeout(p.t); p.rej(new Error("Se canceló por reconexión con Excel.")); });
      pendientes.clear();
      try { Office.context.ui.addHandlerAsync(Office.EventType.DialogParentMessageReceived, (arg) => { let m; try { m = JSON.parse(arg.message); } catch (e) { return; } const p = pendientes.get(m.id); if (!p) return; pendientes.delete(m.id); clearTimeout(p.t); if (m.ok) p.res(m.result); else p.rej(new Error(m.error)); }); } catch (e) { /* ya estaba escuchando */ }
    };
    return api;
  }

  const OpsSerie = () => {
    const api = Object.fromEntries(OPERACIONES.map((op) => [op, (...a) => enCola(op, () => OpsExcel[op](...a))]));
    // Reconectar en el panel: se suelta la fila de operaciones (si una quedó pegada) y se revisa de nuevo la estructura.
    api.reiniciar = () => { cola = Promise.resolve(); estructuraRevisada = false; };
    api.ping = () => OpsExcel.ping();
    return api;
  };

  async function crear(modo) {
    if (modo === "panel") return OpsSerie();
    if (modo === "ventana") return puente();
    return demo();
  }

  window.DATOS = { crear, OpsExcel, OPERACIONES, serie: OpsSerie() };
})();
