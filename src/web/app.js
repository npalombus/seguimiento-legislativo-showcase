/* =========================================================================
   app.js
   ======
   Seguimiento Legislativo (pywebview)
   Capa de COMPORTAMIENTO para index.html (archivo 1) + styles.css (archivo 2).

   No toca Python ni el motor. Solo:
     - expone window.on* que el bridge invoca (Python -> JS),
     - llama window.pywebview.api.* (JS -> Python),
     - dibuja la UI a partir del dict de resultado (NUNCA del log).

   Si window.pywebview no existe (abierto en un navegador normal), no revienta:
   anima, traduce, cambia de tema y, al pulsar "Actualizar", corre una
   simulación local para previsualizar el feed y el resumen.

   Secciones:
     1.  Estado y helpers
     2.  Textos dinámicos (i18n del contenido generado)
     3.  Iconos SVG inline
     4.  Bridge: guardas y llamadas (JS -> Python)
     5.  Handlers del bridge (Python -> JS): onLog/onProgress/onDone/onError/onConfig
     6.  Conteo ascendente y progreso
     7.  Feed del dashboard + filas de error
     8.  Resumen
     9.  Navegación entre pantallas
     10. Menú, tema e idioma
     11. Splash
     12. Simulación local (preview sin bridge)
     13. Inicialización
   ========================================================================= */

(function () {
  "use strict";

  /* -----------------------------------------------------------------------
     1. ESTADO Y HELPERS
     ----------------------------------------------------------------------- */

  let lang = "es";              // idioma activo de la UI
  let themeMode = "dark";       // light | dark | system (oscuro = héroe)
  let lastResult = null;        // último dict de resultado (alimenta el resumen)
  let totalBills = null;        // total de boletines, conocido al terminar
  let isRunning = false;        // hay una actualización en curso
  let summaryTiles = [];        // [{el, target}] para el conteo de los tiles del resumen
  const ctaOrig = {};           // textos originales del CTA (es/en) para restaurar

  // Cola de chips (flujo "agregar boletines" multi-bill).
  let chipQueue = [];           // [{id, numero, prefijo, estado, el}] — estado "checking"|"valido"
  let chipSeq = 0;              // contador para ids únicos "c0","c1",…
  let chipRejectTimer = null;   // auto-ocultado del drop-down de rechazo

  const AUTO_JUMP_DELAY = 1400; // ms tras onDone antes de saltar al resumen
  const FEED_STAGGER = 0.3;     // s entre filas del feed (spec)
  const mqlDark = window.matchMedia("(prefers-color-scheme: dark)");

  const byId = (id) => document.getElementById(id);

  function makeEl(tag, className, text) {
    const e = document.createElement(tag);
    if (className) e.className = className;
    if (text != null) e.textContent = text;
    return e;
  }

  // Prefijo numérico de un boletín, MISMA regla que senado_core.extract_numeric_boletin
  // (solo dígitos iniciales): "16552-12"->"16552", "13828-19-S"->"13828", basura->null.
  // Así el dedup del cliente coincide con el del motor (bridge).
  function prefijoBoletin(s) {
    const m = String(s == null ? "" : s).trim().match(/^(\d+)/);
    return m ? m[1] : null;
  }

  // De una ruta absoluta deja solo "<carpeta> / <archivo>" (últimos 2 segmentos),
  // p.ej. ".../Respaldos/MV_..._respaldo.xlsx" -> "Respaldos / MV_..._respaldo.xlsx".
  function backupCorto(ruta) {
    if (!ruta) return "";
    const partes = String(ruta).split(/[\\/]+/).filter(Boolean);
    if (partes.length >= 2) return partes[partes.length - 2] + " / " + partes[partes.length - 1];
    return partes[partes.length - 1] || "";
  }

  // Número seguro y redondeado (todo número mostrado pasa por aquí).
  const num = (x) => Math.round(Number(x) || 0);

  const prefersReducedMotion = () =>
    window.matchMedia("(prefers-reduced-motion: reduce)").matches;

  // Ejecuta cb cuando termina la transición de max-height del elemento (la
  // propiedad más larga; opacity termina antes y no debe cortar la animación),
  // con respaldo por timeout si transitionend no dispara (reduced-motion, etc.).
  // Patrón robusto: nunca se queda colgado.
  function afterTransition(el, cb, fallbackMs) {
    let done = false;
    const finish = () => {
      if (done) return;
      done = true;
      el.removeEventListener("transitionend", onEnd);
      cb();
    };
    const onEnd = (e) => {
      if (e.target === el && e.propertyName === "max-height") finish();
    };
    el.addEventListener("transitionend", onEnd);
    setTimeout(finish, fallbackMs || 520);   // > 0.45s del max-height de expansión
  }

  // Oculta el panel verde #agregar-resultado con colapso animado (mismo patrón que
  // chip-reject / banner de error): quita .is-shown AHORA para que max-height/opacity
  // animen a 0, y DIFIERE el teardown duro (hidden=true + innerHTML="") al transitionend
  // de max-height vía afterTransition. Si está ya oculto, teardown directo (no hay
  // transición que esperar). Guard: si algo lo re-mostró mientras colapsaba (vuelve
  // .is-shown), se cancela el teardown para no borrar contenido nuevo.
  function hideAgregarPanel() {
    const panel = byId("agregar-resultado");
    if (!panel) return;
    if (panel.hidden) {                       // ya oculto: sin transición, limpiar directo
      panel.classList.remove("is-shown");
      panel.innerHTML = "";
      return;
    }
    panel.classList.remove("is-shown");       // arranca el colapso (max-height/opacity -> 0)
    afterTransition(panel, () => {
      if (panel.classList.contains("is-shown")) return;  // se re-mostró: no destruir
      panel.hidden = true;
      panel.innerHTML = "";
    }, 480);
  }

  // Anima la altura MEDIDA de un elemento (no un max-height fijo): cada elemento
  // usa su altura REAL, así filas altas y bajas se sienten idénticas (sin "rango
  // muerto" de un cap grande). opening=true expande 0 -> scrollHeight; false
  // colapsa altura-real -> 0. Timing direccional de la spec: al cerrar la opacity
  // sale antes que la altura. Respeta prefers-reduced-motion (instantáneo, estado
  // final correcto). cap (opcional) limita la altura animada (p. ej. #log = 160).
  function animateHeight(el, opening, opts) {
    opts = opts || {};
    const cap = opts.cap || 0;                 // 0 = sin tope (usa scrollHeight real)
    const done = opts.onFinish || function () {};

    // Padding vertical de reposo (del CSS). Se anima junto con max-height para que
    // el elemento alcance 0 REAL: max-height:0 NO puede comprimir su propio padding,
    // así que sin esto el cierre se "atasca" a la altura del padding (#log con
    // padding 12/12 quedaba colgado ~24px). Limpiamos primero el inline para leer
    // el valor real del CSS (un cierre previo pudo dejar los paddings en 0).
    el.style.paddingTop = "";
    el.style.paddingBottom = "";
    const cs = getComputedStyle(el);
    const padTop = cs.paddingTop;
    const padBot = cs.paddingBottom;

    if (prefersReducedMotion()) {
      // sin animación: estado final correcto e inmediato
      el.style.transition = "";
      el.style.overflow = "";
      el.style.opacity = "";
      if (opening) {
        el.style.maxHeight = "";
        el.style.paddingTop = "";
        el.style.paddingBottom = "";
      } else {
        el.style.maxHeight = "0px";
        el.style.paddingTop = "0px";
        el.style.paddingBottom = "0px";
      }
      done();
      return;
    }

    // misma curva de la spec; COLAPSO funde la opacity más rápido que la altura.
    // El padding se anima en sincronía con max-height para llegar a 0 real.
    const EXP = "max-height 0.45s cubic-bezier(0.3, 0.8, 0.3, 1), " +
                "opacity 0.35s cubic-bezier(0.3, 0.8, 0.3, 1), " +
                "padding 0.45s cubic-bezier(0.3, 0.8, 0.3, 1)";
    const COL = "max-height 0.4s cubic-bezier(0.3, 0.8, 0.3, 1), " +
                "opacity 0.18s cubic-bezier(0.3, 0.8, 0.3, 1), " +
                "padding 0.4s cubic-bezier(0.3, 0.8, 0.3, 1)";

    el.style.overflow = "hidden";
    el.style.transition = "none";              // ancla el estado inicial sin animar

    if (opening) {
      // medir con el padding de reposo presente (scrollHeight lo incluye)
      let target = el.scrollHeight;            // altura REAL = contenido + padding
      if (cap) target = Math.min(target, cap);
      // estado inicial: colapsado y SIN padding (para que el padding también entre)
      el.style.maxHeight = "0px";
      el.style.opacity = "0";
      el.style.paddingTop = "0px";
      el.style.paddingBottom = "0px";
      void el.offsetHeight;                    // reflow: fija el "desde" (0, sin padding)
      el.style.transition = EXP;
      el.style.maxHeight = target + "px";
      el.style.opacity = "1";
      el.style.paddingTop = padTop;            // 0 -> reposo (no "popea")
      el.style.paddingBottom = padBot;
      afterTransition(el, () => {
        // reposo abierto: soltar al CSS (#log: 160 + scroll / error: cap amplio)
        el.style.transition = "";
        el.style.maxHeight = "";
        el.style.opacity = "";
        el.style.overflow = "";
        el.style.paddingTop = "";
        el.style.paddingBottom = "";
        done();
      });
    } else {
      let current = el.scrollHeight;           // altura REAL actual (incluye padding)
      if (cap) current = Math.min(current, cap);
      el.style.maxHeight = current + "px";
      el.style.opacity = "1";
      el.style.paddingTop = padTop;            // "desde" explícito = padding de reposo
      el.style.paddingBottom = padBot;
      void el.offsetHeight;                    // reflow desde la altura/padding medidos
      el.style.transition = COL;
      el.style.maxHeight = "0px";
      el.style.opacity = "0";
      el.style.paddingTop = "0px";             // reposo -> 0 (elimina el "piso" de padding)
      el.style.paddingBottom = "0px";
      afterTransition(el, () => {
        // Asentar el cierre SIN reflujo final. Clave del "tirón al final":
        //   1) apagar la transición ANTES del cambio de clase/atributo (done),
        //      para que quitar .is-open / cerrar <details> no re-dispare ninguna
        //      transición sobre el último frame;
        //   2) max-height Y padding quedan fijados en 0 (estado base cerrado) ->
        //      sin salto al quitar .is-open / cerrar <details>.
        el.style.transition = "none";
        done();                        // el llamador quita .is-open / cierra <details>
        void el.offsetHeight;          // confirma el estado colapsado en un frame
      });
    }
  }


  /* -----------------------------------------------------------------------
     2. TEXTOS DINÁMICOS
     ----------------------------------------------------------------------- */
  /* El chrome estático ya trae data-es/data-en en el HTML. El contenido que
     genera este archivo lleva además dataset.es/dataset.en, así el cambio de
     idioma (que recorre [data-es]) lo re-traduce sin reconstruir nada.
     NO se traducen: títulos de boletines, estado/urgencia, texto crudo de
     error ni las líneas de log. */

  const STR = {
    es: {
      procesando: "Procesando…",
      pill_actualizado: "Actualizado",
      pill_aldia: "Al día",
      pill_error: "Error",
      error_friendly: "No se pudo actualizar este boletín.",
      error_reassurance: "El dato anterior se conservó. Puede reintentar.",
      empty_title: "Aún no hay resultados",
      empty_sub: "Ejecute una actualización para ver el resumen.",
      empty_btn: "Actualizar ahora",
      block_cambios: "Cambios",
      block_errores: "Errores",
      field_estado: "Estado",
      field_urgencia: "Urgencia",
      field_camara: "Cámara",
      field_comision: "Comisión",
      meta_hoy: "Hoy",
      meta_boletines: "boletines",
      todo_aldia: "Todo al día, sin errores.",
      tile_total: "Total",
      tile_cambios: "Cambios",
      tile_aldia: "Al día",
      tile_errores: "Errores",
      footer_abrir: "Abrir planilla",
      footer_cerrar: "Cerrar",
      badge_nuevo: "Nuevo",
      backup_label: "Respaldo guardado en:",
      agregado_sin_datos: "Número agregado; los datos se completarán en la próxima actualización.",
      agregado_nota: "Los datos disponibles se rellenaron automáticamente. Sin tocar el resto de la planilla.",
    },
    en: {
      procesando: "Processing…",
      pill_actualizado: "Updated",
      pill_aldia: "Up to date",
      pill_error: "Error",
      error_friendly: "This bill could not be updated.",
      error_reassurance: "Previous data was kept. You can retry.",
      empty_title: "No results yet",
      empty_sub: "Run an update to see the summary.",
      empty_btn: "Update now",
      block_cambios: "Changes",
      block_errores: "Errors",
      field_estado: "Status",
      field_urgencia: "Urgency",
      field_camara: "Chamber",
      field_comision: "Committee",
      meta_hoy: "Today",
      meta_boletines: "bills",
      todo_aldia: "Everything up to date, no errors.",
      tile_total: "Total",
      tile_cambios: "Changes",
      tile_aldia: "Up to date",
      tile_errores: "Errors",
      footer_abrir: "Open spreadsheet",
      footer_cerrar: "Close",
      badge_nuevo: "New",
      backup_label: "Backup saved to:",
      agregado_sin_datos: "Number added; data will fill on the next update.",
      agregado_nota: "Available data was filled automatically. The rest of the sheet was left untouched.",
    },
  };

  const tr = (key) => (STR[lang] && STR[lang][key]) || STR.es[key] || key;

  // Marca un elemento como traducible y le pone el texto del idioma actual.
  function setI18n(el, key) {
    el.dataset.es = STR.es[key];
    el.dataset.en = STR.en[key];
    el.textContent = tr(key);
    return el;
  }


  /* -----------------------------------------------------------------------
     3. ICONOS SVG INLINE
     ----------------------------------------------------------------------- */
  /* Mismo render en toda máquina. El escudo lleva el verde de marca (#4FD08A);
     el resto hereda currentColor del contexto. */

  const SVG_SHIELD =
    '<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="#4FD08A" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10z"/><path d="m9 12 2 2 4-4"/></svg>';

  const SVG_CHEVRON =
    '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><path d="m6 9 6 6 6-6"/></svg>';

  const SVG_CLIPBOARD =
    '<svg width="44" height="44" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"><rect x="8" y="2" width="8" height="4" rx="1"/><path d="M16 4h2a2 2 0 0 1 2 2v14a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2V6a2 2 0 0 1 2-2h2"/><path d="M9 12h6"/><path d="M9 16h4"/></svg>';

  const SVG_ALERT =
    '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" style="flex-shrink:0;margin-top:1px"><path d="m21.73 18-8-14a2 2 0 0 0-3.48 0l-8 14A2 2 0 0 0 4 21h16a2 2 0 0 0 1.73-3z"/><path d="M12 9v4"/><path d="M12 17h.01"/></svg>';


  /* -----------------------------------------------------------------------
     4. BRIDGE: GUARDAS Y LLAMADAS (JS -> Python)
     ----------------------------------------------------------------------- */

  const isBridge = () => !!(window.pywebview && window.pywebview.api);

  async function callApi(method, ...args) {
    if (!isBridge()) {
      console.info("[preview] sin bridge, omitido:", method);
      return null;
    }
    try {
      return await window.pywebview.api[method](...args);
    } catch (e) {
      console.error("Error en api." + method, e);
      return null;
    }
  }

  // Examinar -> seleccionar_archivo() => {path, name} | null
  async function onExaminar() {
    if (!isBridge()) {
      console.info("[preview] seleccionar_archivo");
      return;
    }
    const res = await callApi("seleccionar_archivo");
    if (res && res.name) adoptFile(res);
  }

  // Abrir planilla -> abrir_planilla() (dispara y olvida; Python loguea errores)
  function onAbrir() {
    if (!isBridge()) {
      console.info("[preview] abrir_planilla");
      return;
    }
    callApi("abrir_planilla");
  }

  // Adopta un archivo (selección o config recordada).
  function adoptFile(file) {
    const fn = byId("file-name");
    if (fn) {
      fn.textContent = file.name;
      fn.dataset.es = file.name;   // el nombre no se traduce: mismo en ambos idiomas
      fn.dataset.en = file.name;
      fn.classList.add("has-file");
    }
    enablePostFile();
  }

  function enablePostFile() {
    const cta = byId("btn-actualizar");
    const abrir = byId("btn-abrir");
    if (cta) cta.disabled = false;
    if (abrir) {
      abrir.disabled = false;
      abrir.style.opacity = "";
    }
  }


  /* -----------------------------------------------------------------------
     5. HANDLERS DEL BRIDGE (Python -> JS)
     ----------------------------------------------------------------------- */

  // onLog(msg): añade msg + "\n" al <pre> y autoscroll. Nunca se parsea.
  function onLog(msg) {
    const log = byId("log");
    if (!log) return;
    log.textContent += (msg == null ? "" : String(msg)) + "\n";
    log.scrollTop = log.scrollHeight;
  }

  // onProgress(frac): frac 0.0–0.9. Ancho de la barra + contador.
  function onProgress(frac) {
    setProgress(frac);
  }

  // onTotal(n): OPCIONAL. Si el bridge informa el total en vivo, el contador
  //   pasa de "%" a "X de Y". Inofensivo si nunca se llama.
  function onTotal(n) {
    totalBills = num(n);
  }

  // onDone(result): dict completo. Tiles + feed, progreso 100%, salto al resumen.
  function onDone(result) {
    isRunning = false;
    lastResult = result || {};

    const total = num(result && result.total);
    const exitosos = num(result && result.exitosos);
    const errores = num(result && result.errores);
    const cambios = Array.isArray(result && result.cambios) ? result.cambios : [];
    const fallidos = Array.isArray(result && result.fallidos) ? result.fallidos : [];

    const actualizados = cambios.filter((c) => c.cambio === true).length;
    const aldia = Math.max(0, exitosos - actualizados);

    totalBills = total;

    // progreso al 100% (el 1.0 lo pone la UI; Python nunca lo envía)
    setProgressDone(total);

    // feed del dashboard (desde el dict, no desde el log)
    buildDashboardFeed(cambios, fallidos);

    // conteo de los tiles del dashboard
    countUp(document.querySelector("#tile-total .tile-num"), total);
    countUp(document.querySelector("#tile-actualizados .tile-num"), actualizados);
    countUp(document.querySelector("#tile-aldia .tile-num"), aldia);
    countUp(document.querySelector("#tile-errores .tile-num"), errores);

    // CTA de vuelta a la normalidad
    setCtaProcessing(false);
    disableCta(false);

    // resumen y salto automático (bloqueado por spec)
    renderSummary();
    setTimeout(() => {
      navigate("screen-summary");
      playSummaryCountUp();
    }, AUTO_JUMP_DELAY);
  }

  // onError(msg): string en español. Banner + reactivar CTA. NO navega.
  function onError(msg) {
    isRunning = false;
    setCtaProcessing(false);
    disableCta(false);

    const feed = byId("feed");
    if (feed) feed.innerHTML = "";  // quita la fila "Procesando…"
    clearProgress();

    // Si hubo una corrida exitosa antes en esta sesión, repintar los tiles del
    // dashboard con esos últimos datos buenos para que coincidan con el resumen
    // (que sigue mostrando la última corrida exitosa). Sin animación: es una
    // restauración, no una corrida nueva. Si nunca hubo éxito, lastResult es null
    // y los tiles quedan en 0.
    if (lastResult) {
      const r = lastResult;
      const cambios = Array.isArray(r.cambios) ? r.cambios : [];
      const actualizados = cambios.filter((c) => c.cambio === true).length;
      const exitosos = num(r.exitosos);
      const aldia = Math.max(0, exitosos - actualizados);
      const setTile = (sel, v) => {
        const n = document.querySelector(sel);
        if (n) n.textContent = String(v);
      };
      setTile("#tile-total .tile-num", num(r.total));
      setTile("#tile-actualizados .tile-num", actualizados);
      setTile("#tile-aldia .tile-num", aldia);
      setTile("#tile-errores .tile-num", num(r.errores));
    }

    showErrorBanner(msg == null ? "" : String(msg));
  }

  // onConfig(file): {path, name}. Adopta el archivo recordado.
  function onConfig(file) {
    if (!file || !file.name) return;
    adoptFile(file);
  }

  // onRestored(result): {backup_name, fecha}. Rellena y muestra la pantalla de
  // restauración. Paralelo a onDone: navega solo en éxito (el fallo ya va por
  // onError, que muestra el banner y NO navega).
  function onRestored(result) {
    const r = result || {};

    // Datos del motor: NUNCA innerHTML (nombre de archivo / fecha = texto crudo).
    const nameEl = byId("restaurarBackupName");
    if (nameEl) nameEl.textContent = r.backup_name == null ? "" : String(r.backup_name);
    const fechaEl = byId("restaurarFecha");
    if (fechaEl) fechaEl.textContent = r.fecha == null ? "" : String(r.fecha);

    // Marca de tiempo "Hoy · HH:MM" igual que el resumen (hora local actual).
    const tsEl = byId("restaurarTimestamp");
    if (tsEl) {
      const d = new Date();
      const hhmm = String(d.getHours()).padStart(2, "0") + ":" +
                   String(d.getMinutes()).padStart(2, "0");
      tsEl.dataset.es = STR.es.meta_hoy + " · " + hhmm;
      tsEl.dataset.en = STR.en.meta_hoy + " · " + hhmm;
      tsEl.textContent = lang === "en" ? tsEl.dataset.en : tsEl.dataset.es;
    }

    navigate("screenRestaurar");
  }

  // -----------------------------------------------------------------------
  // FLUJO DE CHIPS: agregar uno o varios boletines. Cada chip valida en
  // paralelo contra la API (window.onChipValidado); luego se envía el lote.
  // -----------------------------------------------------------------------

  // Drop-down de rechazo: muestra el motivo (texto de validación, NO traducido)
  // bajo la fila y se oculta solo. Mismo vocabulario de despliegue que la franja
  // verde anterior (max-height/opacity/padding/margin). Defensivo: guarda byId.
  function mostrarRechazo(msg) {
    const span = byId("chip-reject-msg");
    if (span) span.textContent = msg == null ? "" : String(msg);
    const box = byId("chip-reject");
    if (!box) return;
    if (chipRejectTimer) clearTimeout(chipRejectTimer);   // reinicio limpio
    box.style.display = "flex";        // re-mostrar (colapsado: max-height:0 del inline/cierre previo)
    // Doble rAF: deja que el navegador pinte el estado colapsado (from) ANTES de
    // aplicar el estado abierto, para que la transición SÍ corra (igual que el panel
    // verde y el banner). El reflow síncrono no bastaba en este WebView.
    // (sin marginTop: el espacio lo da el gap:14px de .screen; evita el +10px extra)
    requestAnimationFrame(() => {
      requestAnimationFrame(() => {
        box.style.maxHeight = "120px";
        box.style.opacity = "1";
        box.style.paddingTop = "10px";
        box.style.paddingBottom = "10px";
        box.style.marginBottom = "0px";  // revela el gap inferior al abrir
        box.classList.add("is-shown");   // pinta borde/fondo (CSS); colapsado = sin chrome
      });
    });
    chipRejectTimer = setTimeout(() => {
      ocultarRechazo();
      chipRejectTimer = null;
    }, 2600);
  }

  // Resetea el drop-down de rechazo a su estado oculto (igual que el inline inicial).
  function ocultarRechazo() {
    const box = byId("chip-reject");
    if (!box) return;
    box.style.maxHeight = "0";
    box.style.opacity = "0";
    box.style.paddingTop = "0";
    box.style.paddingBottom = "0";
    // Cancela el gap:14px inferior de .screen MIENTRAS colapsa (se anima junto al
    // max-height), así el CTA sube continuo y NO salta al final. Reemplaza el viejo
    // display:none, que reclamaba el gap de golpe (= el "snap"). El -14px va atado al
    // gap de .screen; si cambia ese gap, actualizar aquí.
    box.style.marginBottom = "-14px";
    box.classList.remove("is-shown");   // quita borde/fondo al colapsar
  }

  // Encolar un chip: valida formato + dedup CLIENTE (exacto y por prefijo) y, si
  // pasa, crea el chip en "checking" y dispara la validación del bridge
  // (fire-and-forget). NO deshabilita el input: se pueden encolar más mientras
  // otros validan (ese es el punto del async por chip).
  function encolarChip() {
    const inp = byId("boletin-input");
    const raw = (inp && inp.value ? inp.value : "").trim();
    if (!raw) { mostrarRechazo("Escriba un número."); return; }

    const pref = prefijoBoletin(raw);
    if (pref === null) {
      mostrarRechazo("'" + raw + "' no parece un número de boletín válido.");
      return;
    }

    // Dedup contra la cola pendiente (dos capas, ambas por prefijo). El dedup
    // contra la planilla lo hace el bridge (validar_boletin -> "duplicado").
    if (chipQueue.some((c) => c.numero === raw)) {
      mostrarRechazo(raw + " ya está en la cola.");
      return;
    }
    if (chipQueue.some((c) => c.prefijo === pref)) {
      mostrarRechazo("El boletín " + raw + " ya está en la cola (mismo número que otro).");
      return;
    }

    const id = "c" + (chipSeq++);
    const chip = { id: id, numero: raw, prefijo: pref, estado: "checking", el: null };
    chipQueue.push(chip);
    renderChip(chip);
    if (inp) inp.value = "";

    // Al empezar a encolar chips, limpiar el estado de la corrida anterior:
    // (a) vaciar el #feed → queda :empty → se ocultan feed + etiqueta ACTIVIDAD;
    // (b) ocultar/limpiar el panel verde "agregados" previo (espeja el reset de
    //     iniciarAgregarRellenar) para que no quede colgando bajo los chips nuevos.
    const _feed = byId("feed");
    if (_feed) _feed.innerHTML = "";
    hideAgregarPanel();

    // Validación asíncrona por chip (NO await): el bridge responde por
    // window.onChipValidado(id, verdict).
    callApi("validar_boletin", id, raw);
  }

  // Construir el chip y animar su entrada ("slide and settle" vía .is-in).
  function renderChip(chip) {
    const list = byId("chip-list");
    if (!list) return;
    const el = makeEl("span", "chip");
    el.setAttribute("data-chip-id", chip.id);
    const dot = makeEl("span", "chip-dot is-checking");
    const txt = makeEl("span", null, chip.numero);
    const x = makeEl("span", "chip-x", "×");
    on(x, "click", () => quitarChip(chip.id));
    el.appendChild(dot);
    el.appendChild(txt);
    el.appendChild(x);
    list.appendChild(el);
    chip.el = el;
    // Nace colapsado; se expande a ámbar tras 200ms O al validarse (lo que ocurra
    // primero). El duplicado se resuelve localmente antes de 200ms y nunca se expande,
    // así el rechazo no empuja el layout. Una validación válida lenta (API) sí lo expande.
    chip._expandTimer = setTimeout(() => {
      if (chip.el) chip.el.classList.add("is-in");
      chip._expandTimer = null;
    }, 200);
  }

  // Voltear el punto de "checking" (ámbar pulsante) a "valido" (verde fijo).
  function actualizarChipDot(chip) {
    if (!chip || !chip.el) return;
    const dot = chip.el.querySelector(".chip-dot");
    if (!dot) return;
    dot.classList.remove("is-checking");
    if (chip.estado === "valido") dot.classList.add("is-valid");
  }

  // Quitar un chip: anima la salida (.is-out), luego lo saca del DOM y de la
  // cola y refresca los botones de envío. Sirve para la X y para un rechazo.
  function quitarChip(id) {
    const idx = chipQueue.findIndex((c) => c.id === id);
    if (idx === -1) return;
    const chip = chipQueue[idx];
    chipQueue.splice(idx, 1);
    // Cancelar un expand pendiente: un chip rechazado antes de expandirse no debe
    // aparecer DESPUÉS de quitarlo.
    if (chip._expandTimer) { clearTimeout(chip._expandTimer); chip._expandTimer = null; }
    const el = chip.el;
    if (el) {
      el.classList.add("is-out");
      // Quitar el nodo SOLO cuando termine el colapso (transitionend de max-height),
      // no a 360ms a media animación: así la fila baja a 0 suave y el CTA sube sin saltar.
      afterTransition(el, () => { if (el.parentNode) el.parentNode.removeChild(el); }, 480);
    }
    refreshChipActions();
  }

  // Veredicto del bridge para un chip. "valido" -> punto verde + quizá revela el
  // envío; cualquier otro estado -> quita el chip y muestra el motivo. Si el
  // chip ya no existe (lo quitaron mientras validaba), se ignora. Nunca lanza.
  function onChipValidado(chipId, verdict) {
    try {
      const chip = chipQueue.find((c) => c.id === chipId);
      if (!chip) return;
      const v = verdict || {};
      if (v.estado === "valido") {
        chip.estado = "valido";
        if (chip._expandTimer) { clearTimeout(chip._expandTimer); chip._expandTimer = null; }
        if (chip.el) chip.el.classList.add("is-in");
        actualizarChipDot(chip);
      } else {
        // invalido / duplicado / error: no es válido -> sin chip + motivo.
        quitarChip(chip.id);
        mostrarRechazo(v.msg || "No se pudo verificar el boletín.");
      }
      refreshChipActions();
    } catch (e) {
      console.error("onChipValidado", e);
    }
  }

  // Mostrar la fila de envío solo si hay ≥1 chip VÁLIDO (los "checking" no cuentan).
  function refreshChipActions() {
    const slot = byId("cta-slot");
    if (!slot) return;
    // Hay ≥1 chip válido -> el CTA cede su lugar a los dos botones (morph CSS).
    const hayValido = chipQueue.some((c) => c.estado === "valido");
    slot.classList.toggle("tiene-chips", hayValido);
  }

  // "Solo agregar y rellenar": toma los chips válidos, prepara la UI de
  // procesamiento (igual que startRun) y dispara el flujo en el bridge, que
  // consulta+rellena cada boletín y termina con window.onAgregarRellenado.
  function iniciarAgregarRellenar() {
    if (isRunning) return;
    const numeros = chipQueue.filter((c) => c.estado === "valido").map((c) => c.numero);
    if (!numeros.length) return;

    isRunning = true;
    // El progreso por-boletín del bridge usa este total para mostrar "X de N".
    totalBills = numeros.length;

    hideErrorBanner();
    // Ocultar un panel de resultado anterior (si quedó de un agregado previo).
    hideAgregarPanel();

    showProcessingRow();
    setProgress(0);
    setCtaProcessing(true);
    disableCta(true);

    if (isBridge()) {
      callApi("agregar_y_rellenar", numeros);
    } else {
      console.info("[preview] sin bridge: agregar_y_rellenar omitido");
    }
  }

  // Enviar el lote de boletines válidos. autoUpdate -> el bridge corre la
  // actualización tras escribir. Fire-and-forget; la cola se limpia en
  // onLoteAgregado al confirmarse el éxito.
  function enviarLote(autoUpdate) {
    if (isRunning) return;
    const numeros = chipQueue.filter((c) => c.estado === "valido").map((c) => c.numero);
    if (!numeros.length) return;

    // Con autoUpdate, agregar_lote corre la actualización COMPLETA del motor (todo
    // el sheet) por el mismo camino que el botón principal: arrancar la UI de
    // procesamiento igual que startRun. El teardown lo hace onDone (o onError si
    // el lote falla). totalBills = null porque el total de progreso lo reporta el
    // motor sobre el sheet completo, NO numeros.length.
    // Sin autoUpdate NO se arranca esa UI: no habría onDone que la cierre y la
    // ventana quedaría trabada.
    if (autoUpdate) {
      isRunning = true;
      totalBills = null;
      hideErrorBanner();
      const lg = byId("log");
      if (lg) lg.textContent = "";
      resetDashboardTiles();
      hideAgregarPanel();
      showProcessingRow();
      setProgress(0);
      setCtaProcessing(true);
      disableCta(true);
    }

    callApi("agregar_lote", numeros, autoUpdate);
  }

  // Lote escrito (count = cuántos): limpiar la cola y los chips y ocultar el
  // envío. Si hubo auto_update, la UI de actualización toma el control vía
  // onDone; si no, las filas quedan escritas y se poblarán en la próxima corrida.
  function onLoteAgregado(count) {
    try {
      const list = byId("chip-list");
      if (list) list.innerHTML = "";
      chipQueue = [];
      refreshChipActions();
      const inp = byId("boletin-input");
      if (inp) inp.value = "";
    } catch (e) {
      console.error("onLoteAgregado", e);
    }
  }

  // onAgregarRellenado(resumen): la corrida "Solo agregar y rellenar" terminó.
  // Cierra el estado de procesamiento (igual que onDone), pinta el panel de
  // confirmación en #agregar-resultado, y limpia los chips (igual que onLoteAgregado).
  // resumen = {total, agregados:[{boletin,titulo,estado,ok}], timestamp}.
  function onAgregarRellenado(resumen) {
    try {
      const r = resumen || {};
      const agregados = Array.isArray(r.agregados) ? r.agregados : [];
      const total = num(r.total != null ? r.total : agregados.length);

      // 1. Cerrar el estado de procesamiento (espeja el cierre de onDone).
      isRunning = false;
      setProgressDone(total);
      setCtaProcessing(false);
      disableCta(false);

      // 2. Quitar la fila "Procesando…" del feed (no dejamos basura visible).
      const feed = byId("feed");
      if (feed) feed.innerHTML = "";

      // 3. Pintar el panel de confirmación.
      renderAgregadoPanel(agregados, total, r.timestamp || "");

      // 4. Limpiar chips/cola/input (igual que onLoteAgregado).
      const list = byId("chip-list");
      if (list) list.innerHTML = "";
      chipQueue = [];
      refreshChipActions();
      const inp = byId("boletin-input");
      if (inp) inp.value = "";
    } catch (e) {
      console.error("onAgregarRellenado", e);
    }
  }

  // Construye y revela el panel #agregar-resultado. Quita `hidden` y, en el
  // siguiente frame, agrega .is-shown para que corra la transición de despliegue
  // (igual patrón que la entrada de chips: cambiar de estado base a animado en
  // un frame posterior).
  function renderAgregadoPanel(agregados, total, timestamp) {
    const panel = byId("agregar-resultado");
    if (!panel) return;
    panel.innerHTML = "";
    panel.classList.remove("is-shown");

    // Encabezado verde "listo": disco-check + título + subtítulo (hora).
    // NOTA i18n: esta función NO usaba una key STR para el título; lo construía
    // inline vía dataset.es/en. Se reusa ESE MISMO mecanismo y wording (sin agregar
    // ninguna key i18n nueva). El número es la cuenta de boletines con datos OK.
    const nOk = agregados.filter((a) => a.ok).length;
    const header = makeEl("div", "agregar-resultado-header");
    const check = makeEl("div", "agregar-resultado-check", "✓");
    const texto = makeEl("div");
    const titulo = makeEl("div", "agregar-resultado-titulo");
    const tEs = nOk + (nOk === 1 ? " boletín agregado" : " boletines agregados");
    const tEn = nOk + (nOk === 1 ? " bill added" : " bills added");
    titulo.dataset.es = tEs;
    titulo.dataset.en = tEn;
    titulo.textContent = lang === "en" ? tEn : tEs;
    const sub = makeEl("div", "agregar-resultado-sub", timestamp || "");
    texto.appendChild(titulo);
    texto.appendChild(sub);
    header.appendChild(check);
    header.appendChild(texto);
    panel.appendChild(header);

    // Una tarjeta por boletín agregado, con entrada escalonada (delay inline por
    // índice, igual que el feed) para que no aparezcan de golpe.
    agregados.forEach((item, i) => {
      const card = buildAgregadoCard(item);
      card.style.animationDelay = (i * 80) + "ms";
      panel.appendChild(card);
    });

    // Nota tranquilizadora.
    const nota = makeEl("div", "agregar-resultado-nota");
    setI18n(nota, "agregado_nota");
    panel.appendChild(nota);

    // Revelar: quitar hidden, luego .is-shown en el siguiente frame (doble rAF).
    panel.hidden = false;
    requestAnimationFrame(() => {
      requestAnimationFrame(() => {
        panel.classList.add("is-shown");
        // La ventana puede ser corta y el panel nace bajo el fold: tras desplegarse
        // (transitionend de max-height), traerlo a la vista. block:"end" muestra la
        // última tarjeta + la nota. afterTransition reusa el mismo disparo de max-height.
        afterTransition(panel, () => {
          panel.scrollIntoView({ behavior: "smooth", block: "end" });
        }, 520);
      });
    });
  }


  /* -----------------------------------------------------------------------
     6. CONTEO ASCENDENTE Y PROGRESO
     ----------------------------------------------------------------------- */

  // 0 -> target en ~1.5s, ease-out cúbico, Math.round por frame (rAF).
  function countUp(el, target, duration) {
    if (!el) return;
    duration = duration || 1500;
    target = num(target);
    if (el._raf) cancelAnimationFrame(el._raf);
    const start = performance.now();
    function frame(now) {
      const p = Math.min(1, (now - start) / duration);
      const eased = 1 - Math.pow(1 - p, 3);
      el.textContent = String(Math.round(target * eased));
      if (p < 1) {
        el._raf = requestAnimationFrame(frame);
      } else {
        el.textContent = String(target);
        el._raf = null;
      }
    }
    el._raf = requestAnimationFrame(frame);
  }

  function resetDashboardTiles() {
    ["#tile-total .tile-num", "#tile-actualizados .tile-num",
     "#tile-aldia .tile-num", "#tile-errores .tile-num"].forEach((sel) => {
      const n = document.querySelector(sel);
      if (!n) return;
      if (n._raf) { cancelAnimationFrame(n._raf); n._raf = null; }
      n.textContent = "0";
    });
  }

  // Durante la corrida el bridge manda fracciones (tope 0.9). Sin total
  // conocido se muestra "%"; con total, "X de Y".
  function setProgress(frac) {
    frac = Number(frac);
    if (isNaN(frac)) frac = 0;
    frac = Math.max(0, Math.min(0.9, frac));

    const pf = byId("progress-fill");
    if (pf) pf.style.width = (frac * 100).toFixed(1) + "%";

    const pc = byId("progress-count");
    if (!pc) return;
    let es, en;
    if (totalBills != null && totalBills > 0) {
      const x = Math.min(totalBills, Math.round((frac / 0.9) * totalBills));
      es = x + " de " + totalBills;
      en = x + " of " + totalBills;
    } else {
      const pct = Math.round((frac / 0.9) * 100);
      es = en = pct + "%";
    }
    pc.dataset.es = es;
    pc.dataset.en = en;
    pc.textContent = lang === "en" ? en : es;
  }

  function setProgressDone(total) {
    const pf = byId("progress-fill");
    if (pf) pf.style.width = "100%";
    const pc = byId("progress-count");
    if (!pc) return;
    const es = total + " de " + total;
    const en = total + " of " + total;
    pc.dataset.es = es;
    pc.dataset.en = en;
    pc.textContent = lang === "en" ? en : es;
  }

  function clearProgress() {
    const pf = byId("progress-fill");
    if (pf) pf.style.width = "0%";
    const pc = byId("progress-count");
    if (pc) { pc.textContent = ""; pc.dataset.es = ""; pc.dataset.en = ""; }
  }


  /* -----------------------------------------------------------------------
     7. FEED DEL DASHBOARD + FILAS DE ERROR
     ----------------------------------------------------------------------- */

  function buildDashboardFeed(cambios, fallidos) {
    const feed = byId("feed");
    if (!feed) return;
    feed.innerHTML = "";
    let idx = 0;

    cambios.forEach((c) => {
      const row = makeEl("div", "feed-row glass");
      const name = makeEl("span", "feed-boletin", c.boletin || "");
      const changed = c.cambio === true;
      const pill = makeEl("span", "pill " + (changed ? "is-actualizado" : "is-aldia"));
      setI18n(pill, changed ? "pill_actualizado" : "pill_aldia");
      row.appendChild(name);
      row.appendChild(pill);
      row.style.animationDelay = (idx * FEED_STAGGER) + "s";
      feed.appendChild(row);
      idx++;
    });

    fallidos.forEach((f) => {
      const row = buildErrorRow(f.boletin, f.error);
      row.style.animationDelay = (idx * FEED_STAGGER) + "s";
      feed.appendChild(row);
      idx++;
    });
  }

  // Fila durante la corrida: una sola pill "Procesando…" con punto pulsante.
  function showProcessingRow() {
    const feed = byId("feed");
    if (!feed) return;
    feed.innerHTML = "";
    const row = makeEl("div", "feed-row glass");
    row.style.justifyContent = "center";
    const pill = makeEl("span", "pill is-procesando");
    setI18n(pill, "procesando");
    row.appendChild(pill);
    feed.appendChild(row);
  }

  // Fila de error expandible (feed y resumen). Tres capas (spec §5.6).
  function buildErrorRow(boletin, rawError) {
    const row = makeEl("div", "error-row");

    const head = makeEl("div", "error-head");
    const left = makeEl("span", "feed-boletin", boletin || "");
    const right = makeEl("div");
    right.style.cssText = "display:flex;align-items:center;gap:10px;flex-shrink:0;";
    const pill = makeEl("span", "pill is-error");
    setI18n(pill, "pill_error");
    const chev = makeEl("span", "chevron");
    chev.innerHTML = SVG_CHEVRON;
    right.appendChild(pill);
    right.appendChild(chev);
    head.appendChild(left);
    head.appendChild(right);

    const detail = makeEl("div", "error-detail");
    // 1) línea en lenguaje claro (genérica y traducible: simple y robusta)
    const friendly = makeEl("div", "error-friendly");
    friendly.style.cssText = "font-size:13px;color:var(--txt);margin-bottom:8px;line-height:1.4;";
    setI18n(friendly, "error_friendly");
    // 2) error CRUDO, mono, EXACTO, sin traducir
    const raw = makeEl("div", "error-text");
    raw.textContent = rawError == null ? "" : String(rawError);
    // 3) escudo verde + tranquilidad (traducible)
    const shield = makeEl("div", "error-shield");
    shield.innerHTML = SVG_SHIELD;
    const stext = makeEl("span");
    setI18n(stext, "error_reassurance");
    shield.appendChild(stext);

    detail.appendChild(friendly);
    detail.appendChild(raw);
    detail.appendChild(shield);

    row.appendChild(head);
    row.appendChild(detail);

    // toggle animado por click/teclado: altura MEDIDA del propio detalle
    // (igual que Detalles), así una fila alta y una baja se sienten idénticas.
    head.setAttribute("role", "button");
    head.setAttribute("aria-expanded", "false");
    head.tabIndex = 0;
    let animating = false;
    const toggle = () => {
      if (animating) return;
      animating = true;
      if (!row.classList.contains("is-open")) {
        // ABRIR: clase para el chevron/estado + animar 0 -> altura real
        row.classList.add("is-open");
        head.setAttribute("aria-expanded", "true");
        animateHeight(detail, true, { onFinish: () => { animating = false; } });
      } else {
        // CERRAR: quitar .is-open AL INICIO -> el chevron rota en sincronía con
        // el colapso. La altura no se afecta: animateHeight fija un max-height
        // inline que gana sobre el CSS, y el padding-bottom ahora es constante.
        row.classList.remove("is-open");
        head.setAttribute("aria-expanded", "false");
        animateHeight(detail, false, {
          onFinish: () => { animating = false; },
        });
      }
    };
    head.addEventListener("click", toggle);
    head.addEventListener("keydown", (e) => {
      if (e.key === "Enter" || e.key === " ") { e.preventDefault(); toggle(); }
    });

    return row;
  }

  // Banner de error (no está en el HTML; se crea aquí, temático vía variables).
  function showErrorBanner(msg) {
    let b = byId("error-banner");
    const recienCreado = !b;
    if (!b) {
      b = makeEl("div");
      b.id = "error-banner";
      b.style.cssText =
        "background:var(--err-bg);border:1px solid var(--err-border);" +
        "color:var(--err-text);border-radius:var(--r-row);padding:12px 14px;" +
        "font-size:13px;line-height:1.45;display:flex;gap:10px;align-items:flex-start;";
      // El CTA ahora vive dentro de #cta-slot; anclar al wrapper para que el
      // banner quede ARRIBA del slot (no dentro de la celda del grid-stack).
      const anchor = byId("cta-slot") || byId("btn-actualizar");
      if (anchor && anchor.parentNode) anchor.parentNode.insertBefore(b, anchor);
      // Estado plegado inicial para que el PRIMER mostrado anime el despliegue.
      b.classList.add("is-collapsed");
    }
    b.innerHTML = SVG_ALERT + '<span class="eb-text"></span>';
    const span = b.querySelector(".eb-text");
    if (span) span.textContent = msg;  // dato del motor: no se traduce
    b.style.display = "flex";
    // Desplegar: si recién se creó, quitar .is-collapsed en el siguiente frame
    // para que la transición corra; si ya existía, quitarla de inmediato.
    if (recienCreado) {
      requestAnimationFrame(() => {
        requestAnimationFrame(() => b.classList.remove("is-collapsed"));
      });
    } else {
      b.classList.remove("is-collapsed");
    }
  }

  function hideErrorBanner() {
    const b = byId("error-banner");
    if (!b) return;
    b.classList.add("is-collapsed");   // se pliega cerrado
    // (sin display:none: .is-collapsed colapsa la altura con overflow:hidden, así
    //  la animación de cierre corre y el re-show no aparece de golpe)
  }


  /* -----------------------------------------------------------------------
     8. RESUMEN
     ----------------------------------------------------------------------- */

  // "HH:MM" desde el timestamp ISO local (extracción literal, sin sorpresas de zona).
  function horaDe(ts) {
    if (!ts) return "--:--";
    const m = String(ts).match(/T(\d{2}):(\d{2})/);
    if (m) return m[1] + ":" + m[2];
    const d = new Date(ts);
    if (!isNaN(d.getTime())) {
      return String(d.getHours()).padStart(2, "0") + ":" +
             String(d.getMinutes()).padStart(2, "0");
    }
    return "--:--";
  }

  function renderSummary() {
    const body = byId("summary-body");
    const meta = byId("summary-meta");
    if (!body) return;
    body.innerHTML = "";
    summaryTiles = [];

    // sin corrida aún -> estado vacío
    if (!lastResult) {
      if (meta) { meta.textContent = ""; delete meta.dataset.es; delete meta.dataset.en; }
      body.appendChild(buildEmptyState());
      return;
    }

    const r = lastResult;
    const total = num(r.total);
    const exitosos = num(r.exitosos);
    const errores = num(r.errores);
    const cambios = Array.isArray(r.cambios) ? r.cambios : [];
    const fallidos = Array.isArray(r.fallidos) ? r.fallidos : [];
    const changed = cambios.filter((c) => c.cambio === true);
    const nCambios = changed.length;
    const aldia = Math.max(0, exitosos - nCambios);

    // meta: "Hoy · HH:MM · N boletines"
    if (meta) {
      const hhmm = horaDe(r.timestamp);
      meta.dataset.es = STR.es.meta_hoy + " · " + hhmm + " · " + total + " " + STR.es.meta_boletines;
      meta.dataset.en = STR.en.meta_hoy + " · " + hhmm + " · " + total + " " + STR.en.meta_boletines;
      meta.textContent = lang === "en" ? meta.dataset.en : meta.dataset.es;
    }

    // 4 tiles del resumen (Total / Cambios / Al día / Errores)
    const tiles = makeEl("div", "tiles");
    summaryTiles.push(addSummaryTile(tiles, "tile", "tile_total", total));
    summaryTiles.push(addSummaryTile(tiles, "tile", "tile_cambios", nCambios));
    summaryTiles.push(addSummaryTile(tiles, "tile", "tile_aldia", aldia));
    summaryTiles.push(addSummaryTile(tiles, "tile tile-error", "tile_errores", errores));
    body.appendChild(tiles);

    // bloque CAMBIOS (tope 8, el resto como conteo)
    if (nCambios > 0) {
      const block = makeEl("div", "summary-block");
      const title = makeEl("div", "summary-block-title");
      setI18n(title, "block_cambios");
      block.appendChild(title);

      const CAP = 8;
      changed.slice(0, CAP).forEach((c) => block.appendChild(buildChangeCard(c)));
      if (nCambios > CAP) {
        const n = nCambios - CAP;
        const more = makeEl("div", "summary-more");
        more.style.cssText = "font-size:12px;color:var(--txt-muted);padding:2px;";
        more.dataset.es = "+ " + n + " cambios más";
        more.dataset.en = "+ " + n + " more changes";
        more.textContent = lang === "en" ? more.dataset.en : more.dataset.es;
        block.appendChild(more);
      }
      body.appendChild(block);
    }

    // bloque ERRORES (reusa la fila de error)
    if (fallidos.length > 0) {
      const block = makeEl("div", "summary-block");
      const title = makeEl("div", "summary-block-title");
      title.dataset.es = STR.es.block_errores + " · " + fallidos.length;
      title.dataset.en = STR.en.block_errores + " · " + fallidos.length;
      title.textContent = lang === "en" ? title.dataset.en : title.dataset.es;
      block.appendChild(title);
      fallidos.forEach((f) => block.appendChild(buildErrorRow(f.boletin, f.error)));
      body.appendChild(block);
    }

    // todo al día y sin errores
    if (nCambios === 0 && fallidos.length === 0) {
      const note = makeEl("div", "summary-empty");
      note.style.cssText = "flex:0 0 auto;padding:18px 0;font-size:13px;";
      const t = makeEl("div");
      setI18n(t, "todo_aldia");
      note.appendChild(t);
      body.appendChild(note);
    }

    // Línea de respaldo: dónde quedó la copia de seguridad (recuperación para el
    // usuario no técnico). Etiqueta traducible; la ruta es dato fijo (carpeta/archivo).
    if (r.backup) {
      const bk = makeEl("div", null);
      bk.style.cssText = "flex:0 0 auto;padding:10px 0 2px;font-size:12px;color:var(--txt-muted);";
      const lbl = makeEl("span", null);
      lbl.dataset.es = STR.es.backup_label;
      lbl.dataset.en = STR.en.backup_label;
      lbl.textContent = lang === "en" ? lbl.dataset.en : lbl.dataset.es;
      const val = makeEl("span", null, " " + backupCorto(r.backup));
      val.style.fontWeight = "500";
      bk.appendChild(lbl);
      bk.appendChild(val);
      body.appendChild(bk);
    }

    body.appendChild(buildSummaryFooter());
  }

  function addSummaryTile(container, cls, labelKey, value) {
    const tile = makeEl("div", cls);
    const numEl = makeEl("span", "tile-num", "0");
    const label = makeEl("span", "tile-label");
    setI18n(label, labelKey);
    tile.appendChild(numEl);
    tile.appendChild(label);
    container.appendChild(tile);
    return { el: numEl, target: value };
  }

  function buildChangeCard(c) {
    const card = makeEl("div", "change-card");
    card.appendChild(makeEl("div", "change-boletin", c.boletin || ""));
    if (c.titulo) card.appendChild(makeEl("div", "change-title", c.titulo));

    const estA = (c.estado_anterior || "").trim();
    const estN = (c.estado_nuevo || "").trim();
    const urgA = (c.urgencia_anterior || "").trim();
    const urgN = (c.urgencia_nueva || "").trim();
    const camA = (c.camara_anterior   || "").trim();
    const camN = (c.camara_nueva      || "").trim();
    const comA = (c.comision_anterior || "").trim();
    const comN = (c.comision_nueva    || "").trim();

    // Boletín nuevo: no había valores previos (ambos anteriores en blanco).
    // Se muestra como "Nuevo" con los datos ya cargados, sin tachar espacios vacíos.
    const esNuevo = estA === "" && urgA === "";
    if (esNuevo) {
      const badge = makeEl("span", "change-nuevo-badge");
      setI18n(badge, "badge_nuevo");
      card.appendChild(badge);
      if (estN) card.appendChild(newValueLine("field_estado", estN));
      if (urgN) card.appendChild(newValueLine("field_urgencia", urgN));
      if (camN) card.appendChild(newValueLine("field_camara", camN));
      if (comN) card.appendChild(newValueLine("field_comision", comN));
      return card;
    }

    if (estA !== estN) card.appendChild(changeLine("field_estado", estA, estN));
    if (urgA !== urgN) card.appendChild(changeLine("field_urgencia", urgA, urgN));
    // Cámara/Comisión: mostrar solo si el valor NUEVO viene presente y difiere.
    // Espeja el guard del motor (un campo ausente no se escribió, no es cambio).
    if (camN && camA !== camN) card.appendChild(changeLine("field_camara", camA, camN));
    if (comN && comA !== comN) card.appendChild(changeLine("field_comision", comA, comN));
    return card;
  }

  // Tarjeta para un boletín recién agregado+rellenado. Usa el shape
  // {boletin, titulo, estado, ok} (distinto del shape "cambios" de buildChangeCard).
  // Reusa las MISMAS clases visuales (.change-card / .change-nuevo-badge / etc.).
  function buildAgregadoCard(item) {
    // Variante VERDE "agregado": .es-agregado pinta el tinte verde + entrada escalonada.
    const card = makeEl("div", "change-card es-agregado");
    card.appendChild(makeEl("div", "change-boletin", item.boletin || ""));
    if (item.titulo) card.appendChild(makeEl("div", "change-title", item.titulo));

    // Píldora "Nuevo" en VERDE (.badge-agregado) — boletín recién creado. Mismo texto.
    const badge = makeEl("span", "badge-agregado");
    setI18n(badge, "badge_nuevo");
    card.appendChild(badge);

    // Estado rellenado (si la API lo entregó). Si falló la consulta (ok=false) o
    // no vino estado, se muestra una línea tenue indicándolo.
    if (item.ok && item.estado && String(item.estado).trim()) {
      card.appendChild(newValueLine("field_estado", item.estado));
    } else {
      const pend = makeEl("div", "change-line");
      pend.style.color = "var(--txt-muted)";
      setI18n(pend, "agregado_sin_datos");
      card.appendChild(pend);
    }
    return card;
  }

  // "Estado: <anterior tachado> → <nuevo en negrita>"
  function changeLine(fieldKey, oldV, newV) {
    const line = makeEl("div", "change-line");
    const label = makeEl("span", "change-field");
    label.style.color = "var(--txt-muted)";
    setI18n(label, fieldKey);
    const old = makeEl("span", null, oldV || "—");
    old.style.cssText = "text-decoration:line-through;color:var(--txt-muted);";
    const arrow = makeEl("span", "change-arrow", "→");
    const neu = makeEl("span", null, newV || "—");
    neu.style.fontWeight = "600";

    line.appendChild(label);
    line.appendChild(document.createTextNode(": "));
    line.appendChild(old);
    line.appendChild(arrow);
    line.appendChild(neu);
    return line;
  }

  // "Estado: <valor en negrita>" — para boletines nuevos (sin valor anterior).
  function newValueLine(fieldKey, val) {
    const line = makeEl("div", "change-line");
    const label = makeEl("span", "change-field");
    label.style.color = "var(--txt-muted)";
    setI18n(label, fieldKey);
    const neu = makeEl("span", null, val || "—");
    neu.style.fontWeight = "600";
    line.appendChild(label);
    line.appendChild(document.createTextNode(": "));
    line.appendChild(neu);
    return line;
  }

  function buildSummaryFooter() {
    const f = makeEl("div", "summary-footer");
    f.style.cssText = "display:flex;gap:10px;margin-top:6px;";

    const abrir = makeEl("button", "btn glass");
    abrir.type = "button";
    setI18n(abrir, "footer_abrir");
    abrir.addEventListener("click", onAbrir);

    const cerrar = makeEl("button", "btn glass");
    cerrar.type = "button";
    setI18n(cerrar, "footer_cerrar");
    cerrar.addEventListener("click", () => navigate("screen-main"));

    f.appendChild(abrir);
    f.appendChild(cerrar);
    return f;
  }

  function buildEmptyState() {
    const wrap = makeEl("div", "summary-empty");
    const icon = makeEl("div", "empty-icon");
    icon.style.color = "var(--txt-muted)";
    icon.innerHTML = SVG_CLIPBOARD;
    const title = makeEl("div", "empty-title");
    title.style.cssText = "font-size:15px;font-weight:600;color:var(--txt);";
    setI18n(title, "empty_title");
    const sub = makeEl("div", "empty-sub");
    setI18n(sub, "empty_sub");
    const btn = makeEl("button", "cta");
    btn.type = "button";
    btn.style.cssText = "width:auto;padding:12px 24px;margin-top:6px;";
    setI18n(btn, "empty_btn");
    btn.addEventListener("click", () => { navigate("screen-main"); startRun(); });

    wrap.appendChild(icon);
    wrap.appendChild(title);
    wrap.appendChild(sub);
    wrap.appendChild(btn);
    return wrap;
  }

  function playSummaryCountUp() {
    summaryTiles.forEach((t) => countUp(t.el, t.target));
  }


  /* -----------------------------------------------------------------------
     9. NAVEGACIÓN ENTRE PANTALLAS
     ----------------------------------------------------------------------- */

  function navigate(toId) {
    const next = byId(toId);
    const current = document.querySelector(".screen.is-active");
    if (!next || next === current) return;
    if (current) {
      current.classList.remove("is-active");
      current.classList.add("is-leaving");
      setTimeout(() => current.classList.remove("is-leaving"), 480);
    }
    next.classList.add("is-active");
  }


  /* -----------------------------------------------------------------------
     10. MENÚ, TEMA E IDIOMA
     ----------------------------------------------------------------------- */

  function toggleMenu(force) {
    const panel = byId("menu-panel");
    const mb = byId("menu-btn");
    if (!panel) return;

    // estado "cerrado o cerrándose" cuenta como cerrado para el toggle
    const closed = panel.classList.contains("is-hidden") || panel.classList.contains("is-closing");
    const open = force === undefined ? closed : force;

    if (open) {
      // abrir: cancela cualquier cierre en curso y deja correr la entrada
      panel.classList.remove("is-closing", "is-hidden");
      if (mb) mb.setAttribute("aria-expanded", "true");
      return;
    }

    // cerrar: si ya está cerrado/cerrándose, nada que hacer
    if (closed) return;

    // anima la salida (.is-closing) y, al terminar el tween, lo oculta del todo
    panel.classList.add("is-closing");
    if (mb) mb.setAttribute("aria-expanded", "false");

    let done = false;
    const finish = () => {
      if (done) return;
      done = true;
      panel.removeEventListener("transitionend", onEnd);
      // si entretanto se reabrió, no lo ocultes
      if (panel.classList.contains("is-closing")) {
        panel.classList.add("is-hidden");
        panel.classList.remove("is-closing");
      }
    };
    const onEnd = (e) => {
      if (e.target === panel && (e.propertyName === "opacity" || e.propertyName === "transform")) finish();
    };
    panel.addEventListener("transitionend", onEnd);
    setTimeout(finish, 360);   // respaldo si transitionend no dispara (p.ej. reduced-motion)
  }

  // TEMA: mueve la glide bajo la opción activa y marca .is-active.
  function positionGlide(seg) {
    if (!seg) return;
    const active = seg.querySelector(".seg-opt.is-active");
    const glide = seg.querySelector(".glide");
    if (!active || !glide) return;
    glide.style.left = active.offsetLeft + "px";
    glide.style.width = active.offsetWidth + "px";
  }

  function setActiveOpt(seg, opt) {
    if (!seg || !opt) return;
    seg.querySelectorAll(".seg-opt").forEach((o) => o.classList.toggle("is-active", o === opt));
    positionGlide(seg);
  }

  function applyTheme(mode) {
    themeMode = mode;
    let eff = mode;
    if (mode === "system") eff = mqlDark.matches ? "dark" : "light";
    document.body.classList.remove("theme-dark", "theme-light");
    document.body.classList.add("theme-" + eff);
  }

  // Aplica los placeholders i18n (elementos con data-ph-es/data-ph-en) en el
  // idioma dado. Se invoca desde applyLanguage (al cambiar idioma) y en init
  // (carga inicial). El placeholder no es texto de nodo, así que el barrido de
  // [data-es] no lo cubre; por eso este paso aparte.
  function applyPlaceholders(l) {
    document.querySelectorAll("[data-ph-es]").forEach((el) => {
      const ph = el.getAttribute("data-ph-" + l);
      if (ph !== null) el.placeholder = ph;
    });
  }

  // IDIOMA: desvanece el texto traducible, cambia textContent, reaparece.
  function applyLanguage(newLang) {
    const nodes = document.querySelectorAll("[data-es]");
    nodes.forEach((n) => { n.style.transition = "opacity .19s ease"; n.style.opacity = "0"; });
    setTimeout(() => {
      lang = newLang;
      document.documentElement.lang = newLang;
      nodes.forEach((n) => {
        const v = n.getAttribute("data-" + newLang);
        if (v !== null) n.textContent = v;
        n.style.opacity = "1";
      });
      // el placeholder del input de boletín también sigue el idioma
      applyPlaceholders(newLang);
      // los anchos de las opciones de tema cambian con el idioma -> recolocar glides
      positionGlide(byId("seg-tema"));
      positionGlide(byId("seg-idioma"));
    }, 190);
  }


  /* -----------------------------------------------------------------------
     11. SPLASH
     ----------------------------------------------------------------------- */

  function initSplash() {
    const splash = byId("splash");
    if (!splash) return;

    // el splash SIEMPRE se va, con o sin logo (spec §5.1: crossfade ~1.9s)
    setTimeout(() => splash.classList.add("is-hidden"), 1900);
    setTimeout(() => { if (splash.parentNode) splash.parentNode.removeChild(splash); }, 2600);
  }

  // <details> nativo se conmuta de golpe (sin transición). Tomamos el control
  // del toggle y animamos el #log (max-height + opacity) en ambos sentidos.
  // Se conserva el elemento <details> y los ids; sigue accesible por teclado
  // (el <summary> es focusable y Enter/Espacio disparan el click que captamos).
  function initDetalles() {
    const details = byId("detalles");
    if (!details) return;
    const summary = details.querySelector("summary");
    const log = byId("log");
    if (!summary || !log) return;

    let animating = false;

    summary.addEventListener("click", (e) => {
      e.preventDefault();                // bloquea el toggle instantáneo nativo
      if (animating) return;             // ignora clicks durante la animación
      animating = true;

      if (!details.open) {
        // ABRIR: mostrar el contenido, marcar .is-expanded (chevron rota ya) y
        // animar 0 -> altura medida (tope 160)
        details.open = true;             // renderiza el <pre> antes de medir
        details.classList.add("is-expanded");
        animateHeight(log, true, { cap: 160, onFinish: () => { animating = false; } });
      } else {
        // CERRAR: quitar .is-expanded AL INICIO -> el chevron rota en sincronía
        // con el colapso. details.open sigue true hasta onFinish (para medir/ver
        // #log mientras colapsa) y solo entonces se cierra el <details> nativo.
        details.classList.remove("is-expanded");
        animateHeight(log, false, {
          cap: 160,
          onFinish: () => { details.open = false; animating = false; },
        });
      }
    });
  }


  /* -----------------------------------------------------------------------
     12. CTA + SIMULACIÓN LOCAL (preview sin bridge)
     ----------------------------------------------------------------------- */

  function disableCta(state) {
    // Deshabilitar TODOS los controles que disparan escritura durante una corrida,
    // no solo el CTA principal: si no, "Solo agregar" / "Agregar y actualizar" /
    // "Añadir" quedan clicables y el bridge los rechaza en silencio (confuso para
    // el usuario). El teardown (onDone/onError) los reactiva a todos.
    const d = !!state;
    ["btn-actualizar", "btn-solo-agregar", "btn-agregar-actualizar", "btn-agregar"].forEach((id) => {
      const el = byId(id);
      if (el) el.disabled = d;
    });
  }

  function setCtaProcessing(on) {
    const cta = byId("btn-actualizar");
    if (!cta) return;
    if (on) {
      cta.dataset.es = STR.es.procesando;
      cta.dataset.en = STR.en.procesando;
    } else {
      if (ctaOrig.es != null) cta.dataset.es = ctaOrig.es;
      if (ctaOrig.en != null) cta.dataset.en = ctaOrig.en;
    }
    cta.textContent = cta.dataset[lang] || cta.textContent;
  }

  // Pulsar "Actualizar": prepara la UI y dispara la corrida (bridge o simulación).
  function startRun() {
    if (isRunning) return;
    isRunning = true;
    totalBills = null;

    hideErrorBanner();
    const lg = byId("log");
    if (lg) lg.textContent = "";   // consola limpia al iniciar cada corrida
    resetDashboardTiles();
    showProcessingRow();
    setProgress(0);
    setCtaProcessing(true);
    disableCta(true);

    if (isBridge()) {
      callApi("iniciar_actualizacion");
    } else {
      mockRun();
    }
  }

  // Datos de ejemplo SOLO para previsualizar en navegador (sin Python).
  const MOCK_RESULT = {
    total: 6,
    exitosos: 4,
    errores: 2,
    backup: "respaldo_preview.xlsx",
    timestamp: "2026-06-26T14:30:00",
    cambios: [
      { boletin: "15823-07", titulo: "Modifica el Código del Trabajo en materia de jornada laboral",
        estado_anterior: "Primer trámite constitucional", estado_nuevo: "Segundo trámite constitucional",
        urgencia_anterior: "Simple", urgencia_nueva: "Suma", cambio: true },
      { boletin: "16104-03", titulo: "Establece incentivos a la inversión en energías renovables",
        estado_anterior: "Primer trámite constitucional", estado_nuevo: "Primer trámite constitucional",
        urgencia_anterior: "Sin urgencia", urgencia_nueva: "Simple", cambio: true },
      { boletin: "15990-12", titulo: "Regula el uso de inteligencia artificial en el Estado",
        estado_anterior: "Segundo trámite constitucional", estado_nuevo: "Segundo trámite constitucional",
        urgencia_anterior: "Simple", urgencia_nueva: "Simple", cambio: false },
      { boletin: "16277-05", titulo: "Sobre transparencia en el financiamiento de campañas",
        estado_anterior: "Comisión de Hacienda", estado_nuevo: "Comisión de Hacienda",
        urgencia_anterior: "Suma", urgencia_nueva: "Suma", cambio: false },
    ],
    fallidos: [
      { boletin: "16410-07", error: "HTTP 503: el servicio del Senado no está disponible (timeout tras 30s)." },
      { boletin: "abc-XYZ", error: "No se pudo extraer un número de boletín válido del valor 'abc-XYZ'." },
    ],
  };

  // Líneas de log de ejemplo (2 por boletín) para que la consola "Detalles" se
  // llene visiblemente en preview. SOLO se muestran (onLog), nunca se parsean.
  // El motor real emitirá sus propias líneas más adelante.
  const MOCK_LOG = [
    "[1/6] Consultando boletín 15823-07…",
    "OK → 15823-07 actualizado",
    "[2/6] Consultando boletín 16104-03…",
    "OK → 16104-03 actualizado",
    "[3/6] Consultando boletín 15990-12…",
    "OK → 15990-12 sin cambios",
    "[4/6] Consultando boletín 16277-05…",
    "OK → 16277-05 sin cambios",
    "[5/6] Consultando boletín 16410-07…",
    "ERROR → 16410-07: HTTP 503",
    "[6/6] Consultando boletín abc-XYZ…",
    "ERROR → abc-XYZ: boletín inválido",
  ];

  function mockRun() {
    const total = MOCK_RESULT.total;
    let i = 0;
    const timer = setInterval(() => {
      i++;
      onProgress((i / total) * 0.9);
      // dos líneas de log por tick (consulta + resultado del boletín i)
      onLog(MOCK_LOG[(i - 1) * 2]);
      onLog(MOCK_LOG[(i - 1) * 2 + 1]);
      if (i >= total) {
        clearInterval(timer);
        setTimeout(() => onDone(MOCK_RESULT), 300);
      }
    }, 300);
  }


  /* -----------------------------------------------------------------------
     13. INICIALIZACIÓN
     ----------------------------------------------------------------------- */

  function init() {
    // El diseño glass de styles.css se aplica vía la clase .glass. El chrome
    // estático del HTML no la trae, así que se la añadimos aquí (sin tocar CSS).
    ["menu-btn", "file-name", "btn-examinar", "btn-abrir", "boletin-input", "btn-agregar", "btn-solo-agregar", "btn-agregar-actualizar"].forEach((id) => {
      const e = byId(id);
      if (e) e.classList.add("glass");
    });

    // placeholder inicial del input de boletín en el idioma actual (carga)
    applyPlaceholders(lang);

    // estado inicial de botones: deshabilitados hasta tener archivo
    const cta = byId("btn-actualizar");
    const abrir = byId("btn-abrir");
    if (cta) {
      ctaOrig.es = cta.getAttribute("data-es");
      ctaOrig.en = cta.getAttribute("data-en");
      cta.disabled = true;
    }
    if (abrir) { abrir.disabled = true; abrir.style.opacity = "0.5"; }

    // acciones (JS -> Python)
    on(byId("btn-examinar"), "click", onExaminar);
    on(byId("btn-abrir"), "click", onAbrir);
    on(byId("btn-actualizar"), "click", startRun);

    // navegación
    on(byId("btn-back"), "click", () => navigate("screen-main"));

    // menú
    const mb = byId("menu-btn");
    on(mb, "click", (e) => { e.stopPropagation(); toggleMenu(); });
    document.addEventListener("click", (e) => {
      const panel = byId("menu-panel");
      if (!panel || panel.classList.contains("is-hidden")) return;
      if (panel.contains(e.target) || (mb && mb.contains(e.target))) return;
      toggleMenu(false);
    });
    on(byId("btn-ver-resumen"), "click", () => {
      toggleMenu(false);
      renderSummary();
      navigate("screen-summary");
      playSummaryCountUp();
    });

    // restaurar último respaldo: cierra el menú y llama al bridge con el idioma
    // actual; la navegación al resultado ocurre en onRestored (solo en éxito).
    on(byId("menuRestaurar"), "click", () => {
      toggleMenu(false);
      callApi("restaurar_ultimo_respaldo", lang);
    });

    // pantalla de restauración: volver/cerrar -> principal (misma mecánica que el
    // botón ← del resumen); abrir -> misma acción que el pie del resumen (onAbrir).
    on(byId("restaurarBack"), "click", () => navigate("screen-main"));
    on(byId("restaurarCerrar"), "click", () => navigate("screen-main"));
    on(byId("restaurarAbrir"), "click", onAbrir);

    // agregar boletines (flujo de chips): "Añadir" / Enter encola un chip; los
    // dos botones de envío mandan el lote (con o sin actualización posterior).
    on(byId("btn-agregar"), "click", encolarChip);
    on(byId("boletin-input"), "keydown", (e) => {
      if (e.key === "Enter") { e.preventDefault(); encolarChip(); }
    });
    on(byId("btn-solo-agregar"), "click", iniciarAgregarRellenar);
    on(byId("btn-agregar-actualizar"), "click", () => enviarLote(true));

    // segmentado de TEMA
    const segTema = byId("seg-tema");
    if (segTema) {
      segTema.querySelectorAll(".seg-opt").forEach((opt) => {
        opt.addEventListener("click", () => { applyTheme(opt.dataset.mode); setActiveOpt(segTema, opt); });
      });
      setActiveOpt(segTema, segTema.querySelector('[data-mode="dark"]'));
    }
    applyTheme("dark");
    mqlDark.addEventListener("change", () => { if (themeMode === "system") applyTheme("system"); });

    // segmentado de IDIOMA
    const segIdioma = byId("seg-idioma");
    if (segIdioma) {
      segIdioma.querySelectorAll(".seg-opt").forEach((opt) => {
        opt.addEventListener("click", () => {
          setActiveOpt(segIdioma, opt);
          if (opt.dataset.lang !== lang) applyLanguage(opt.dataset.lang);
        });
      });
      setActiveOpt(segIdioma, segIdioma.querySelector('[data-lang="es"]'));
    }

    // resumen inicial = estado vacío
    renderSummary();

    // splash
    initSplash();

    // disclosure "Detalles" con apertura/cierre animados
    initDetalles();

    if (!isBridge()) {
      console.info("[preview] window.pywebview ausente: modo previsualización. " +
                   "Pulsar 'Actualizar Planilla' corre una simulación local.");
    }
  }

  // helper de enlace que tolera elementos ausentes
  function on(el, evt, fn) { if (el) el.addEventListener(evt, fn); }

  // recolocar glides cuando carguen las fuentes (los anchos pueden cambiar)
  window.addEventListener("load", () => {
    positionGlide(byId("seg-tema"));
    positionGlide(byId("seg-idioma"));
  });


  /* -----------------------------------------------------------------------
     EXPOSICIÓN DE LOS HANDLERS QUE LLAMA EL BRIDGE (Python -> JS)
     ----------------------------------------------------------------------- */
  window.onLog = onLog;
  window.onProgress = onProgress;
  window.onDone = onDone;
  window.onError = onError;
  window.onConfig = onConfig;
  window.onRestored = onRestored;
  window.onChipValidado = onChipValidado;
  window.onLoteAgregado = onLoteAgregado;
  window.onAgregarRellenado = onAgregarRellenado;
  window.onTotal = onTotal;   // opcional

  // arranque
  if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", init);
  } else {
    init();
  }

  // pywebview inyecta la api DESPUÉS de DOMContentLoaded; este evento avisa
  // cuando ya está lista. El logo ya va embebido en el HTML; aquí solo se
  // adopta el archivo recordado (config).
  window.addEventListener("pywebviewready", function () {
    if (window.pywebview && window.pywebview.api && window.pywebview.api.obtener_config) {
      window.pywebview.api.obtener_config()
        .then(function (cfg) {
          if (cfg && window.onConfig) window.onConfig(cfg);
        })
        .catch(function () {});
    }
  });
})();
