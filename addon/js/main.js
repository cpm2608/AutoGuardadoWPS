(function () {
  "use strict";

  var KEY_ACTIVO = "autoguardado_activo";
  var KEY_MINUTOS = "autoguardado_minutos";
  var KEY_ULTIMO = "autoguardado_ultimo";
  var timerId = null;

  function storageGet(key, fallback) {
    try {
      if (window.Application && window.Application.PluginStorage) {
        var v = window.Application.PluginStorage.getItem(key);
        if (v !== undefined && v !== null && v !== "") return String(v);
      }
    } catch (_) {}
    try {
      var lv = window.localStorage.getItem(key);
      if (lv !== null && lv !== "") return lv;
    } catch (_) {}
    return fallback;
  }

  function storageSet(key, value) {
    var s = String(value);
    try {
      if (window.Application && window.Application.PluginStorage) {
        window.Application.PluginStorage.setItem(key, s);
      }
    } catch (_) {}
    try {
      window.localStorage.setItem(key, s);
    } catch (_) {}
  }

  function isActivo() {
    return storageGet(KEY_ACTIVO, "1") === "1";
  }

  function setActivo(activo) {
    storageSet(KEY_ACTIVO, activo ? "1" : "0");
  }

  function getMinutos() {
    var m = parseInt(storageGet(KEY_MINUTOS, "5"), 10);
    if (isNaN(m) || m < 1) m = 1;
    if (m > 120) m = 120;
    return m;
  }

  function setMinutos(minutos) {
    var m = parseInt(minutos, 10);
    if (isNaN(m) || m < 1) m = 1;
    if (m > 120) m = 120;
    storageSet(KEY_MINUTOS, m);
  }

  function getAddonBaseUrl() {
    var href = window.location.href || "";
    return href.replace(/[^/]*$/, "");
  }

  function getOpenCollection(app) {
    if (!app) return null;
    try {
      var name = String(app.Name || "");
      if (name.indexOf("Writer") !== -1 || app.Documents) return app.Documents;
      if (name.indexOf("Spreadsheets") !== -1 || name.indexOf("Excel") !== -1 || app.Workbooks) return app.Workbooks;
      if (name.indexOf("Presentation") !== -1 || name.indexOf("PowerPoint") !== -1 || app.Presentations) return app.Presentations;
    } catch (_) {}
    return app.Documents || app.Workbooks || app.Presentations || null;
  }

  function debeGuardarse(doc) {
    try {
      if (!doc) return false;
      var saved = Boolean(doc.Saved);
      var readOnly = Boolean(doc.ReadOnly);
      var path = String(doc.Path || "");
      var fullName = String(doc.FullName || "");

      if (saved) return false;
      if (readOnly) return false;
      if (!path) return false;
      if (/^https?:/i.test(fullName)) return false;
      return true;
    } catch (_) {
      return false;
    }
  }

  function guardarAbiertos() {
    var app = window.Application;
    var coleccion = getOpenCollection(app);
    if (!coleccion) return 0;

    var guardados = 0;
    var total = 0;
    try {
      total = Number(coleccion.Count) || 0;
    } catch (_) {
      return 0;
    }

    for (var i = 1; i <= total; i++) {
      try {
        var doc = coleccion.Item(i);
        if (!debeGuardarse(doc)) continue;
        doc.Save();
        guardados++;
      } catch (_) {
        // Documento ocupado: se reintentará en el siguiente ciclo.
      }
    }

    if (guardados > 0) {
      var ahora = new Date();
      var hh = String(ahora.getHours()).padStart(2, "0");
      var mm = String(ahora.getMinutes()).padStart(2, "0");
      var ss = String(ahora.getSeconds()).padStart(2, "0");
      storageSet(KEY_ULTIMO, hh + ":" + mm + ":" + ss + " (" + guardados + ")");
    }
    return guardados;
  }

  function detenerTimer() {
    if (timerId !== null) {
      clearInterval(timerId);
      timerId = null;
    }
  }

  function reiniciarTimer() {
    detenerTimer();
    if (!isActivo()) return;
    var ms = getMinutos() * 60 * 1000;
    timerId = setInterval(function () {
      if (isActivo()) guardarAbiertos();
    }, ms);
  }

  function invalidarRibbon() {
    try {
      if (window.Application && window.Application.ribbonUI) {
        window.Application.ribbonUI.InvalidateControl("tglAutoguardado");
      }
    } catch (_) {}
  }

  // API pública expuesta al diálogo de configuración y al ribbon.xml
  window.AutoGuardadoAPI = {
    isActivo: isActivo,
    setActivo: setActivo,
    getMinutos: getMinutos,
    setMinutos: setMinutos,
    getUltimo: function () { return storageGet(KEY_ULTIMO, "—"); },
    reiniciar: function () {
      reiniciarTimer();
      invalidarRibbon();
    },
    guardarAhora: guardarAbiertos
  };

  window.OnAddinLoad = function (ribbonUI) {
    try {
      if (window.Application && typeof window.Application.ribbonUI !== "object") {
        window.Application.ribbonUI = ribbonUI;
      }
    } catch (_) {}
    reiniciarTimer();
    return true;
  };

  window.OnGetPressedAuto = function () {
    return isActivo();
  };

  window.OnToggleAuto = function (control, pressed) {
    var nuevoEstado = typeof pressed === "boolean" ? pressed : !isActivo();
    setActivo(nuevoEstado);
    reiniciarTimer();
    invalidarRibbon();
  };

  window.OnSaveNow = function () {
    var count = guardarAbiertos();
    try {
      var msg = count > 0
        ? "Se guardaron " + count + " documento(s) local(es)."
        : "No hay documentos locales con cambios pendientes (los documentos nuevos sin ruta o en la nube se omiten).";
      if (window.Application && typeof window.Application.alert === "function") {
        window.Application.alert(msg);
      } else {
        window.alert(msg);
      }
    } catch (_) {}
  };

  window.OnGetImage = function (control) {
    var id = control && control.Id ? control.Id : "";
    if (id === "btnConfigurar") return "images/settings.svg";
    return "images/save.svg";
  };

  window.OnOpenConfig = function () {
    var url = getAddonBaseUrl() + "ui/config.html";
    try {
      if (window.Application && typeof window.Application.ShowDialog === "function") {
        window.Application.ShowDialog(url, "Configuración de Autoguardado", 420, 290, true);
        reiniciarTimer();
        invalidarRibbon();
        return;
      }
    } catch (_) {}
    // Respaldo simple si ShowDialog no estuviera disponible
    var actual = getMinutos();
    var resp = window.prompt("Minutos entre autoguardados locales (1 - 120):", String(actual));
    if (resp !== null) {
      setMinutos(resp);
      reiniciarTimer();
      invalidarRibbon();
    }
  };

  // Arranca el temporizador también al cargar index.html por si el host no dispara onLoad de inmediato.
  reiniciarTimer();
})();
