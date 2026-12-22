(function () {
  "use strict";

  var KEY_ACTIVO = "autoguardado_activo";
  var KEY_MINUTOS = "autoguardado_minutos";
  var KEY_AUTO_REPARAR = "autoguardado_auto_reparar";
  var KEY_ULTIMO = "autoguardado_ultimo";
  var KEY_ULTIMA_REP = "autoguardado_ultima_rep";
  var REPAIR_BASE = "http://127.0.0.1:18765";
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

  function isAutoReparar() {
    return storageGet(KEY_AUTO_REPARAR, "1") === "1";
  }

  function setAutoReparar(val) {
    storageSet(KEY_AUTO_REPARAR, val ? "1" : "0");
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

  function formatHora() {
    var ahora = new Date();
    return (
      String(ahora.getHours()).padStart(2, "0") +
      ":" +
      String(ahora.getMinutes()).padStart(2, "0") +
      ":" +
      String(ahora.getSeconds()).padStart(2, "0")
    );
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

  function isSpreadsheetsApp() {
    var app = window.Application;
    if (!app) return false;
    try {
      var name = String(app.Name || "");
      if (/Spreadsheets|Excel|Sheets|^ET$/i.test(name)) return true;
      if (/Writer|Word|Docs|Presentation|PowerPoint|Slides/i.test(name)) return false;
      if (app.Workbooks && !app.Documents && !app.Presentations) return true;
    } catch (_) {}
    return false;
  }

  function isXlsxLocal(fullName) {
    return (
      typeof fullName === "string" &&
      fullName.charAt(0) === "/" &&
      !/^https?:/i.test(fullName) &&
      /\.(xlsx|xlsm)$/i.test(fullName)
    );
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

  function postRepairService(endpoint, payload, onDone) {
    try {
      var xhr = new XMLHttpRequest();
      xhr.open("POST", REPAIR_BASE + endpoint, true);
      xhr.setRequestHeader("Content-Type", "application/json");
      xhr.timeout = 8000;
      xhr.onreadystatechange = function () {
        if (xhr.readyState === 4 && typeof onDone === "function") {
          var data = null;
          try { data = JSON.parse(xhr.responseText || "{}"); } catch (_) {}
          onDone(xhr.status >= 200 && xhr.status < 300, data);
        }
      };
      xhr.onerror = function () {
        if (typeof onDone === "function") onDone(false, null);
      };
      xhr.ontimeout = function () {
        if (typeof onDone === "function") onDone(false, null);
      };
      xhr.send(JSON.stringify(payload || {}));
    } catch (_) {
      if (typeof onDone === "function") onDone(false, null);
    }
  }

  function snapshotPowerQueryAbiertos() {
    if (!isSpreadsheetsApp()) return;
    var coleccion = getOpenCollection(window.Application);
    if (!coleccion) return;
    try {
      var total = Number(coleccion.Count) || 0;
      for (var i = 1; i <= total; i++) {
        var doc = coleccion.Item(i);
        var fullName = String((doc && doc.FullName) || "");
        if (isXlsxLocal(fullName)) {
          postRepairService("/backup", { path: fullName });
        }
      }
    } catch (_) {}
  }

  function repararRuta(fullName, onDone) {
    if (!isXlsxLocal(fullName)) {
      if (typeof onDone === "function") onDone(false, { skipped: true });
      return;
    }
    postRepairService("/repair", { path: fullName }, function (ok, data) {
      if (ok && data && data.repaired) {
        storageSet(KEY_ULTIMA_REP, formatHora());
      }
      if (typeof onDone === "function") onDone(ok, data);
    });
  }

  function notify(msg) {
    try {
      if (window.Application && typeof window.Application.alert === "function") {
        window.Application.alert(msg);
      } else {
        window.alert(msg);
      }
    } catch (_) {}
  }

  function guardarAbiertos() {
    var app = window.Application;
    var coleccion = getOpenCollection(app);
    if (!coleccion) return 0;

    var guardados = 0;
    var total = 0;
    var autoRep = isSpreadsheetsApp() && isAutoReparar();
    try {
      total = Number(coleccion.Count) || 0;
    } catch (_) {
      return 0;
    }

    for (var i = 1; i <= total; i++) {
      try {
        var doc = coleccion.Item(i);
        var fullName = String((doc && doc.FullName) || "");
        if (autoRep && isXlsxLocal(fullName)) {
          postRepairService("/backup", { path: fullName });
        }
        if (!debeGuardarse(doc)) continue;
        doc.Save();
        guardados++;
        if (autoRep && isXlsxLocal(fullName)) {
          (function (p) {
            setTimeout(function () { repararRuta(p); }, 250);
          })(fullName);
        }
      } catch (_) {
        // Documento ocupado: se reintentará en el siguiente ciclo.
      }
    }

    if (guardados > 0) {
      storageSet(KEY_ULTIMO, formatHora() + " (" + guardados + ")");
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
        window.Application.ribbonUI.InvalidateControl("tglAutoReparar");
      }
    } catch (_) {}
  }

  window.AutoGuardadoAPI = {
    isSpreadsheets: isSpreadsheetsApp,
    isActivo: isActivo,
    setActivo: setActivo,
    isAutoReparar: isAutoReparar,
    setAutoReparar: setAutoReparar,
    getMinutos: getMinutos,
    setMinutos: setMinutos,
    getUltimo: function () { return storageGet(KEY_ULTIMO, "—"); },
    getUltimaReparacion: function () { return storageGet(KEY_ULTIMA_REP, "—"); },
    reiniciar: function () {
      reiniciarTimer();
      invalidarRibbon();
    },
    guardarAhora: guardarAbiertos,
    repararActivo: function () { return window.OnRepairNow(); }
  };

  window.OnAddinLoad = function (ribbonUI) {
    try {
      if (window.Application && typeof window.Application.ribbonUI !== "object") {
        window.Application.ribbonUI = ribbonUI;
      }
    } catch (_) {}
    snapshotPowerQueryAbiertos();
    reiniciarTimer();
    return true;
  };

  window.OnGetVisibleExcelOnly = function () {
    return isSpreadsheetsApp();
  };

  window.OnGetPressedAuto = function () {
    return isActivo();
  };

  window.OnGetPressedRepair = function () {
    return isAutoReparar();
  };

  window.OnToggleAuto = function (control, pressed) {
    var nuevoEstado = typeof pressed === "boolean" ? pressed : !isActivo();
    setActivo(nuevoEstado);
    reiniciarTimer();
    invalidarRibbon();
  };

  window.OnToggleAutoRepair = function (control, pressed) {
    var nuevoEstado = typeof pressed === "boolean" ? pressed : !isAutoReparar();
    setAutoReparar(nuevoEstado);
    invalidarRibbon();
  };

  window.OnSaveNow = function () {
    var count = guardarAbiertos();
    var msg = count > 0
      ? "Se guardaron " + count + " documento(s) local(es)." + (isSpreadsheetsApp() && isAutoReparar() ? " Reparación Excel 365 ejecutada en segundo plano para archivos .xlsx/.xlsm." : "")
      : "No hay documentos locales con cambios pendientes (los documentos nuevos sin ruta o en la nube se omiten).";
    notify(msg);
  };

  window.OnRepairNow = function () {
    var app = window.Application;
    var doc = null;
    try {
      doc = (app && (app.ActiveWorkbook || app.ActiveDocument)) || null;
    } catch (_) {}
    if (!doc) {
      notify("No hay ningún libro .xlsx/.xlsm activo para reparar.");
      return;
    }
    var fullName = String(doc.FullName || "");
    if (!isXlsxLocal(fullName)) {
      notify("El archivo activo debe ser un libro local .xlsx o .xlsm ya guardado en disco.");
      return;
    }
    try {
      if (debeGuardarse(doc)) {
        doc.Save();
      }
    } catch (_) {}

    setTimeout(function () {
      repararRuta(fullName, function (ok, data) {
        if (!ok) {
          notify("No se pudo conectar con el servicio local de reparación (127.0.0.1:18765).\nAsegúrate de tener activo: systemctl --user status autoguardado-wps-repair.service");
        } else if (data && data.repaired) {
          notify("Archivo reparado para Microsoft Excel 365:\n" + fullName);
        } else {
          notify("El archivo no requería cambios (compatible con Excel 365):\n" + fullName);
        }
      });
    }, 250);
  };

  window.OnGetImage = function (control) {
    var id = control && control.Id ? control.Id : "";
    if (id === "btnConfigurar") return "images/settings.svg";
    if (id === "btnRepararExcel" || id === "tglAutoReparar") return "images/repair.svg";
    return "images/save.svg";
  };

  window.OnOpenConfig = function () {
    var url = getAddonBaseUrl() + "ui/config.html?et=" + (isSpreadsheetsApp() ? "1" : "0");
    try {
      if (window.Application && typeof window.Application.ShowDialog === "function") {
        var h = isSpreadsheetsApp() ? 360 : 270;
        window.Application.ShowDialog(url, "Configuración de Autoguardado", 440, h, true);
        reiniciarTimer();
        invalidarRibbon();
        return;
      }
    } catch (_) {}
    var actual = getMinutos();
    var resp = window.prompt("Minutos entre autoguardados locales (1 - 120):", String(actual));
    if (resp !== null) {
      setMinutos(resp);
      reiniciarTimer();
      invalidarRibbon();
    }
  };

  snapshotPowerQueryAbiertos();
  reiniciarTimer();
})();
