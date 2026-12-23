/**
 * Core Application Engine & Dual-Mode Client Runtime (SAS v2.1.0)
 * Mendukung eksekusi Dual-Host:
 *  - Hosting Eksternal Statis (GitHub Pages / Google Sites / Custom Domain) via Fetch JSON/REST
 *  - Google Apps Script iframe via google.script.run
 */
(function (global) {
  'use strict';

  var CFG = global.SAS_CONFIG || {};
  var PAGE_FILES = CFG.PAGE_FILES || {};
  var AUTH_PAGES = CFG.AUTH_PAGES || [];
  var DEFAULT_SETTINGS = CFG.DEFAULT_SETTINGS || {};
  var APP_VERSION = CFG.APP_VERSION || { version: 'v2.1.4', build: 'Build 81' };
  var VERSION_HISTORY = CFG.VERSION_HISTORY || [];

  global.APP_BUILD = APP_VERSION.build || 'Build 77';
  global.APP_URL = CFG.DEFAULT_WEB_APP_URL || '';

  // Deteksi halaman aktif dari atribut body atau nama file URL
  function detectCurrentPage() {
    if (document.body && document.body.getAttribute('data-page')) {
      return document.body.getAttribute('data-page');
    }
    var qp = '';
    try {
      qp = new URLSearchParams(window.location.search).get('page') || '';
    } catch (e) {}
    if (qp) return qp;

    var path = (window.location.pathname || '').split('/').pop() || 'index.html';
    path = path.toLowerCase();
    for (var key in PAGE_FILES) {
      if (PAGE_FILES.hasOwnProperty(key) && key && PAGE_FILES[key].toLowerCase() === path) {
        return key;
      }
    }
    return 'index';
  }
  global.CURRENT_PAGE = detectCurrentPage();

  function isAppsScriptHost() {
    try {
      var h = window.location.hostname || '';
      return h.indexOf('googleusercontent.com') !== -1 || h.indexOf('script.google.com') !== -1;
    } catch (e) {
      return false;
    }
  }

  function getApiBaseUrl() {
    try {
      var saved = localStorage.getItem('sas_exec_app_url') || '';
      if (saved && /\/exec$/i.test(saved)) return saved;
    } catch (e) {}
    return CFG.DEFAULT_WEB_APP_URL || '';
  }

  function getAppUrl() {
    if (isAppsScriptHost()) {
      var candidates = [];
      try { if (window.top && window.top.location) candidates.push(window.top.location.href); } catch (e) {}
      try { if (document.referrer) candidates.push(document.referrer); } catch (e) {}
      candidates.push(global.APP_URL || '');
      candidates.push(window.location.href || '');
      for (var i = 0; i < candidates.length; i++) {
        var s = String(candidates[i] || '').split('?')[0].split('#')[0];
        if (s.indexOf('/macros/s/') !== -1 && /\/exec$/i.test(s)) return s;
      }
    }
    return getApiBaseUrl();
  }
  global.getAppUrl = getAppUrl;

  // Sinkronisasi cache client per build
  (function syncClientBuildCache() {
    try {
      if (global.APP_BUILD && sessionStorage.getItem('sas_cache_build') !== global.APP_BUILD) {
        sessionStorage.removeItem('sas_cache_bundle');
        sessionStorage.removeItem('sas_cache_time');
        sessionStorage.setItem('sas_cache_build', global.APP_BUILD);
      }
    } catch (e) {}
  })();

  // ============================================================================
  // DUAL-MODE API CLIENT (GET anti-cache + POST text/plain anti-CORS-preflight)
  // ============================================================================
  var GET_ACTIONS = {
    ping: true,
    getInitialData: true,
    apiGetInitialData: true,
    getDataSlices: true,
    apiGetDataSlices: true,
    getDHBAData: true,
    apiGetDHBAData: true,
    apiGetDocumentDetail: true,
    apiGetPaktaIntegritasArchives: true,
    apiGetTemplatePaktaList: true,
    apiGetRekonsiliasiData: true,
    apiGetFreshSettings: true,
    apiGetKopBase64: true,
    getAssetDataUrl: true,
    apiGetAssetDataUrl: true,
    apiGetDatabaseInfo: true,
    apiGetCurrentServiceUrl: true
  };

  async function sasApiCall(action, args) {
    // Jika dijalankan langsung di dalam iframe Google Apps Script asli
    if (isAppsScriptHost() && global.google && global.google.script && global.google.script.run && !global.google.script.run.__isShim) {
      return new Promise(function (resolve, reject) {
        var runner = global.google.script.run
          .withSuccessHandler(resolve)
          .withFailureHandler(reject);
        if (typeof runner[action] === 'function') {
          runner[action].apply(runner, args || []);
        } else {
          reject(new Error('Fungsi server tidak ditemukan: ' + action));
        }
      });
    }

    var baseUrl = getApiBaseUrl();
    if (!baseUrl) {
      throw new Error('URL Web App (/exec) Google Apps Script belum dikonfigurasi di assets/config.js.');
    }

    var controller = new AbortController();
    var timeoutId = setTimeout(function () { controller.abort(); }, 60000);

    try {
      var resp;
      if (GET_ACTIONS[action] && (!args || JSON.stringify(args).length < 1500)) {
        var qs = '?action=' + encodeURIComponent(action) + '&_t=' + Date.now();
        if (args && args.length > 0) {
          qs += '&args=' + encodeURIComponent(JSON.stringify(args));
        }
        resp = await fetch(baseUrl + qs, {
          method: 'GET',
          redirect: 'follow',
          signal: controller.signal
        });
      } else {
        resp = await fetch(baseUrl, {
          method: 'POST',
          headers: { 'Content-Type': 'text/plain;charset=utf-8' },
          redirect: 'follow',
          body: JSON.stringify({ action: action, args: args || [] }),
          signal: controller.signal
        });
      }

      if (!resp.ok) {
        throw new Error('HTTP ' + resp.status + ' dari server Apps Script');
      }
      var text = await resp.text();
      var parsed;
      try {
        parsed = JSON.parse(text);
      } catch (eJson) {
        throw new Error('Respons server bukan JSON valid (pastikan Web App sudah di-deploy dengan akses ANYONE_ANONYMOUS).');
      }
      return parsed;
    } finally {
      clearTimeout(timeoutId);
    }
  }
  global.sasApiCall = sasApiCall;

  // Pasang shim google.script.run jika berjalan di Hosting Eksternal (GitHub Pages / Google Sites)
  (function installGasRunShim() {
    if (global.google && global.google.script && global.google.script.run && !global.google.script.run.__isShim) {
      return; // Runtime GAS asli sudah tersedia
    }
    function createRunner(successFn, failureFn) {
      var target = {
        __isShim: true,
        withSuccessHandler: function (fn) {
          return createRunner(typeof fn === 'function' ? fn : successFn, failureFn);
        },
        withFailureHandler: function (fn) {
          return createRunner(successFn, typeof fn === 'function' ? fn : failureFn);
        }
      };
      return new Proxy(target, {
        get: function (obj, prop) {
          if (prop in obj) return obj[prop];
          return function () {
            var callArgs = Array.prototype.slice.call(arguments);
            sasApiCall(String(prop), callArgs)
              .then(function (res) {
                if (typeof successFn === 'function') successFn(res);
              })
              .catch(function (err) {
                if (typeof failureFn === 'function') failureFn(err);
              });
          };
        }
      });
    }
    global.google = global.google || {};
    global.google.script = global.google.script || {};
    global.google.script.run = createRunner(null, null);
  })();

  // ============================================================================
  // PROGRESS BAR & NAVIGATION
  // ============================================================================
  function showNavigationProgress() {
    try {
      var bar = document.getElementById('globalNavProgressBar');
      if (!bar) {
        bar = document.createElement('div');
        bar.id = 'globalNavProgressBar';
        bar.style.cssText = 'position:fixed;top:0;left:0;height:3px;width:0%;background:linear-gradient(90deg,#4f46e5,#06b6d4,#10b981);z-index:9999999;box-shadow:0 0 10px rgba(79,70,229,0.7);transition:width 0.35s cubic-bezier(0.4,0,0.2,1),opacity 0.25s ease;pointer-events:none;';
        document.body.appendChild(bar);
      }
      bar.style.opacity = '1';
      bar.style.width = '35%';
      setTimeout(function () { if (bar) bar.style.width = '75%'; }, 180);
      setTimeout(function () { if (bar) bar.style.width = '90%'; }, 600);
    } catch (e) {}
  }
  global.showNavigationProgress = showNavigationProgress;

  function completeNavigationProgress() {
    try {
      var bar = document.getElementById('globalNavProgressBar');
      if (bar) {
        bar.style.width = '100%';
        setTimeout(function () {
          if (bar) {
            bar.style.opacity = '0';
            setTimeout(function () {
              if (bar && bar.parentElement) bar.parentElement.removeChild(bar);
            }, 350);
          }
        }, 180);
      }
    } catch (e) {}
  }
  global.completeNavigationProgress = completeNavigationProgress;

  global.showLoading = function (show) {
    if (show) showNavigationProgress();
    else completeNavigationProgress();
  };

  global.escapeHtml = function (text) {
    if (text === null || text === undefined) return '';
    return String(text)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#039;');
  };

  function buildPageHref(page, params) {
    var cleanPage = String(page || 'index').trim().toLowerCase();
    if (isAppsScriptHost()) {
      var baseUrl = getAppUrl();
      var q = '?page=' + encodeURIComponent(cleanPage);
      if (params && typeof params === 'object') {
        for (var k in params) {
          if (params.hasOwnProperty(k)) {
            q += '&' + encodeURIComponent(k) + '=' + encodeURIComponent(params[k]);
          }
        }
      }
      return (baseUrl || '') + q;
    }

    var file = PAGE_FILES[cleanPage] || (cleanPage + '.html');
    var qs = [];
    if (params && typeof params === 'object') {
      for (var k2 in params) {
        if (params.hasOwnProperty(k2) && params[k2] !== undefined && params[k2] !== null && params[k2] !== '') {
          qs.push(encodeURIComponent(k2) + '=' + encodeURIComponent(params[k2]));
        }
      }
    }
    return file + (qs.length > 0 ? '?' + qs.join('&') : '');
  }
  global.buildPageHref = buildPageHref;

  function navigateTo(page, params) {
    if (typeof global.closeAdminSidebar === 'function') {
      try { global.closeAdminSidebar(); } catch (e) {}
    }
    if (typeof global.closePublicMobileDrawer === 'function') {
      try { global.closePublicMobileDrawer(); } catch (e) {}
    }
    showNavigationProgress();
    var targetUrl = buildPageHref(page, params);
    if (isAppsScriptHost()) {
      try {
        if (window.top && window.top !== window) {
          window.top.location.href = targetUrl;
          return;
        }
      } catch (e) {}
    }
    window.location.href = targetUrl;
  }
  global.navigateTo = navigateTo;

  function safeReload(optPage) {
    var p = optPage || detectCurrentPage();
    navigateTo(p || 'dashboard');
  }
  global.safeReload = safeReload;

  function openAdminPortal() {
    var isAuth = false;
    try { isAuth = (localStorage.getItem('sas_admin_auth') === '1'); } catch (e) {}
    navigateTo(isAuth ? 'dashboard' : 'login');
  }
  global.openAdminPortal = openAdminPortal;

  // ============================================================================
  // APPSTORE (2-TIER SWR CACHE: localStorage + DATA_VERSION + SLICE DEDUP)
  // ============================================================================
  var CACHE_BUNDLE_KEY = 'sas_cache_bundle_v2';
  var CACHE_TIME_KEY = 'sas_cache_time_v2';
  var CACHE_VER_KEY = 'sas_cache_data_version';

  function readPersistedBundle() {
    try {
      var raw = localStorage.getItem(CACHE_BUNDLE_KEY) || sessionStorage.getItem('sas_cache_bundle');
      var t = parseInt(localStorage.getItem(CACHE_TIME_KEY) || sessionStorage.getItem('sas_cache_time') || '0', 10);
      var ver = localStorage.getItem(CACHE_VER_KEY) || '';
      if (!raw) return null;
      return { data: JSON.parse(raw), time: t, dataVersion: ver };
    } catch (e) {
      return null;
    }
  }

  function writePersistedBundle(bundle) {
    if (!bundle) return;
    try {
      var json = JSON.stringify(bundle);
      localStorage.setItem(CACHE_BUNDLE_KEY, json);
      localStorage.setItem(CACHE_TIME_KEY, String(Date.now()));
      if (bundle.dataVersion) localStorage.setItem(CACHE_VER_KEY, String(bundle.dataVersion));
      if (bundle.settings) localStorage.setItem('sas_cached_settings', JSON.stringify(bundle.settings));
    } catch (eLs) {
      try {
        sessionStorage.setItem('sas_cache_bundle', JSON.stringify(bundle));
        sessionStorage.setItem('sas_cache_time', String(Date.now()));
      } catch (eSs) {}
    }
  }

  global.AppStore = {
    data: null,
    isLoaded: false,
    _subscribers: [],
    _inFlightCallbacks: [],
    _isFetching: false,
    _slicePromises: {},
    _hydratedFromSSR: false,

    subscribe: function (fn) {
      if (typeof fn === 'function' && this._subscribers.indexOf(fn) === -1) {
        this._subscribers.push(fn);
      }
    },

    _notifySubscribers: function (payload) {
      for (var i = 0; i < this._subscribers.length; i++) {
        try { this._subscribers[i](payload); } catch (eSub) {}
      }
    },

    loadInitialData: function (callback, forceRefresh) {
      var self = this;
      if (!forceRefresh && self.data && self.isLoaded) {
        if (typeof callback === 'function') callback(self.data);
        return;
      }

      if (!forceRefresh) {
        var persisted = readPersistedBundle();
        if (persisted && persisted.data && persisted.data.settings) {
          var ageMs = Date.now() - persisted.time;
          self.data = persisted.data;
          self.isLoaded = true;
          applySettingsToDOM(persisted.data.settings);
          if (typeof callback === 'function') callback(self.data);

          // Validasi ringan via ping / background revalidation jika cache > 30 detik
          if (ageMs > 30000) {
            setTimeout(function () {
              sasApiCall('ping', []).then(function (pRes) {
                if (pRes && pRes.dataVersion && String(pRes.dataVersion) !== String(persisted.dataVersion)) {
                  self.fetchFromServer(null, true);
                } else if (ageMs > 600000) {
                  self.fetchFromServer(null, true);
                }
              }).catch(function () {});
            }, 300);
          }
          return;
        }
      }

      self.fetchFromServer(callback, false);
    },

    fetchFromServer: function (callback, isBackground) {
      var self = this;
      if (!isBackground && typeof callback === 'function') {
        self._inFlightCallbacks.push(callback);
      }
      if (self._isFetching) return;
      self._isFetching = true;

      sasApiCall('apiGetInitialData', [])
        .then(function (res) {
          self._isFetching = false;
          var cbs = self._inFlightCallbacks.splice(0, self._inFlightCallbacks.length);
          if (res && res.success !== false) {
            self.data = res;
            self.isLoaded = true;
            if (res.settings) applySettingsToDOM(res.settings);
            writePersistedBundle(res);
            for (var i = 0; i < cbs.length; i++) {
              try { cbs[i](res); } catch (eCb) {}
            }
            self._notifySubscribers(res);
          }
        })
        .catch(function (err) {
          self._isFetching = false;
          self._inFlightCallbacks = [];
          if (!isBackground && typeof global.showGlobalToast === 'function') {
            global.showGlobalToast('Gagal memuat data server: ' + (err.message || err), 'danger');
          }
        });
    },

    fetchSlices: function (slices, callback, forceFresh) {
      var self = this;
      var list = Array.isArray(slices) ? slices : [String(slices || '')];
      var key = list.slice().sort().join(',') + (forceFresh ? ':fresh' : '');
      if (!self._slicePromises[key]) {
        self._slicePromises[key] = sasApiCall('apiGetDataSlices', [list, !!forceFresh])
          .then(function (res) {
            delete self._slicePromises[key];
            if (res && res.success !== false) {
              if (!self.data) self.data = {};
              for (var k in res) {
                if (res.hasOwnProperty(k) && k !== 'success') {
                  self.data[k] = res[k];
                }
              }
              self.isLoaded = true;
              if (res.settings) applySettingsToDOM(res.settings);
              writePersistedBundle(self.data);
              self._notifySubscribers(self.data);
            }
            return res;
          })
          .catch(function (err) {
            delete self._slicePromises[key];
            if (typeof global.showGlobalToast === 'function') {
              global.showGlobalToast('Gagal menyinkronkan data: ' + (err.message || err), 'danger');
            }
            throw err;
          });
      }
      self._slicePromises[key].then(function (res) {
        if (typeof callback === 'function') callback(res, self.data);
      }).catch(function () {});
    },

    clearClientCache: function () {
      this.data = null;
      this.isLoaded = false;
      this._hydratedFromSSR = false;
      try {
        localStorage.removeItem(CACHE_BUNDLE_KEY);
        localStorage.removeItem(CACHE_TIME_KEY);
        localStorage.removeItem(CACHE_VER_KEY);
        sessionStorage.removeItem('sas_cache_bundle');
        sessionStorage.removeItem('sas_cache_time');
      } catch (e) {}
    }
  };

  // ============================================================================
  // SIGNATURE PAD CLASS
  // ============================================================================
  class SimpleSignaturePad {
    constructor(canvas, options) {
      options = options || {};
      this.canvas = canvas;
      this.ctx = canvas.getContext('2d');
      this.strokeColor = options.strokeColor || '#0f172a';
      this.lineWidth = options.lineWidth || 2.2;
      this.onChange = options.onChange || null;
      this.onEnd = options.onEnd || null;
      this.isDrawing = false;
      this.hasDrawn = false;
      this._cssW = 0;
      this._cssH = 0;
      this.initCanvas();
      this.bindEvents();
    }
    initCanvas() {
      var ratio = Math.max(window.devicePixelRatio || 1, 1);
      var rect = this.canvas.getBoundingClientRect();
      var width = rect.width || this.canvas.offsetWidth || 300;
      var height = rect.height || this.canvas.offsetHeight || 110;
      if (width <= 0) width = 300;
      if (height <= 0) height = 110;
      this._cssW = width;
      this._cssH = height;
      this.canvas.width = Math.round(width * ratio);
      this.canvas.height = Math.round(height * ratio);
      this.ctx.setTransform(1, 0, 0, 1, 0, 0);
      this.ctx.scale(ratio, ratio);
      this.ctx.strokeStyle = this.strokeColor;
      this.ctx.lineWidth = this.lineWidth;
      this.ctx.lineCap = 'round';
      this.ctx.lineJoin = 'round';
    }
    ensureSized() {
      var rect = this.canvas.getBoundingClientRect();
      if (rect.width > 10 && rect.height > 10 && (Math.abs(rect.width - this._cssW) > 4 || Math.abs(rect.height - this._cssH) > 4)) {
        var prev = this.hasDrawn ? this.canvas.toDataURL('image/png') : '';
        this.initCanvas();
        if (prev) this.fromDataURL(prev);
      }
    }
    _emitChange() {
      var url = this.toDataURL();
      if (typeof this.onChange === 'function') this.onChange(url);
      if (typeof this.onEnd === 'function') this.onEnd(url);
    }
    getPos(event) {
      var rect = this.canvas.getBoundingClientRect();
      var clientX = (event.touches && event.touches.length > 0) ? event.touches[0].clientX : event.clientX;
      var clientY = (event.touches && event.touches.length > 0) ? event.touches[0].clientY : event.clientY;
      return { x: clientX - rect.left, y: clientY - rect.top };
    }
    bindEvents() {
      var self = this;
      var start = function (e) {
        e.preventDefault();
        self.ensureSized();
        self.isDrawing = true;
        self.hasDrawn = true;
        var pos = self.getPos(e);
        self.ctx.beginPath();
        self.ctx.moveTo(pos.x, pos.y);
        self.ctx.lineTo(pos.x + 0.01, pos.y + 0.01);
        self.ctx.stroke();
      };
      var move = function (e) {
        if (!self.isDrawing) return;
        e.preventDefault();
        var pos = self.getPos(e);
        self.ctx.lineTo(pos.x, pos.y);
        self.ctx.stroke();
        if (typeof self.onChange === 'function') self.onChange(self.toDataURL());
      };
      var stop = function () {
        if (self.isDrawing) {
          self.isDrawing = false;
          self.ctx.closePath();
          self._emitChange();
        }
      };
      this.canvas.addEventListener('mousedown', start);
      window.addEventListener('mousemove', move);
      window.addEventListener('mouseup', stop);
      this.canvas.addEventListener('touchstart', start, { passive: false });
      this.canvas.addEventListener('touchmove', move, { passive: false });
      window.addEventListener('touchend', stop);
    }
    clear() {
      this.ctx.clearRect(0, 0, this.canvas.width, this.canvas.height);
      this.hasDrawn = false;
      if (typeof this.onChange === 'function') this.onChange('');
      if (typeof this.onEnd === 'function') this.onEnd('');
    }
    fromDataURL(dataUrl, callback) {
      var self = this;
      if (!dataUrl) {
        this.clear();
        if (callback) callback();
        return;
      }
      var img = new Image();
      img.onload = function () {
        self.ctx.clearRect(0, 0, self.canvas.width, self.canvas.height);
        var rect = self.canvas.getBoundingClientRect();
        var width = rect.width || self.canvas.offsetWidth || self._cssW || 300;
        var height = rect.height || self.canvas.offsetHeight || self._cssH || 110;
        self.ctx.drawImage(img, 0, 0, width, height);
        self.hasDrawn = true;
        if (callback) callback();
      };
      img.src = dataUrl;
    }
    isEmpty() { return !this.hasDrawn; }
    toDataURL() { return this.hasDrawn ? this.canvas.toDataURL('image/png') : ''; }
  }
  global.SimpleSignaturePad = SimpleSignaturePad;

  // ============================================================================
  // DYNAMIC SHELL RENDERING (HEADER, SIDEBAR, MODALS, SETTINGS HYDRATION)
  // ============================================================================
  function getEffectiveSettings() {
    var merged = Object.assign({}, DEFAULT_SETTINGS);
    try {
      var raw = localStorage.getItem('sas_cached_settings');
      if (raw) {
        var parsed = JSON.parse(raw);
        if (parsed && typeof parsed === 'object') Object.assign(merged, parsed);
      }
    } catch (e) {}
    if (global.AppStore && global.AppStore.data && global.AppStore.data.settings) {
      Object.assign(merged, global.AppStore.data.settings);
    }
    return merged;
  }
  global.getEffectiveSettings = getEffectiveSettings;

  function buildKopInnerHtml(settings) {
    var s = settings || {};
    var mode = s.kop_mode || 'image';
    var bannerFallback = s.kop_header || s.kop_image_path || DEFAULT_SETTINGS.kop_header || '';
    var banner = (s.kop_base64 && String(s.kop_base64).indexOf('data:image/') === 0) ? s.kop_base64 : bannerFallback;
    var logoFallback = s.school_logo || s.logo_path || DEFAULT_SETTINGS.school_logo || '';
    var logo = (s.logo_base64 && String(s.logo_base64).indexOf('data:image/') === 0) ? s.logo_base64 : logoFallback;

    if (mode !== 'text' && banner) {
      return {
        className: 'kop-surat-banner',
        html: '<img referrerpolicy="no-referrer" src="' + global.escapeHtml(banner) + '" data-fallback="' + global.escapeHtml(bannerFallback) + '" onerror="if(this.dataset.fallback && this.src !== this.dataset.fallback){this.src=this.dataset.fallback;}" alt="Kop Surat Resmi" style="width:100%;max-height:110px;object-fit:contain;display:block;margin:0 auto;">'
      };
    }
    return {
      className: 'kop-surat',
      html:
        '<div class="kop-logo">' +
        (logo ? '<img referrerpolicy="no-referrer" src="' + global.escapeHtml(logo) + '" data-fallback="' + global.escapeHtml(logoFallback) + '" onerror="if(this.dataset.fallback && this.src !== this.dataset.fallback){this.src=this.dataset.fallback;}" alt="Logo">' : '') +
        '</div>' +
        '<div class="kop-text">' +
        '<div class="kop-line-1">' + global.escapeHtml(s.kop_baris_1 || 'PEMERINTAH PROVINSI FYJ') + '</div>' +
        '<div class="kop-line-2">' + global.escapeHtml(s.kop_baris_2 || 'DINAS PENDIDIKAN KEPEMUDAAN DAN OLAHRAGA') + '</div>' +
        '<div class="kop-line-3">' + global.escapeHtml(s.kop_baris_3 || s.nama_sekolah || 'SMK NEGERI FYJ CHANNEL') + '</div>' +
        '<div class="kop-contact">' + global.escapeHtml(s.kop_telepon || '') + (s.kop_website ? ' &bull; ' + global.escapeHtml(s.kop_website) : '') + '</div>' +
        '</div>'
    };
  }
  global.buildKopInnerHtml = buildKopInnerHtml;

  function applySettingsToDOM(settings) {
    if (!settings) return;
    var logoUrl = settings.logo_base64 || settings.school_logo || settings.logo_path || DEFAULT_SETTINGS.school_logo;
    var namaSekolah = settings.nama_sekolah || DEFAULT_SETTINGS.nama_sekolah;
    var headerLogo = document.getElementById('headerLogoImg');
    if (headerLogo && logoUrl) headerLogo.src = logoUrl;
    document.querySelectorAll('.js-school-logo').forEach(function (img) {
      if (logoUrl) img.src = logoUrl;
    });
    document.querySelectorAll('.js-school-name').forEach(function (el) {
      el.textContent = namaSekolah;
    });
    var brandTitle = document.querySelector('.admin-navbar .brand-title');
    if (brandTitle) brandTitle.textContent = namaSekolah;

    // Sinkronkan Kop Surat pada seluruh elemen pratinjau dokumen A4
    var kopRendered = buildKopInnerHtml(settings);
    ['previewKopSurat', 'previewKopSuratDH', 'previewKopSuratBA1', 'previewKopSuratBA2'].forEach(function (id) {
      var el = document.getElementById(id);
      if (el) {
        el.className = kopRendered.className;
        el.innerHTML = kopRendered.html;
      }
    });
  }
  global.applySettingsToDOM = applySettingsToDOM;

  function renderModals() {
    var mount = document.getElementById('appModalsMount');
    if (!mount) return;
    mount.innerHTML =
      '<div id="modalConfirmResetGlobal" class="custom-modal" style="display:none;position:fixed;inset:0;background:rgba(15,23,42,0.6);z-index:999999;align-items:center;justify-content:center;">' +
        '<div style="background:#fff;width:90%;max-width:460px;border-radius:14px;padding:1.5rem;margin-top:20px;margin-bottom:2rem;box-shadow:0 20px 40px rgba(0,0,0,0.25);border-top:4px solid var(--danger);">' +
          '<div style="display:flex;align-items:flex-start;gap:1rem;margin-bottom:1.25rem;">' +
            '<div style="width:44px;height:44px;border-radius:50%;background:#fee2e2;color:#dc2626;display:flex;align-items:center;justify-content:center;font-size:1.4rem;flex-shrink:0;"><i class="bi bi-exclamation-triangle-fill"></i></div>' +
            '<div><h3 id="confirmResetTitle" style="font-size:1.15rem;font-weight:700;color:#0f172a;margin-bottom:0.35rem;">Konfirmasi Hapus Semua Data</h3><p id="confirmResetMessage" style="font-size:0.875rem;color:#475569;line-height:1.5;margin:0;">Tindakan ini akan menghapus seluruh data secara permanen dari sistem untuk memulai dari awal.</p></div>' +
          '</div>' +
          '<div style="background:#fff1f2;border:1px solid #fecdd3;border-radius:8px;padding:0.75rem 1rem;margin-bottom:1.25rem;font-size:0.825rem;color:#9f1239;display:flex;align-items:center;gap:0.5rem;"><i class="bi bi-info-circle-fill"></i><span>Apakah Anda yakin ingin melanjutkan tindakan ini?</span></div>' +
          '<div style="display:flex;gap:0.75rem;justify-content:flex-end;">' +
            '<button type="button" class="btn btn-secondary" onclick="closeConfirmResetModal()" style="min-width:100px;"><i class="bi bi-x-lg"></i> Tidak</button>' +
            '<button type="button" class="btn btn-danger" id="btnConfirmResetProceed" onclick="proceedConfirmReset()" style="min-width:110px;"><i class="bi bi-arrow-right-circle-fill"></i> Lanjut</button>' +
          '</div>' +
        '</div>' +
      '</div>' +
      '<div id="modalGlobalConfirmDialog" class="custom-modal" style="display:none;position:fixed;inset:0;background:rgba(15,23,42,0.6);z-index:999999;align-items:center;justify-content:center;">' +
        '<div id="globalConfirmCard" style="background:#fff;width:90%;max-width:470px;border-radius:14px;padding:1.5rem;margin-top:25px;margin-bottom:2rem;box-shadow:0 20px 45px rgba(0,0,0,0.25);border-top:4px solid var(--danger);">' +
          '<div style="display:flex;align-items:flex-start;gap:1rem;margin-bottom:1.25rem;">' +
            '<div id="globalConfirmIconBox" style="width:44px;height:44px;border-radius:50%;background:#fee2e2;color:#dc2626;display:flex;align-items:center;justify-content:center;font-size:1.4rem;flex-shrink:0;"><i id="globalConfirmIcon" class="bi bi-exclamation-triangle-fill"></i></div>' +
            '<div><h3 id="globalConfirmTitle" style="font-size:1.15rem;font-weight:700;color:#0f172a;margin-bottom:0.35rem;">Konfirmasi Tindakan</h3><p id="globalConfirmMessage" style="font-size:0.885rem;color:#475569;line-height:1.5;margin:0;">Apakah Anda yakin ingin melanjutkan tindakan ini?</p></div>' +
          '</div>' +
          '<div style="display:flex;gap:0.75rem;justify-content:flex-end;">' +
            '<button type="button" class="btn btn-secondary" id="btnGlobalConfirmCancel" onclick="closeGlobalConfirmDialog()" style="min-width:100px;"><i class="bi bi-x-lg"></i> Tidak</button>' +
            '<button type="button" class="btn btn-danger" id="btnGlobalConfirmProceed" style="min-width:110px;"><i class="bi bi-check-circle-fill"></i> Lanjut</button>' +
          '</div>' +
        '</div>' +
      '</div>' +
      '<div id="modalGlobalNotificationDialog" class="custom-modal" style="display:none;position:fixed;inset:0;background:rgba(15,23,42,0.6);z-index:999999;align-items:center;justify-content:center;">' +
        '<div class="notification-popup-card" id="globalNotificationCard" style="background:#fff;width:90%;max-width:440px;border-radius:14px;padding:1.5rem;box-shadow:0 20px 45px rgba(0,0,0,0.25);border-top:4px solid #3b82f6;">' +
          '<div style="display:flex;align-items:flex-start;gap:0.9rem;">' +
            '<div id="globalNotificationIconBox" style="width:44px;height:44px;border-radius:50%;background:#eff6ff;border:1px solid #bfdbfe;color:#3b82f6;display:flex;align-items:center;justify-content:center;font-size:1.4rem;flex-shrink:0;"><i id="globalNotificationIcon" class="bi bi-info-circle-fill"></i></div>' +
            '<div style="flex:1;"><h3 id="globalNotificationTitle" style="font-size:1.1rem;font-weight:700;color:#0f172a;margin:0 0 0.35rem 0;">Pemberitahuan</h3><p id="globalNotificationMessage" style="font-size:0.885rem;color:#475569;line-height:1.5;margin:0;white-space:pre-line;"></p></div>' +
            '<button type="button" onclick="closeGlobalNotificationDialog()" style="background:none;border:none;font-size:1.35rem;color:#94a3b8;cursor:pointer;padding:0 4px;line-height:1;border-radius:6px;" title="Tutup">&times;</button>' +
          '</div>' +
          '<div style="display:flex;justify-content:flex-end;margin-top:1.25rem;"><button type="button" class="btn btn-primary btn-sm" onclick="closeGlobalNotificationDialog()" style="min-width:90px;">OK, Mengerti</button></div>' +
        '</div>' +
      '</div>' +
      '<div id="modalAppVersionHistory" class="custom-modal" style="display:none;position:fixed;inset:0;background:rgba(15,23,42,0.6);z-index:999999;align-items:center;justify-content:center;" onclick="if(event.target===this) closeAppVersionModal()">' +
        '<div class="version-modal-card">' +
          '<div class="version-modal-header">' +
            '<div style="display:flex;align-items:center;gap:0.65rem;">' +
              '<div class="version-modal-icon"><i class="bi bi-stars"></i></div>' +
              '<div><h3 style="margin:0;font-size:1.05rem;font-weight:800;color:#0f172a;">Riwayat Pembaruan Web</h3><div style="font-size:0.78rem;color:#64748b;">' + global.escapeHtml(APP_VERSION.appName || 'Sistem Administrasi Ujian (SAS)') + '</div></div>' +
            '</div>' +
            '<button type="button" onclick="closeAppVersionModal()" style="background:none;border:none;font-size:1.35rem;color:#94a3b8;cursor:pointer;padding:0 4px;line-height:1;">&times;</button>' +
          '</div>' +
          '<div id="versionHistoryList" class="version-history-list"></div>' +
          '<div style="display:flex;justify-content:flex-end;margin-top:1rem;">' +
            '<button type="button" class="btn btn-primary btn-sm" onclick="closeAppVersionModal()">Tutup</button>' +
          '</div>' +
        '</div>' +
      '</div>';
  }

  function renderAdminShell() {
    var currentPage = global.CURRENT_PAGE;
    var settings = getEffectiveSettings();
    var logoUrl = settings.logo_base64 || settings.school_logo || DEFAULT_SETTINGS.school_logo;
    var namaSekolah = settings.nama_sekolah || DEFAULT_SETTINGS.nama_sekolah;

    var headerMount = document.getElementById('appHeaderMount');
    if (headerMount) {
      headerMount.innerHTML =
        '<header class="navbar admin-navbar">' +
          '<div class="admin-navbar-left">' +
            '<div class="admin-brand-box">' +
              '<a href="' + buildPageHref('dashboard') + '" onclick="navigateTo(\'dashboard\'); return false;" class="brand-link">' +
                '<img referrerpolicy="no-referrer" src="' + global.escapeHtml(logoUrl) + '" alt="Logo Sekolah" class="navbar-logo" id="headerLogoImg">' +
                '<div class="brand-text">' +
                  '<span class="brand-title">' + global.escapeHtml(namaSekolah) + '</span>' +
                  '<span class="brand-subtitle">Admin Panel Administrasi</span>' +
                '</div>' +
              '</a>' +
            '</div>' +
            '<div class="admin-header-actions">' +
              '<button type="button" class="btn-sidebar-toggle" id="btnToggleSidebar" onclick="toggleAdminSidebar(event)" aria-label="Toggle Sidebar" title="Sembunyikan / Tampilkan Menu">' +
                '<svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round"><line x1="3" y1="6" x2="21" y2="6"></line><line x1="3" y1="12" x2="21" y2="12"></line><line x1="3" y1="18" x2="21" y2="18"></line></svg>' +
              '</button>' +
            '</div>' +
          '</div>' +
          '<div class="admin-navbar-right">' +
            '<div class="header-profile-dropdown-wrap" id="headerProfileWrap">' +
              '<button type="button" class="user-profile-chip admin-welcome-text" id="btnHeaderProfileMenu" onclick="toggleHeaderProfileDropdown(event)" title="Menu Profil & Keamanan">' +
                '<div class="user-avatar-icon" id="headerUserAvatarBox" style="overflow:hidden;width:32px;height:32px;border-radius:50%;display:flex;align-items:center;justify-content:center;background:#e0e7ff;flex-shrink:0;">' +
                  '<i class="bi bi-person-fill" id="headerAvatarIcon" style="color:#4f46e5;font-size:1.15rem;"></i>' +
                  '<img id="headerAvatarImg" src="" alt="Avatar" style="display:none;width:100%;height:100%;object-fit:cover;border-radius:50%;">' +
                '</div>' +
                '<div class="user-info-text"><span class="user-name" id="headerUserName">Administrator</span><span class="badge-role-admin" id="headerUserRoleBadge">👑 Admin</span></div>' +
                '<i class="bi bi-chevron-down header-profile-caret"></i>' +
              '</button>' +
              '<div class="header-profile-dropdown" id="headerProfileDropdown">' +
                '<div class="header-profile-dd-head">' +
                  '<div class="dd-name" id="ddProfileName">Administrator</div>' +
                  '<div class="dd-role" id="ddProfileRole">Admin Panel</div>' +
                '</div>' +
                '<a href="' + buildPageHref('profil') + '" onclick="navigateTo(\'profil\'); return false;" class="header-profile-dd-item"><i class="bi bi-person-badge"></i><span>Profil Akun</span></a>' +
                '<a href="' + buildPageHref('profil', { tab: 'password' }) + '" onclick="navigateTo(\'profil\', { tab: \'password\' }); return false;" class="header-profile-dd-item"><i class="bi bi-shield-lock"></i><span>Keamanan Password</span></a>' +
                '<button type="button" class="header-profile-dd-item" onclick="hapusCacheWeb(event)"><i class="bi bi-arrow-clockwise"></i><span>Hapus Cache &amp; Segarkan</span></button>' +
                '<div class="header-profile-dd-divider"></div>' +
                '<button type="button" class="header-profile-dd-item is-danger" onclick="logoutAdmin()"><i class="bi bi-box-arrow-right"></i><span>Keluar Akun</span></button>' +
              '</div>' +
            '</div>' +
            '<button type="button" class="btn btn-secondary btn-sm" id="btnHapusCacheWeb" onclick="hapusCacheWeb(event)" title="Hapus Cache & Muat Ulang Data" aria-label="Hapus Cache" style="padding:0.45rem 0.65rem;border-radius:var(--radius-sm);display:inline-flex;align-items:center;justify-content:center;cursor:pointer;"><i class="bi bi-trash3"></i></button>' +
            '<a href="' + buildPageHref('index') + '" onclick="navigateTo(\'index\'); return false;" class="btn btn-secondary btn-sm btn-header-web-publik" title="Buka Halaman Publik"><i class="bi bi-globe2"></i> <span>Web Publik</span></a>' +
            '<button type="button" class="btn btn-danger-soft btn-sm btn-header-logout" onclick="logoutAdmin()" title="Keluar dari sesi admin"><i class="bi bi-box-arrow-right"></i> <span>Keluar</span></button>' +
          '</div>' +
        '</header>';
    }

    var sidebarMount = document.getElementById('appSidebarMount');
    if (sidebarMount) {
      var groups = CFG.ADMIN_MENU_GROUPS || [];
      var groupsHtml = groups.map(function (grp) {
        var isActiveGrp = grp.items.some(function (it) { return it.page === currentPage || (it.page === 'rekap-harian' && currentPage === 'rekap-harian-tingkat') || (it.page === 'template-pakta-integritas' && currentPage === 'admin-template-pakta'); });
        var itemsHtml = grp.items.map(function (it) {
          var activeCls = (it.page === currentPage || (it.page === 'rekap-harian' && currentPage === 'rekap-harian-tingkat') || (it.page === 'template-pakta-integritas' && currentPage === 'admin-template-pakta')) ? ' active' : '';
          var adminCls = it.adminOnly ? ' admin-only-item' : '';
          return '<a href="' + buildPageHref(it.page) + '" onclick="navigateTo(\'' + it.page + '\'); return false;" class="sidebar-sub-item' + adminCls + activeCls + '"><span class="sidebar-sub-bullet"></span><span class="sidebar-sub-text">' + it.label + '</span></a>';
        }).join('');
        var wrapStart = (grp.id === 'groupPengaturan') ? '<div id="sidebarAdminSettingsGroup">' : '';
        var wrapEnd = (grp.id === 'groupPengaturan') ? '</div>' : '';
        return wrapStart +
          '<div class="sidebar-nav-group ' + (isActiveGrp ? 'is-open' : '') + '" id="' + grp.id + '">' +
            '<button type="button" class="sidebar-group-header ' + (isActiveGrp ? 'has-active' : '') + '" onclick="toggleSidebarGroup(this, event)">' +
              '<span class="group-header-left"><i class="group-icon bi ' + grp.icon + '"></i><span class="group-title">' + grp.title + '</span></span>' +
              '<i class="group-arrow bi bi-caret-down-fill"></i>' +
            '</button>' +
            '<div class="sidebar-group-sub"><div class="sidebar-tree-line"></div>' + itemsHtml + '</div>' +
          '</div>' + wrapEnd;
      }).join('');

      var role = 'admin';
      try { role = (localStorage.getItem('sas_admin_role') || 'admin').toLowerCase(); } catch (eR) {}
      var mobileNavMap = CFG.MOBILE_NAV_BY_ROLE || {};
      var mobileItems = mobileNavMap[role] || mobileNavMap.admin || [];
      var mobileNavHtml = mobileItems.map(function (it) {
        if (it.action === 'menu') {
          return '<button type="button" class="admin-bottom-nav-item" onclick="toggleAdminSidebar(event)"><i class="bi ' + it.icon + '"></i><span>' + it.label + '</span></button>';
        }
        var activeCls = (it.page === currentPage) ? ' active' : '';
        return '<a href="' + buildPageHref(it.page) + '" onclick="navigateTo(\'' + it.page + '\'); return false;" class="admin-bottom-nav-item' + activeCls + '"><i class="bi ' + it.icon + '"></i><span>' + it.label + '</span></a>';
      }).join('');

      sidebarMount.innerHTML =
        '<aside class="admin-sidebar" id="adminSidebar">' +
          '<div class="sidebar-mobile-header">' +
            '<div class="sidebar-mobile-title"><i class="bi bi-grid-fill" style="color:var(--primary);"></i><span>Menu Navigasi</span></div>' +
            '<button type="button" class="btn-close-sidebar" onclick="closeAdminSidebar(event)" aria-label="Tutup Menu"><i class="bi bi-x-lg"></i></button>' +
          '</div>' +
          '<a href="' + buildPageHref('dashboard') + '" onclick="navigateTo(\'dashboard\'); return false;" class="admin-menu-item ' + (currentPage === 'dashboard' ? 'active' : '') + '" style="margin-bottom:0.5rem;"><i class="bi bi-speedometer2"></i> <span>Dashboard</span></a>' +
          groupsHtml +
          '<div class="sidebar-version-footer">' +
            '<button type="button" class="sidebar-version-btn" onclick="openAppVersionModal(event)" title="Lihat informasi versi web">' +
              '<span class="sidebar-version-left"><i class="bi bi-info-circle"></i><span>Versi Web</span></span>' +
              '<span class="sidebar-version-tag">' + (APP_VERSION.version || 'v2.1.0') + '</span>' +
            '</button>' +
          '</div>' +
        '</aside>' +
        '<div id="adminSidebarBackdrop" class="admin-sidebar-backdrop" onclick="closeAdminSidebar(event)"></div>' +
        '<nav class="admin-bottom-nav" id="adminBottomNav">' + mobileNavHtml + '</nav>';
    }
  }

  function renderPublicBottomNav() {
    var currentPage = global.CURRENT_PAGE;
    if (AUTH_PAGES.indexOf(currentPage) !== -1 || currentPage === 'preview') return;
    if (document.getElementById('adminBottomNav') || document.querySelector('.public-bottom-nav')) return;

    var mobileItems = (CFG.MOBILE_NAV_BY_ROLE && CFG.MOBILE_NAV_BY_ROLE.public) || [];
    if (!mobileItems.length) return;

    var nav = document.createElement('nav');
    nav.className = 'public-bottom-nav';
    nav.id = 'publicBottomNav';
    nav.innerHTML = mobileItems.map(function (it) {
      var activeCls = (it.page === currentPage) ? ' active' : '';
      return '<a href="' + buildPageHref(it.page) + '" onclick="navigateTo(\'' + it.page + '\'); return false;" class="public-bottom-nav-item' + activeCls + '"><i class="bi ' + it.icon + '"></i><span>' + it.label + '</span></a>';
    }).join('');
    document.body.appendChild(nav);
  }

  global.toggleHeaderProfileDropdown = function (event) {
    if (event) { try { event.preventDefault(); event.stopPropagation(); } catch (e) {} }
    var dd = document.getElementById('headerProfileDropdown');
    if (!dd) return;
    dd.classList.toggle('show');
  };

  document.addEventListener('click', function (e) {
    var wrap = document.getElementById('headerProfileWrap');
    var dd = document.getElementById('headerProfileDropdown');
    if (dd && wrap && !wrap.contains(e.target)) {
      dd.classList.remove('show');
    }
  });

  function renderAppFooter() {
    if (global.CURRENT_PAGE === 'preview') return;
    if (document.getElementById('appFooter')) return;
    var settings = getEffectiveSettings();
    var schoolName = settings.nama_sekolah || DEFAULT_SETTINGS.nama_sekolah || 'SMK NEGERI FYJ CHANNEL';
    var ver = APP_VERSION.version || 'v2.1.4';
    var footer = document.createElement('footer');
    footer.id = 'appFooter';
    footer.className = 'app-footer no-print';
    footer.innerHTML =
      '<div class="app-footer-inner">' +
        '<div class="app-footer-copy">&copy; ' + new Date().getFullYear() + ' <strong class="js-school-name">' + global.escapeHtml(schoolName) + '</strong> &bull; Sistem Administrasi Ujian (SAS)</div>' +
        '<button type="button" class="footer-version-pill" onclick="openAppVersionModal(event)" title="Lihat riwayat pembaruan web">' +
          '<i class="bi bi-patch-check-fill"></i>' +
          '<span>Versi ' + global.escapeHtml(ver) + '</span>' +
          '<i class="bi bi-chevron-up" style="font-size:0.7rem;"></i>' +
        '</button>' +
      '</div>';

    var adminMain = document.querySelector('main.admin-main');
    if (adminMain) {
      adminMain.appendChild(footer);
    } else {
      document.body.appendChild(footer);
    }
  }

  global.openAppVersionModal = function (event) {
    if (event) { try { event.preventDefault(); event.stopPropagation(); } catch (e) {} }
    var modal = document.getElementById('modalAppVersionHistory');
    var listEl = document.getElementById('versionHistoryList');
    if (!modal || !listEl) return;

    var history = (VERSION_HISTORY && VERSION_HISTORY.length >= 3) ? VERSION_HISTORY : [
      {
        version: APP_VERSION.version || 'v2.1.4',
        date: APP_VERSION.releaseDate || '23 Desember 2026',
        changes: ['Footer riwayat versi, dropdown profil header, dan pembaruan tampilan mobile.']
      }
    ];

    listEl.innerHTML = history.map(function (item, idx) {
      var badgeCls = idx === 0 ? 'is-latest' : '';
      var latestTag = idx === 0 ? '<span class="version-badge-latest">Terbaru</span>' : '';
      var itemsHtml = (item.changes || []).map(function (c) {
        return '<li>' + global.escapeHtml(c) + '</li>';
      }).join('');
      return '<div class="version-history-item ' + badgeCls + '">' +
        '<div class="version-history-head">' +
          '<div style="display:flex;align-items:center;gap:0.45rem;">' +
            '<span class="version-num-tag">' + global.escapeHtml(item.version) + '</span>' + latestTag +
          '</div>' +
          '<span class="version-date-text">' + global.escapeHtml(item.date || '') + '</span>' +
        '</div>' +
        '<ul class="version-change-list">' + itemsHtml + '</ul>' +
      '</div>';
    }).join('');

    modal.style.display = 'flex';
  };

  global.closeAppVersionModal = function () {
    var modal = document.getElementById('modalAppVersionHistory');
    if (modal) modal.style.display = 'none';
  };

  // ============================================================================
  // UI INTERACTION HELPERS
  // ============================================================================
  global.toggleSidebarGroup = function (button, event) {
    if (event) { try { event.preventDefault(); event.stopPropagation(); } catch (e) {} }
    var btn = button || this;
    if (!btn || !btn.closest) return false;
    var group = btn.closest('.sidebar-nav-group');
    if (group) group.classList.toggle('is-open');
    return false;
  };

  global.toggleAdminSidebar = function (e) {
    if (e) { try { e.preventDefault(); e.stopPropagation(); } catch (err) {} }
    var body = document.body;
    var sb = document.getElementById('adminSidebar');
    var bd = document.getElementById('adminSidebarBackdrop');
    if (window.innerWidth <= 900) {
      body.classList.remove('sidebar-collapsed');
      var isOpen = body.classList.toggle('mobile-sidebar-open');
      if (sb) sb.classList.toggle('show', isOpen);
      if (bd) bd.classList.toggle('show', isOpen);
    } else {
      body.classList.remove('mobile-sidebar-open');
      if (sb) sb.classList.remove('show');
      if (bd) bd.classList.remove('show');
      var isCollapsed = body.classList.toggle('sidebar-collapsed');
      try { localStorage.setItem('admin_sidebar_collapsed', isCollapsed ? 'true' : 'false'); } catch (err) {}
    }
    return false;
  };

  global.closeAdminSidebar = function (e) {
    if (e) { try { e.preventDefault(); e.stopPropagation(); } catch (err) {} }
    document.body.classList.remove('mobile-sidebar-open');
    var sb = document.getElementById('adminSidebar');
    if (sb) sb.classList.remove('show');
    var bd = document.getElementById('adminSidebarBackdrop');
    if (bd) bd.classList.remove('show');
    return false;
  };

  global.switchMobileTab = function (tab) {
    document.querySelectorAll('.mobile-tab-btn').forEach(function (b) {
      b.classList.remove('active');
      if (b.getAttribute('data-tab') === tab) b.classList.add('active');
    });
    var formEl = document.getElementById('panelForm');
    var prevEl = document.getElementById('panelPreview');
    if (tab === 'form') {
      if (formEl) formEl.style.display = 'block';
      if (prevEl) prevEl.style.display = 'none';
      window.scrollTo({ top: 0, behavior: 'smooth' });
    } else {
      if (formEl) formEl.style.display = 'none';
      if (prevEl) prevEl.style.display = 'block';
      if (typeof global.updateLivePreview === 'function') global.updateLivePreview();
      if (typeof global.updatePiLivePreview === 'function') global.updatePiLivePreview();
      if (typeof global.updateLiveSimulation === 'function') global.updateLiveSimulation();
      if (typeof global.autoFitVisibleA4Previews === 'function') {
        setTimeout(global.autoFitVisibleA4Previews, 40);
      }
      window.scrollTo({ top: 0, behavior: 'smooth' });
    }
  };

  window.addEventListener('resize', function () {
    if (window.innerWidth >= 1024) {
      var pf = document.getElementById('panelForm');
      var pp = document.getElementById('panelPreview');
      if (pf) pf.style.display = '';
      if (pp) pp.style.display = '';
    }
  });

  global.closePublicMobileDrawer = function () {
    var drawer = document.getElementById('publicMobileDrawer');
    var backdrop = document.getElementById('publicMobileBackdrop');
    if (drawer) drawer.classList.remove('show');
    if (backdrop) backdrop.classList.remove('show');
  };

  global.togglePublicMobileDrawer = function (event) {
    if (event) { try { event.preventDefault(); event.stopPropagation(); } catch (e) {} }
    var drawer = document.getElementById('publicMobileDrawer');
    var backdrop = document.getElementById('publicMobileBackdrop');
    if (!drawer) return false;
    var isOpen = drawer.classList.toggle('show');
    if (backdrop) backdrop.classList.toggle('show', isOpen);
    return false;
  };

  global.hapusCacheWeb = function (event) {
    if (event) { try { event.preventDefault(); event.stopPropagation(); } catch (e) {} }
    try {
      sessionStorage.removeItem('sas_cache_bundle');
      sessionStorage.removeItem('sas_cache_time');
      localStorage.removeItem('sas_cached_settings');
      if (global.AppStore && typeof global.AppStore.clearClientCache === 'function') {
        global.AppStore.clearClientCache();
      }
    } catch (e) {}
    if (typeof global.showGlobalToast === 'function') {
      global.showGlobalToast('Membersihkan cache server & memuat ulang...', 'info');
    }
    sasApiCall('apiClearCache', [])
      .then(function () { safeReload(); })
      .catch(function () { safeReload(); });
  };

  global.logoutAdmin = function () {
    try {
      localStorage.removeItem('sas_admin_auth');
      localStorage.removeItem('sas_admin_user');
      localStorage.removeItem('sas_admin_role');
    } catch (e) {}
    navigateTo('login');
  };

  // ============================================================================
  // MODALS & TOASTS
  // ============================================================================
  var _confirmResetCallback = null;
  global.showConfirmResetModal = function (callbackOrTitle, title, message) {
    var modal = document.getElementById('modalConfirmResetGlobal');
    if (!modal) return;
    if (typeof callbackOrTitle === 'function') {
      _confirmResetCallback = callbackOrTitle;
      if (title) document.getElementById('confirmResetTitle').textContent = title;
      if (message) document.getElementById('confirmResetMessage').textContent = message;
    }
    modal.style.display = 'flex';
  };
  global.closeConfirmResetModal = function () {
    var modal = document.getElementById('modalConfirmResetGlobal');
    if (modal) modal.style.display = 'none';
    _confirmResetCallback = null;
  };
  global.proceedConfirmReset = function () {
    var cb = _confirmResetCallback;
    global.closeConfirmResetModal();
    if (typeof cb === 'function') cb();
  };

  var _globalConfirmCallback = null;
  global.showGlobalConfirmDialog = function (title, message, onProceed, proceedText, isDanger) {
    var modal = document.getElementById('modalGlobalConfirmDialog');
    if (!modal) {
      if (confirm(title + '\n\n' + message) && typeof onProceed === 'function') onProceed();
      return;
    }
    _globalConfirmCallback = onProceed;
    document.getElementById('globalConfirmTitle').textContent = title || 'Konfirmasi';
    document.getElementById('globalConfirmMessage').textContent = message || '';
    var btn = document.getElementById('btnGlobalConfirmProceed');
    var card = document.getElementById('globalConfirmCard');
    var iconBox = document.getElementById('globalConfirmIconBox');
    var dangerMode = (isDanger !== false);
    btn.className = dangerMode ? 'btn btn-danger' : 'btn btn-primary';
    btn.innerHTML = '<i class="bi bi-check-circle-fill"></i> ' + (proceedText || 'Lanjut');
    if (card) card.style.borderTopColor = dangerMode ? 'var(--danger)' : 'var(--primary)';
    if (iconBox) {
      iconBox.style.background = dangerMode ? '#fee2e2' : '#e0e7ff';
      iconBox.style.color = dangerMode ? '#dc2626' : '#4f46e5';
    }
    btn.onclick = function () {
      var cb = _globalConfirmCallback;
      global.closeGlobalConfirmDialog();
      if (typeof cb === 'function') cb();
    };
    modal.style.display = 'flex';
  };
  global.closeGlobalConfirmDialog = function () {
    var modal = document.getElementById('modalGlobalConfirmDialog');
    if (modal) modal.style.display = 'none';
    _globalConfirmCallback = null;
  };

  var _globalNotifOnClose = null;
  global.showGlobalNotificationDialog = function (title, message, iconType, optOnClose) {
    var modal = document.getElementById('modalGlobalNotificationDialog');
    if (!modal) {
      if (typeof optOnClose === 'function') optOnClose();
      return;
    }
    _globalNotifOnClose = optOnClose || null;
    document.getElementById('globalNotificationTitle').textContent = title || 'Pemberitahuan';
    document.getElementById('globalNotificationMessage').textContent = message || '';
    var card = document.getElementById('globalNotificationCard');
    var box = document.getElementById('globalNotificationIconBox');
    var icon = document.getElementById('globalNotificationIcon');
    var color = iconType === 'success' ? '#16a34a' : (iconType === 'danger' ? '#dc2626' : (iconType === 'warning' ? '#d97706' : '#3b82f6'));
    var bg = iconType === 'success' ? '#f0fdf4' : (iconType === 'danger' ? '#fef2f2' : (iconType === 'warning' ? '#fffbeb' : '#eff6ff'));
    var ic = iconType === 'success' ? 'bi-check-circle-fill' : (iconType === 'danger' ? 'bi-x-circle-fill' : (iconType === 'warning' ? 'bi-exclamation-triangle-fill' : 'bi-info-circle-fill'));
    if (card) card.style.borderTopColor = color;
    if (box) { box.style.color = color; box.style.background = bg; box.style.borderColor = color; }
    if (icon) icon.className = 'bi ' + ic;
    modal.style.display = 'flex';
  };
  global.closeGlobalNotificationDialog = function () {
    var modal = document.getElementById('modalGlobalNotificationDialog');
    if (modal) modal.style.display = 'none';
    var cb = _globalNotifOnClose;
    _globalNotifOnClose = null;
    if (typeof cb === 'function') cb();
  };

  global.showGlobalToast = function (message, type) {
    var toast = document.createElement('div');
    var bgColor = type === 'success' ? '#15803d' : (type === 'danger' ? '#b91c1c' : '#4f46e5');
    toast.style.cssText = 'position:fixed;bottom:24px;right:24px;background:' + bgColor + ';color:#fff;padding:10px 18px;border-radius:8px;font-size:0.875rem;font-weight:600;box-shadow:0 4px 12px rgba(0,0,0,0.15);z-index:99999;display:flex;align-items:center;gap:8px;';
    var iconClass = type === 'success' ? 'bi-check2-circle' : 'bi-info-circle';
    toast.innerHTML = '<i class="bi ' + iconClass + '"></i> ' + global.escapeHtml(message);
    document.body.appendChild(toast);
    setTimeout(function () {
      toast.style.opacity = '0';
      toast.style.transition = 'opacity 0.3s ease';
      setTimeout(function () { if (toast.parentNode) toast.parentNode.removeChild(toast); }, 300);
    }, 2200);
  };

  global.downloadExcelXLS = function (filename, headers, rows) {
    var xml = '<html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel" xmlns="http://www.w3.org/TR/REC-html40"><head><meta charset="utf-8"></head><body><table border="1">';
    xml += '<tr>' + headers.map(function (h) { return '<th style="background:#f1f5f9;font-weight:bold;">' + global.escapeHtml(h) + '</th>'; }).join('') + '</tr>';
    rows.forEach(function (r) {
      xml += '<tr>' + r.map(function (c) { return '<td style="mso-number-format:\\@;">' + global.escapeHtml(c) + '</td>'; }).join('') + '</tr>';
    });
    xml += '</table></body></html>';
    var blob = new Blob([xml], { type: 'application/vnd.ms-excel' });
    var a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = filename.endsWith('.xls') ? filename : (filename + '.xls');
    document.body.appendChild(a);
    a.click();
    a.remove();
  };

  global.togglePasswordVisibility = function (inputId, btnEl) {
    var input = document.getElementById(inputId);
    if (!input) return;
    var isPwd = input.type === 'password';
    input.type = isPwd ? 'text' : 'password';
    if (btnEl) {
      var ic = btnEl.querySelector('i');
      if (ic) ic.className = isPwd ? 'bi bi-eye-slash' : 'bi bi-eye';
    }
  };

  global.toggleUniversalMasterStatus = function (tableType, id, currentStatus, btnEl, optCallback) {
    var nextStatus = (String(currentStatus) === '1' || currentStatus === true || String(currentStatus).toLowerCase() === 'aktif') ? 0 : 1;
    sasApiCall('apiToggleMasterStatus', [tableType, id, nextStatus])
      .then(function (res) {
        if (res && res.success) {
          global.showGlobalToast('Status berhasil diperbarui', 'success');
          if (typeof optCallback === 'function') optCallback(res);
          else safeReload();
        } else {
          global.showGlobalNotificationDialog('Gagal', (res && res.message) || 'Gagal mengubah status', 'danger');
        }
      })
      .catch(function (err) {
        global.showGlobalNotificationDialog('Error', (err && err.message) || err, 'danger');
      });
  };

  global.toggleAllMasterStatus = function (tableType, targetStatus, reloadCallback) {
    var isActivate = (targetStatus === 1 || targetStatus === '1' || targetStatus === true);
    var statusLabel = isActivate ? 'AKTIF' : 'NONAKTIF';
    var numStatus = isActivate ? 1 : 0;
    global.showGlobalConfirmDialog(
      (isActivate ? 'Aktifkan' : 'Nonaktifkan') + ' Semua Data ' + tableType.toUpperCase(),
      'Apakah Anda yakin ingin mengubah seluruh data ' + tableType + ' menjadi ' + statusLabel + '?',
      function () {
        sasApiCall('apiToggleAllMasterStatus', [tableType, numStatus])
          .then(function (res) {
            if (res && res.success) {
              global.showGlobalNotificationDialog('Berhasil', 'Berhasil mengubah ' + res.count + ' data ' + tableType + ' menjadi ' + statusLabel + '!', 'success', function () {
                if (typeof reloadCallback === 'function') reloadCallback();
              });
            } else {
              global.showGlobalNotificationDialog('Gagal', (res && res.message) || 'Gagal mengubah status massal', 'danger');
            }
          })
          .catch(function (err) {
            global.showGlobalNotificationDialog('Terjadi Kesalahan', (err && err.message) || err, 'danger');
          });
      },
      isActivate ? 'Aktifkan Semua' : 'Nonaktifkan Semua',
      !isActivate
    );
  };

  global.compressPhoto = function (file, callback, customMaxDim, customQuality) {
    var reader = new FileReader();
    reader.onload = function (e) {
      var img = new Image();
      img.onload = function () {
        var maxDim = customMaxDim || 800;
        var w = img.width;
        var h = img.height;
        if (w > maxDim || h > maxDim) {
          if (w > h) { h = Math.round((h * maxDim) / w); w = maxDim; }
          else { w = Math.round((w * maxDim) / h); h = maxDim; }
        }
        var canvas = document.createElement('canvas');
        canvas.width = w;
        canvas.height = h;
        canvas.getContext('2d').drawImage(img, 0, 0, w, h);
        var mimeType = (file && file.type === 'image/png' && customQuality === undefined) ? 'image/png' : 'image/jpeg';
        var quality = (customQuality !== undefined) ? customQuality : 0.82;
        callback(canvas.toDataURL(mimeType, quality));
      };
      img.src = e.target.result;
    };
    reader.readAsDataURL(file);
  };

  global.compressImageFile = function (file, maxDim, callback) {
    global.compressPhoto(file, callback, maxDim || 800, 0.75);
  };

  global.reseedAllMasterTables = function (optCallback) {
    global.showGlobalConfirmDialog(
      'Inisialisasi & Sinkronisasi Master',
      'Apakah Anda ingin menginisialisasi dan menyinkronkan seluruh data master resmi ke spreadsheet?',
      function () {
        global.showGlobalToast('Sedang menulis basis data master ke Google Sheets...', 'info');
        sasApiCall('apiForceReseedAllMasterData', [])
          .then(function (res) {
            if (res && res.success) {
              global.showGlobalNotificationDialog('Berhasil Sinkronisasi Master', res.message || 'Seluruh data master berhasil ditulis!', 'success', function () {
                if (typeof optCallback === 'function') optCallback();
                else safeReload();
              });
            } else {
              global.showGlobalNotificationDialog('Info', (res && res.message) || 'Inisialisasi selesai.', 'info');
            }
          })
          .catch(function (err) {
            global.showGlobalNotificationDialog('Gagal Inisialisasi', (err && err.message) || err, 'danger');
          });
      },
      'Mulai Inisialisasi',
      false
    );
  };

  function onDocumentReady(fn) {
    if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', fn);
    else setTimeout(fn, 1);
  }
  global.onDocumentReady = onDocumentReady;

  // ============================================================================
  // BOOTSTRAP PAGE SHELL, AUTH GUARD, & HEADER PROFILE
  // ============================================================================
  onDocumentReady(function () {
    completeNavigationProgress();

    // Auth Guard untuk halaman Admin
    if (AUTH_PAGES.indexOf(global.CURRENT_PAGE) !== -1) {
      var isAuth = false;
      try { isAuth = (localStorage.getItem('sas_admin_auth') === '1'); } catch (e) {}
      if (!isAuth) {
        navigateTo('login');
        return;
      }
    }

    // Render Modals, Admin Shell, Public Bottom Nav, & App Footer
    renderModals();
    if (document.getElementById('appHeaderMount') || document.getElementById('appSidebarMount')) {
      renderAdminShell();
    } else {
      renderPublicBottomNav();
    }
    renderAppFooter();

    // Auto-focus password field jika datang dari menu dropdown "Keamanan Password"
    if (global.CURRENT_PAGE === 'profil') {
      try {
        var tabParam = new URLSearchParams(window.location.search).get('tab');
        if (tabParam === 'password') {
          setTimeout(function () {
            var pwdEl = document.getElementById('prof_password');
            if (pwdEl) {
              pwdEl.scrollIntoView({ behavior: 'smooth', block: 'center' });
              pwdEl.focus();
            }
          }, 250);
        }
      } catch (eTab) {}
    }

    // Terapkan info user & role di header admin
    try {
      var userJson = localStorage.getItem('sas_admin_user');
      var role = (localStorage.getItem('sas_admin_role') || 'admin').toLowerCase();
      if (userJson) {
        var u = JSON.parse(userJson);
        var displayName = u.nama_lengkap || u.username || 'Administrator';
        var nameEl = document.getElementById('headerUserName');
        if (nameEl) nameEl.textContent = displayName;
        var ddName = document.getElementById('ddProfileName');
        if (ddName) ddName.textContent = displayName;
        var ddRole = document.getElementById('ddProfileRole');
        if (ddRole) ddRole.textContent = role === 'admin' ? 'Administrator Sistem' : 'Operator Ujian';
        var badge = document.getElementById('headerUserRoleBadge');
        if (badge) {
          badge.className = role === 'admin' ? 'badge-role-admin' : 'badge-role-operator';
          badge.textContent = role === 'admin' ? '👑 Admin' : '🛡️ Operator';
        }
        var avatarImg = document.getElementById('headerAvatarImg');
        var avatarIcon = document.getElementById('headerAvatarIcon');
        if (u.foto && avatarImg && avatarIcon) {
          avatarImg.src = u.foto;
          avatarImg.style.display = 'block';
          avatarIcon.style.display = 'none';
        }
      }
      if (role !== 'admin') {
        document.querySelectorAll('.admin-only-item').forEach(function (el) { el.style.display = 'none'; });
      }
    } catch (err) {}

    // Hydrate settings (logo, nama sekolah, kop) dari cache atau backend
    applySettingsToDOM(getEffectiveSettings());
  });

  global.alert = function (msg) {
    if (typeof global.showGlobalNotificationDialog === 'function') {
      global.showGlobalNotificationDialog('Pemberitahuan', String(msg), 'info');
    }
  };
})(window);
