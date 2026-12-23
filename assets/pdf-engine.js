/**
 * Mesin PDF & Manajemen Aset Gambar CORS-Free (SAS Dual-Host)
 * Mendukung jsPDF + autoTable serta html2pdf + JSZip.
 */
(function (global) {
  'use strict';

  var _assetCache = {};

  async function getAssetDataUrl(urlOrId) {
    if (!urlOrId) return '';
    var key = String(urlOrId).trim();
    if (key.indexOf('data:image/') === 0) return key;
    if (_assetCache[key]) return _assetCache[key];

    if (typeof global.sasApiCall === 'function') {
      try {
        var res = await global.sasApiCall('getAssetDataUrl', [key]);
        if (res && res.success && res.dataUri) {
          _assetCache[key] = res.dataUri;
          return res.dataUri;
        }
      } catch (e) {}
    }
    return '';
  }

  async function getKopBase64() {
    if (_assetCache.__kop__) return _assetCache.__kop__;
    if (typeof global.sasApiCall === 'function') {
      try {
        var res = await global.sasApiCall('apiGetKopBase64', []);
        if (res && res.success && res.dataUri) {
          _assetCache.__kop__ = res.dataUri;
          return res.dataUri;
        }
      } catch (e) {}
    }
    return '';
  }

  function renderProportionalKop(doc, imgDataUri, x, y, maxWidth) {
    if (!doc || !imgDataUri) return 0;
    try {
      var props = doc.getImageProperties(imgDataUri);
      var ratio = (props && props.width && props.height) ? (props.height / props.width) : 0.18;
      var h = maxWidth * ratio;
      var fmt = imgDataUri.indexOf('image/png') !== -1 ? 'PNG' : 'JPEG';
      doc.addImage(imgDataUri, fmt, x, y, maxWidth, h);
      return h;
    } catch (e) {
      return 0;
    }
  }

  function renderSignatureBlock(doc, opts) {
    if (!doc || !opts) return;
    var leftX = opts.leftX || 20;
    var rightX = opts.rightX || 130;
    var y = opts.y || 220;

    doc.setFontSize(opts.fontSize || 10);
    doc.text(opts.leftTitle || 'Mengetahui,', leftX, y);
    doc.text(opts.leftRole || 'Kepala Sekolah,', leftX, y + 5);
    if (opts.leftTtdDataUri) {
      try { doc.addImage(opts.leftTtdDataUri, 'PNG', leftX, y + 7, 36, 14); } catch (e) {}
    }
    doc.text(opts.leftName || '-', leftX, y + 26);
    var leftNip = (opts.leftNip && String(opts.leftNip).trim()) ? String(opts.leftNip).trim() : '-';
    doc.text('NIP. ' + leftNip, leftX, y + 31);

    doc.text(opts.rightTitle || '', rightX, y);
    doc.text(opts.rightRole || 'Pengawas / Guru,', rightX, y + 5);
    if (opts.rightTtdDataUri) {
      try { doc.addImage(opts.rightTtdDataUri, 'PNG', rightX, y + 7, 36, 14); } catch (e) {}
    }
    doc.text(opts.rightName || '-', rightX, y + 26);
    var rightNip = (opts.rightNip && String(opts.rightNip).trim()) ? String(opts.rightNip).trim() : '-';
    doc.text('NIP. ' + rightNip, rightX, y + 31);
  }

  function drawFullHyperlink(doc, x, y, w, h, url) {
    if (!doc || !url) return;
    try {
      doc.link(x, y, w, h, { url: String(url) });
    } catch (e) {}
  }

  global.SAS_PDF = {
    getAssetDataUrl: getAssetDataUrl,
    getKopBase64: getKopBase64,
    renderProportionalKop: renderProportionalKop,
    renderSignatureBlock: renderSignatureBlock,
    drawFullHyperlink: drawFullHyperlink
  };
})(window);

(function() {
    var a4ZoomStates = {};
    var a4ResizeObserved = (typeof WeakSet !== 'undefined') ? new WeakSet() : null;

    function ensureScaleSlot(pageEl) {
        if (!pageEl || !pageEl.parentElement) return null;
        if (pageEl.parentElement.classList && pageEl.parentElement.classList.contains('a4-scale-slot')) {
            return pageEl.parentElement;
        }
        var slot = document.createElement('div');
        slot.className = 'a4-scale-slot';
        pageEl.parentElement.insertBefore(slot, pageEl);
        slot.appendChild(pageEl);

        if (typeof ResizeObserver !== 'undefined' && (!a4ResizeObserved || !a4ResizeObserved.has(pageEl))) {
            if (a4ResizeObserved) a4ResizeObserved.add(pageEl);
            var ro = new ResizeObserver(function() {
                var scale = parseFloat(pageEl.dataset.a4Scale || '1');
                if (isNaN(scale) || scale <= 0) scale = 1;
                var ow = pageEl.offsetWidth || 794;
                var oh = pageEl.offsetHeight || 1123;
                slot.style.width = Math.ceil(ow * scale) + 'px';
                slot.style.height = Math.ceil(oh * scale) + 'px';
            });
            ro.observe(pageEl);
        }
        return slot;
    }

    function getWrapperInnerSize(panel) {
        var wrapper = panel.querySelector('.a4-wrapper') || panel.querySelector('.preview-sticky-wrap') || panel;
        var cs = window.getComputedStyle ? window.getComputedStyle(wrapper) : null;
        var padL = cs ? (parseFloat(cs.paddingLeft) || 0) : 0;
        var padR = cs ? (parseFloat(cs.paddingRight) || 0) : 0;
        var padT = cs ? (parseFloat(cs.paddingTop) || 0) : 0;
        var padB = cs ? (parseFloat(cs.paddingBottom) || 0) : 0;
        var w = (wrapper.clientWidth || panel.clientWidth || window.innerWidth) - padL - padR - 8;
        var h = (wrapper.clientHeight || panel.clientHeight || window.innerHeight) - padT - padB - 16;
        return {
            w: Math.max(200, w),
            h: Math.max(200, h),
            wrapper: wrapper
        };
    }

    window.toggleA4Fullscreen = function(panelId, btn) {
        var panel = document.getElementById(panelId || 'panelPreview') || document.querySelector('.panel-preview');
        if (!panel) return;

        var isFs = panel.classList.contains('a4-fullscreen-active');
        if (isFs) {
            window.exitA4Fullscreen(panelId);
        } else {
            window.enterA4Fullscreen(panelId);
        }
    };

    window.enterA4Fullscreen = function(panelId) {
        var pid = panelId || 'panelPreview';
        var panel = document.getElementById(pid) || document.querySelector('.panel-preview');
        if (!panel) return;

        panel.classList.add('a4-fullscreen-active');
        document.body.style.overflow = 'hidden';

        // Pastikan Header Fullscreen tersedia
        var fsHeader = panel.querySelector('.a4-fullscreen-header');
        if (!fsHeader) {
            fsHeader = document.createElement('div');
            fsHeader.className = 'a4-fullscreen-header no-print';
            fsHeader.innerHTML = [
                '<div class="a4-fs-title">',
                '  <i class="bi bi-file-earmark-pdf-fill" style="color: #ef4444; font-size: 1.1rem;"></i>',
                '  <span>Layar Penuh A4</span>',
                '</div>',
                '<div class="a4-fs-actions">',
                '  <button type="button" class="btn-fs-tool" onclick="a4ZoomDelta(\'' + pid + '\', -0.08)" title="Perkecil"><i class="bi bi-zoom-out"></i></button>',
                '  <button type="button" class="btn-fs-tool btn-fs-fit-btn" onclick="a4FitMobileMode(\'' + pid + '\')" title="Pas Lebar Layar"><i class="bi bi-aspect-ratio"></i> Pas Lebar</button>',
                '  <button type="button" class="btn-fs-tool" onclick="a4FitFullPage(\'' + pid + '\')" title="Pas 1 Halaman Penuh di Layar"><i class="bi bi-fullscreen-exit"></i> 1 Hal</button>',
                '  <button type="button" class="btn-fs-tool" onclick="a4ZoomDelta(\'' + pid + '\', 0.08)" title="Perbesar"><i class="bi bi-zoom-in"></i></button>',
                '  <button type="button" class="btn-fs-tool" onclick="window.print()" title="Cetak Dokumen"><i class="bi bi-printer"></i></button>',
                '  <button type="button" class="btn-fs-tool btn-fs-close" onclick="exitA4Fullscreen(\'' + pid + '\')" title="Tutup Layar Penuh"><i class="bi bi-x-lg"></i> Tutup</button>',
                '</div>'
            ].join('');
            panel.insertBefore(fsHeader, panel.firstChild);
        } else {
            fsHeader.style.display = 'flex';
        }

        // Terapkan penyesuaian skala pas layar penuh
        window.a4FitMobileMode(pid);
    };

    window.exitA4Fullscreen = function(panelId) {
        var pid = panelId || 'panelPreview';
        var panel = document.getElementById(pid) || document.querySelector('.panel-preview');
        if (!panel) return;

        panel.classList.remove('a4-fullscreen-active');
        document.body.style.overflow = '';

        var fsHeader = panel.querySelector('.a4-fullscreen-header');
        if (fsHeader) fsHeader.style.display = 'none';

        var isPageFit = panel.classList.contains('a4-fit-mode');
        window.applyA4FitScale(panel, isPageFit);
    };

    window.a4FitMobileMode = function(panelId) {
        var pid = panelId || 'panelPreview';
        var panel = document.getElementById(pid) || document.querySelector('.panel-preview');
        if (!panel) return;

        var pages = panel.querySelectorAll('.a4-page');
        var inner = getWrapperInnerSize(panel);
        var a4RefW = (pages[0] && pages[0].offsetWidth) ? pages[0].offsetWidth : 794;
        var scale = Math.min(1.05, Math.max(0.25, inner.w / a4RefW));
        a4ZoomStates[pid] = scale;
        window.applyScaleToPages(panel, scale);

        if (inner.wrapper) {
            inner.wrapper.style.overflowX = (scale < 1) ? 'hidden' : 'auto';
            inner.wrapper.style.alignItems = 'center';
        }
    };

    window.a4FitFullPage = function(panelId) {
        var pid = panelId || 'panelPreview';
        var panel = document.getElementById(pid) || document.querySelector('.panel-preview');
        if (!panel) return;

        var pages = panel.querySelectorAll('.a4-page');
        var inner = getWrapperInnerSize(panel);
        var a4RefW = (pages[0] && pages[0].offsetWidth) ? pages[0].offsetWidth : 794;
        var a4RefH = (pages[0] && pages[0].offsetHeight) ? pages[0].offsetHeight : 1123;
        var scale = Math.min(1.05, Math.max(0.2, Math.min(inner.w / a4RefW, inner.h / a4RefH)));
        a4ZoomStates[pid] = scale;
        window.applyScaleToPages(panel, scale);

        if (inner.wrapper) {
            inner.wrapper.style.overflowX = 'hidden';
            inner.wrapper.style.alignItems = 'center';
        }
    };

    window.a4ZoomDelta = function(panelId, delta) {
        var pid = panelId || 'panelPreview';
        var panel = document.getElementById(pid) || document.querySelector('.panel-preview');
        if (!panel) return;

        var current = a4ZoomStates[pid] || 1;
        var next = Math.max(0.25, Math.min(2.0, current + delta));
        a4ZoomStates[pid] = next;
        window.applyScaleToPages(panel, next);

        var inner = getWrapperInnerSize(panel);
        if (inner.wrapper) {
            var a4RefW = 794 * next;
            var needScroll = a4RefW > inner.w;
            inner.wrapper.style.overflowX = needScroll ? 'auto' : 'hidden';
            inner.wrapper.style.alignItems = needScroll ? 'flex-start' : 'center';
        }
    };

    window.toggleA4FitWidth = function(panelId, btn) {
        var pid = panelId || 'panelPreview';
        var panel = document.getElementById(pid) || document.querySelector('.panel-preview');
        if (!panel) return;

        var isFitted = panel.classList.contains('a4-fit-mode');
        if (isFitted) {
            panel.classList.remove('a4-fit-mode');
            window.applyA4FitScale(panel, false);
            if (btn) btn.innerHTML = '<i class="bi bi-aspect-ratio"></i> Pas Layar';
        } else {
            panel.classList.add('a4-fit-mode');
            window.applyA4FitScale(panel, true);
            if (btn) btn.innerHTML = '<i class="bi bi-zoom-in"></i> Zoom 100%';
        }
    };

    window.applyA4FitScale = function(panel, isFit) {
        if (!panel) return;
        var pid = panel.id || 'panelPreview';
        var pages = panel.querySelectorAll('.a4-page');
        var inner = getWrapperInnerSize(panel);
        var wrapper = inner.wrapper;
        var fitBtn = panel.querySelector('.btn-a4-fit');

        if (!isFit) {
            window.applyScaleToPages(panel, 1);
            a4ZoomStates[pid] = 1;
            if (wrapper) {
                wrapper.style.overflowX = 'auto';
                wrapper.style.alignItems = (wrapper.clientWidth > 0 && wrapper.clientWidth < 810) ? 'flex-start' : 'center';
            }
            if (fitBtn) fitBtn.innerHTML = '<i class="bi bi-aspect-ratio"></i> Pas Layar';
            return;
        }

        var a4RefW = (pages[0] && pages[0].offsetWidth) ? pages[0].offsetWidth : 794;
        var scale = Math.min(1.0, Math.max(0.25, inner.w / a4RefW));

        a4ZoomStates[pid] = scale;
        window.applyScaleToPages(panel, scale);

        if (wrapper) {
            wrapper.style.overflowX = 'hidden';
            wrapper.style.alignItems = 'center';
        }
        if (fitBtn) fitBtn.innerHTML = '<i class="bi bi-zoom-in"></i> Zoom 100%';
    };

    window.applyScaleToPages = function(panel, scale) {
        if (!panel) return;
        var pages = panel.querySelectorAll('.a4-page');
        pages.forEach(function(p) {
            var slot = ensureScaleSlot(p);
            var origW = p.offsetWidth || 794;
            var origH = p.offsetHeight || 1123;
            p.dataset.a4Scale = String(scale);
            p.style.transformOrigin = 'top left';
            p.style.transform = (Math.abs(scale - 1) < 0.001) ? 'none' : ('scale(' + scale + ')');
            p.style.margin = '0';
            p.style.marginBottom = '0px';
            if (slot) {
                slot.style.width = Math.ceil(origW * scale) + 'px';
                slot.style.height = Math.ceil(origH * scale) + 'px';
                slot.style.margin = '0 auto';
            }
        });
    };

    window.autoFitVisibleA4Previews = function() {
        document.querySelectorAll('.panel-preview:not(.a4-fullscreen-active)').forEach(function(p) {
            if (p.clientWidth <= 0) return;
            if (p.clientWidth < 830) {
                p.classList.add('a4-fit-mode');
                window.applyA4FitScale(p, true);
            } else if (p.classList.contains('a4-fit-mode')) {
                window.applyA4FitScale(p, true);
            } else {
                window.applyA4FitScale(p, false);
            }
        });
    };

    if (document.readyState === 'loading') {
        document.addEventListener('DOMContentLoaded', function() {
            setTimeout(window.autoFitVisibleA4Previews, 150);
        });
    } else {
        setTimeout(window.autoFitVisibleA4Previews, 150);
    }

    // Tutup saat tombol Escape ditekan
    document.addEventListener('keydown', function(e) {
        if (e.key === 'Escape') {
            document.querySelectorAll('.panel-preview.a4-fullscreen-active').forEach(function(p) {
                window.exitA4Fullscreen(p.id);
            });
        }
    });

    // Menyesuaikan otomatis jika layar diputar (orientasi portrait/landscape)
    window.addEventListener('resize', function() {
        document.querySelectorAll('.panel-preview.a4-fullscreen-active').forEach(function(p) {
            window.a4FitMobileMode(p.id);
        });
        window.autoFitVisibleA4Previews();
    });
})();

