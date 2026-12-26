/* ==========================================================================
   YOUTH IGNITE 2026 - EVENT SLIDE RESTYLER STUDIO CONTROLLER
   Manages Upload, Live Hierarchy Editing, Persistence, Fullscreen & Exports
   ========================================================================== */

'use strict';

(function () {
  const STORAGE_KEY = 'yi2026_slide_restyler_v1';

  const DEFAULT_CFG = {
    themeId: 'youth-ignite',
    aspect: '4:3',
    bgDimness: 88,
    mainColor: '#FFFFFF',
    subColor: '#7AD4EA',
    verseColor: '#FF9E57',
    subBrightness: 82,
    textScale: 100,
    fontPreset: 'poster',
    textAlign: 'left',
    showBrandFooter: true,
    showSlideNum: true,
    customBgDataUrl: '',
  };

  let state = {
    sourceName: 'Guest_Speaker_Empowerment1_Unstoppable.pptx',
    slides: [],
    activeIndex: 0,
    cfg: { ...DEFAULT_CFG },
  };

  let customBgImg = null;
  let showOriginalMode = false;
  let isPresenting = false;

  const els = {
    deckStatus: document.getElementById('deck-status'),
    btnExportPdf: document.getElementById('btn-export-pdf'),
    btnExportPptx: document.getElementById('btn-export-pptx'),
    btnExportZip: document.getElementById('btn-export-zip'),
    btnPresent: document.getElementById('btn-present'),
    dropzone: document.getElementById('dropzone'),
    fileDeck: document.getElementById('file-deck-input'),
    importProgress: document.getElementById('import-progress'),
    btnPasteOpen: document.getElementById('btn-paste-open'),
    btnLoadDemo: document.getElementById('btn-load-demo'),
    selTheme: document.getElementById('sel-theme'),
    rngDimness: document.getElementById('rng-dimness'),
    valDimness: document.getElementById('val-dimness'),
    fileBg: document.getElementById('file-bg-input'),
    btnClearBg: document.getElementById('btn-clear-bg'),
    clrMain: document.getElementById('clr-main'),
    clrSub: document.getElementById('clr-sub'),
    rngSubBright: document.getElementById('rng-sub-bright'),
    valSubBright: document.getElementById('val-sub-bright'),
    rngTextScale: document.getElementById('rng-text-scale'),
    valTextScale: document.getElementById('val-text-scale'),
    selFont: document.getElementById('sel-font'),
    slideCountLbl: document.getElementById('slide-count-lbl'),
    slideList: document.getElementById('slide-list'),
    btnDupSlide: document.getElementById('btn-dup-slide'),
    btnAddSlide: document.getElementById('btn-add-slide'),
    btnPrevSlide: document.getElementById('btn-prev-slide'),
    btnNextSlide: document.getElementById('btn-next-slide'),
    slideIndicator: document.getElementById('slide-indicator'),
    btnCompareOrig: document.getElementById('btn-compare-orig'),
    previewFrame: document.getElementById('preview-frame'),
    previewCanvas: document.getElementById('preview-canvas'),
    originalPreview: document.getElementById('original-preview'),
    inpKicker: document.getElementById('inp-kicker'),
    rngSzMain: document.getElementById('rng-sz-main'),
    valSzMain: document.getElementById('val-sz-main'),
    rngSzSub: document.getElementById('rng-sz-sub'),
    valSzSub: document.getElementById('val-sz-sub'),
    rngSzVerse: document.getElementById('rng-sz-verse'),
    valSzVerse: document.getElementById('val-sz-verse'),
    btnSzReset: document.getElementById('btn-sz-reset'),
    btnSzApplyAll: document.getElementById('btn-sz-apply-all'),
    linesList: document.getElementById('lines-list'),
    btnAddMain: document.getElementById('btn-add-main'),
    btnAddSub: document.getElementById('btn-add-sub'),
    btnAddVerse: document.getElementById('btn-add-verse'),
    pasteModal: document.getElementById('paste-modal'),
    pasteTextarea: document.getElementById('paste-textarea'),
    btnPasteClose: document.getElementById('btn-paste-close'),
    btnPasteCancel: document.getElementById('btn-paste-cancel'),
    btnPasteApply: document.getElementById('btn-paste-apply'),
    presentOverlay: document.getElementById('present-overlay'),
    presentCanvas: document.getElementById('present-canvas'),
    btnPresentExit: document.getElementById('btn-present-exit'),
    toast: document.getElementById('toast'),
    busyOverlay: document.getElementById('busy-overlay'),
    busyTitle: document.getElementById('busy-title'),
    busySub: document.getElementById('busy-sub'),
  };

  let toastTimer = null;
  function showToast(msg) {
    if (!els.toast) return;
    els.toast.textContent = msg;
    els.toast.hidden = false;
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => {
      els.toast.hidden = true;
    }, 2200);
  }

  /* ========================================================================
     PERSISTENCE (Auto-saves locally + optional Desktop .EXE disk bridge)
     ======================================================================== */
  let saveTimer = null;

  function persistState() {
    clearTimeout(saveTimer);
    saveTimer = setTimeout(() => {
      try {
        const cleanSlides = state.slides.map((s) => ({
          id: s.id,
          layout: s.layout,
          align: s.align || '',
          sizes: s.sizes ? { main: s.sizes.main ?? 100, sub: s.sizes.sub ?? 100, verse: s.sizes.verse ?? 100 } : undefined,
          kicker: s.kicker || '',
          items: s.items || [],
          notes: s.notes || '',
        }));
        const payload = {
          sourceName: state.sourceName,
          activeIndex: state.activeIndex,
          cfg: state.cfg,
          slides: cleanSlides,
        };
        localStorage.setItem(STORAGE_KEY, JSON.stringify(payload));
        if (location.hostname === '127.0.0.1' || location.hostname === 'localhost') {
          fetch('/api/state', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json; charset=utf-8' },
            body: JSON.stringify(payload),
          }).catch(() => {});
        }
      } catch {}
    }, 250);
  }

  async function loadInitialState() {
    let loaded = null;
    if (location.hostname === '127.0.0.1' || location.hostname === 'localhost') {
      try {
        const r = await fetch('/api/state', { cache: 'no-store' });
        if (r.ok) {
          const j = await r.json();
          if (j && Array.isArray(j.slides) && j.slides.length) loaded = j;
        }
      } catch {}
    }
    if (!loaded) {
      try {
        const raw = localStorage.getItem(STORAGE_KEY);
        if (raw) {
          const parsed = JSON.parse(raw);
          if (parsed && Array.isArray(parsed.slides) && parsed.slides.length) loaded = parsed;
        }
      } catch {}
    }
    if (loaded) {
      state.sourceName = loaded.sourceName || 'Restyled_Deck.pptx';
      state.slides = loaded.slides;
      state.activeIndex = Math.max(0, Math.min(loaded.activeIndex || 0, loaded.slides.length - 1));
      state.cfg = { ...DEFAULT_CFG, ...(loaded.cfg || {}) };
    } else {
      const demo = window.YI_PARSER.createSamplePreacherDeck();
      state.sourceName = demo.sourceName;
      state.slides = demo.slides;
      state.activeIndex = 2; // Start on Point 01 so Main vs Sub contrast is immediately obvious!
    }

    if (state.cfg.customBgDataUrl) {
      loadCustomBgFromDataUrl(state.cfg.customBgDataUrl);
    }
  }

  function loadCustomBgFromDataUrl(url) {
    if (!url) {
      customBgImg = null;
      els.btnClearBg.hidden = true;
      renderAll();
      return;
    }
    const img = new Image();
    img.onload = () => {
      customBgImg = img;
      els.btnClearBg.hidden = false;
      renderAll();
    };
    img.src = url;
  }

  function showBusy(title, sub = '') {
    els.busyTitle.textContent = title;
    els.busySub.textContent = sub;
    els.busyOverlay.hidden = false;
  }

  function hideBusy() {
    els.busyOverlay.hidden = true;
  }

  function currentSlide() {
    if (!state.slides.length) {
      state.slides.push({
        id: 'sl-new',
        layout: 'points',
        kicker: '',
        items: [{ role: 'main', text: 'New Slide Title' }],
      });
      state.activeIndex = 0;
    }
    state.activeIndex = Math.max(0, Math.min(state.activeIndex, state.slides.length - 1));
    return state.slides[state.activeIndex];
  }

  /* ========================================================================
     RENDER STUDIO UI + LIVE 4:3 / 16:9 HIGH-CONTRAST PREVIEW
     ======================================================================== */
  function syncControlsFromCfg() {
    const c = state.cfg;
    els.selTheme.value = c.themeId;
    els.rngDimness.value = c.bgDimness;
    els.valDimness.textContent = c.bgDimness + '%';
    els.clrMain.value = c.mainColor;
    els.clrSub.value = c.subColor;
    els.rngSubBright.value = c.subBrightness;
    els.valSubBright.textContent = c.subBrightness + '%';
    els.rngTextScale.value = c.textScale;
    els.valTextScale.textContent = c.textScale + '%';
    els.selFont.value = c.fontPreset;
    els.btnClearBg.hidden = !c.customBgDataUrl;

    document.querySelectorAll('[data-aspect]').forEach((b) => {
      b.classList.toggle('is-active', b.dataset.aspect === c.aspect);
    });
    document.querySelectorAll('[data-align-global]').forEach((b) => {
      b.classList.toggle('is-active', b.dataset.alignGlobal === (c.textAlign || 'left'));
    });
    els.previewFrame.classList.toggle('is-16x9', c.aspect === '16:9');

    document.querySelectorAll('[data-main-color]').forEach((b) => {
      b.classList.toggle('is-active', b.dataset.mainColor.toUpperCase() === c.mainColor.toUpperCase());
    });
    document.querySelectorAll('[data-sub-color]').forEach((b) => {
      b.classList.toggle('is-active', b.dataset.subColor.toUpperCase() === c.subColor.toUpperCase());
    });
  }

  function renderPreviewOnly() {
    const sl = currentSlide();
    // If Days (or another embedded font) isn't loaded in Canvas yet, load and repaint immediately
    if (
      state.cfg.fontPreset === 'days' &&
      document.fonts &&
      typeof document.fonts.check === 'function' &&
      !document.fonts.check('700 48px "Days"')
    ) {
      window.YI_RESTYLER.ensureFontsLoaded('days').then(() => {
        window.YI_RESTYLER.renderSlideToCanvas(
          els.previewCanvas,
          currentSlide(),
          state.activeIndex,
          state.slides.length,
          state.cfg,
          customBgImg
        );
      });
    }
    window.YI_RESTYLER.renderSlideToCanvas(
      els.previewCanvas,
      sl,
      state.activeIndex,
      state.slides.length,
      state.cfg,
      customBgImg
    );
    if (isPresenting) {
      window.YI_RESTYLER.renderSlideToCanvas(
        els.presentCanvas,
        sl,
        state.activeIndex,
        state.slides.length,
        state.cfg,
        customBgImg
      );
    }

    const hasOrig = Boolean(sl.originalThumb);
    els.btnCompareOrig.hidden = !hasOrig;
    if (!hasOrig) showOriginalMode = false;
    els.previewCanvas.hidden = showOriginalMode;
    els.originalPreview.hidden = !showOriginalMode;
    if (showOriginalMode && hasOrig) {
      els.originalPreview.src = sl.originalThumb;
    }
    els.btnCompareOrig.textContent = showOriginalMode ? '✦ View Restyled' : '👁 View Original';
  }

  function renderSlideList() {
    els.slideCountLbl.textContent = String(state.slides.length);
    els.deckStatus.textContent = `${state.sourceName.slice(0, 28)} · ${state.slides.length} SLIDES · ${state.cfg.aspect}`;
    els.slideIndicator.textContent = `SLIDE ${state.activeIndex + 1} / ${state.slides.length}`;

    els.slideList.innerHTML = '';
    state.slides.forEach((sl, idx) => {
      const mainFirst = (sl.items || []).find((x) => x.role === 'main') || (sl.items || [])[0];
      const title = mainFirst ? mainFirst.text : `Slide ${idx + 1}`;
      const subCnt = (sl.items || []).filter((x) => x.role === 'sub').length;

      const row = document.createElement('div');
      row.className = 'slide-row' + (idx === state.activeIndex ? ' is-active' : '');
      row.innerHTML = `
        <div class="sl-idx">${String(idx + 1).padStart(2, '0')}</div>
        <div class="sl-info">
          <strong></strong>
          <span>${(sl.layout || 'points').toUpperCase()} · ${(sl.items || []).length} line(s)${subCnt ? ' · ' + subCnt + ' sub' : ''}</span>
        </div>
        <div class="sl-ops">
          <button type="button" class="icon-btn" data-act="up" title="Move Up">↑</button>
          <button type="button" class="icon-btn" data-act="down" title="Move Down">↓</button>
          <button type="button" class="icon-btn icon-btn--del" data-act="del" title="Delete Slide">×</button>
        </div>
      `;
      row.querySelector('.sl-info strong').textContent = title;
      row.addEventListener('click', (e) => {
        const actBtn = e.target.closest('[data-act]');
        if (actBtn) {
          e.stopPropagation();
          const act = actBtn.dataset.act;
          if (act === 'up' && idx > 0) {
            const tmp = state.slides[idx - 1];
            state.slides[idx - 1] = state.slides[idx];
            state.slides[idx] = tmp;
            state.activeIndex = idx - 1;
            renderAll();
            persistState();
          } else if (act === 'down' && idx < state.slides.length - 1) {
            const tmp = state.slides[idx + 1];
            state.slides[idx + 1] = state.slides[idx];
            state.slides[idx] = tmp;
            state.activeIndex = idx + 1;
            renderAll();
            persistState();
          } else if (act === 'del' && state.slides.length > 1) {
            state.slides.splice(idx, 1);
            state.activeIndex = Math.min(state.activeIndex, state.slides.length - 1);
            renderAll();
            persistState();
          }
          return;
        }
        state.activeIndex = idx;
        showOriginalMode = false;
        renderAll();
        persistState();
      });
      els.slideList.appendChild(row);
    });
    const activeRow = els.slideList.querySelector('.slide-row.is-active');
    if (activeRow && els.slideList.scrollHeight > els.slideList.clientHeight) {
      const top = activeRow.offsetTop;
      const bot = top + activeRow.offsetHeight;
      if (top < els.slideList.scrollTop) {
        els.slideList.scrollTop = top;
      } else if (bot > els.slideList.scrollTop + els.slideList.clientHeight) {
        els.slideList.scrollTop = bot - els.slideList.clientHeight;
      }
    }
  }

  function ensureSlideSizes(sl) {
    if (!sl.sizes) sl.sizes = { main: 100, sub: 100, verse: 100 };
    if (typeof sl.sizes.main !== 'number') sl.sizes.main = 100;
    if (typeof sl.sizes.sub !== 'number') sl.sizes.sub = 100;
    if (typeof sl.sizes.verse !== 'number') sl.sizes.verse = 100;
    return sl.sizes;
  }

  function syncSlideSizeControls(sl) {
    const sz = ensureSlideSizes(sl);
    if (els.rngSzMain) {
      els.rngSzMain.value = sz.main;
      els.valSzMain.textContent = sz.main + '%';
    }
    if (els.rngSzSub) {
      els.rngSzSub.value = sz.sub;
      els.valSzSub.textContent = sz.sub + '%';
    }
    if (els.rngSzVerse) {
      els.rngSzVerse.value = sz.verse;
      els.valSzVerse.textContent = sz.verse + '%';
    }
  }

  function renderLineEditor() {
    const sl = currentSlide();
    els.inpKicker.value = sl.kicker || '';
    syncSlideSizeControls(sl);

    document.querySelectorAll('[data-layout]').forEach((b) => {
      b.classList.toggle('is-active', b.dataset.layout === (sl.layout || 'points'));
    });
    const activeSlideAlign = sl.align || state.cfg.textAlign || 'left';
    document.querySelectorAll('[data-slide-align]').forEach((b) => {
      b.classList.toggle('is-active', b.dataset.slideAlign === activeSlideAlign);
    });

    els.linesList.innerHTML = '';
    (sl.items || []).forEach((it, idx) => {
      const div = document.createElement('div');
      div.className = `line-item role-${it.role || 'sub'}`;
      div.innerHTML = `
        <div class="role-pills">
          <button type="button" class="r-pill is-main ${it.role === 'main' ? 'is-on' : ''}" data-set-role="main">MAIN</button>
          <button type="button" class="r-pill is-sub ${it.role === 'sub' ? 'is-on' : ''}" data-set-role="sub">SUB</button>
          <button type="button" class="r-pill is-verse ${it.role === 'verse' ? 'is-on' : ''}" data-set-role="verse">VERSE</button>
        </div>
        <input type="text" class="line-input" />
        <div class="sl-ops">
          <button type="button" class="icon-btn" data-l-act="up">↑</button>
          <button type="button" class="icon-btn" data-l-act="down">↓</button>
          <button type="button" class="icon-btn icon-btn--del" data-l-act="del">×</button>
        </div>
      `;

      const inp = div.querySelector('.line-input');
      inp.value = it.text || '';
      inp.addEventListener('input', () => {
        it.text = inp.value;
        renderPreviewOnly();
        renderSlideList();
        persistState();
      });

      div.querySelectorAll('[data-set-role]').forEach((btn) => {
        btn.addEventListener('click', () => {
          it.role = btn.dataset.setRole;
          renderAll();
          persistState();
        });
      });

      div.querySelectorAll('[data-l-act]').forEach((btn) => {
        btn.addEventListener('click', () => {
          const act = btn.dataset.lAct;
          if (act === 'up' && idx > 0) {
            [sl.items[idx - 1], sl.items[idx]] = [sl.items[idx], sl.items[idx - 1]];
          } else if (act === 'down' && idx < sl.items.length - 1) {
            [sl.items[idx + 1], sl.items[idx]] = [sl.items[idx], sl.items[idx + 1]];
          } else if (act === 'del' && sl.items.length > 1) {
            sl.items.splice(idx, 1);
          }
          renderAll();
          persistState();
        });
      });

      els.linesList.appendChild(div);
    });
  }

  function renderAll() {
    syncControlsFromCfg();
    renderSlideList();
    renderLineEditor();
    renderPreviewOnly();
  }

  /* ========================================================================
     FILE UPLOAD HANDLER (.PPTX, .PDF, .DOCX, .TXT)
     ======================================================================== */
  async function handleDeckFile(file) {
    if (!file) return;
    const lower = file.name.toLowerCase();
    els.importProgress.hidden = false;
    els.importProgress.textContent = 'Reading ' + file.name + '...';
    const isDocx = lower.endsWith('.docx');
    showBusy(
      isDocx ? 'Creating Camp Slides from Word (.DOCX)' : 'Restyling Speaker Presentation',
      isDocx
        ? 'Sorting headings, scriptures & points into multiple camp slides offline...'
        : 'Extracting main points, sub-points & scriptures offline...'
    );

    try {
      let result = null;
      if (lower.endsWith('.pptx')) {
        result = await window.YI_PARSER.parsePptxFile(file, (msg) => {
          els.busySub.textContent = msg;
          els.importProgress.textContent = msg;
        });
      } else if (lower.endsWith('.pdf')) {
        result = await window.YI_PARSER.parsePdfFile(file, (msg) => {
          els.busySub.textContent = msg;
          els.importProgress.textContent = msg;
        });
      } else if (isDocx) {
        result = await window.YI_PARSER.parseDocxFile(file, (msg) => {
          els.busySub.textContent = msg;
          els.importProgress.textContent = msg;
        });
      } else if (lower.endsWith('.doc')) {
        throw new Error('Legacy .doc files are not supported. Open in Word or Google Docs and Save As .docx first.');
      } else if (lower.endsWith('.txt')) {
        const txt = await file.text();
        result = window.YI_PARSER.parseTextOutline(txt, file.name);
      } else {
        throw new Error('Please upload a PowerPoint (.pptx), PDF (.pdf), Word (.docx), or Text (.txt) file.');
      }

      state.sourceName = result.sourceName;
      state.slides = result.slides;
      state.activeIndex = 0;
      showOriginalMode = false;
      let progressMsg = `✓ Imported ${result.slides.length} slides from ${file.name} with ultra-dim event theme!`;
      if (isDocx) {
        const st = result.stats || {};
        const parts = [];
        if (st.cover) parts.push(`${st.cover} Cover`);
        if (st.scripture) parts.push(`${st.scripture} Scripture`);
        if (st.points) parts.push(`${st.points} Points`);
        if (st.statement) parts.push(`${st.statement} Big Quote`);
        progressMsg = `✓ Built ${result.slides.length} camp slides from ${file.name}${parts.length ? ' (' + parts.join(' · ') + ')' : ''}!`;
      }
      els.importProgress.textContent = progressMsg;
      renderAll();
      persistState();
    } catch (err) {
      els.importProgress.hidden = false;
      els.importProgress.textContent = 'Error: ' + (err && err.message ? err.message : String(err));
    } finally {
      hideBusy();
      els.fileDeck.value = '';
    }
  }

  /* ========================================================================
     DOWNLOAD HELPER
     ======================================================================== */
  function baseExportName() {
    return (
      String(state.sourceName || 'YouthIgnite2026_Deck')
        .replace(/\.(pptx|pdf|docx|txt)$/i, '')
        .replace(/[^a-zA-Z0-9_-]+/g, '_')
        .slice(0, 48) +
      `_Restyled_${state.cfg.aspect.replace(':', 'x')}`
    );
  }

  function triggerDownload(blob, filename) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 5000);
  }

  /* ========================================================================
     EVENT WIRING
     ======================================================================== */
  els.fileDeck.addEventListener('change', (e) => {
    const f = e.target.files && e.target.files[0];
    if (f) handleDeckFile(f);
  });

  ['dragenter', 'dragover'].forEach((ev) => {
    els.dropzone.addEventListener(ev, (e) => {
      e.preventDefault();
      els.dropzone.classList.add('is-drag');
    });
  });
  ['dragleave', 'drop'].forEach((ev) => {
    els.dropzone.addEventListener(ev, (e) => {
      e.preventDefault();
      els.dropzone.classList.remove('is-drag');
    });
  });
  els.dropzone.addEventListener('drop', (e) => {
    const f = e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0];
    if (f) handleDeckFile(f);
  });

  els.btnLoadDemo.addEventListener('click', () => {
    const demo = window.YI_PARSER.createSamplePreacherDeck();
    state.sourceName = demo.sourceName;
    state.slides = demo.slides;
    state.activeIndex = 2;
    showOriginalMode = false;
    els.importProgress.hidden = false;
    els.importProgress.textContent = 'Loaded sample preacher deck (5 slides).';
    renderAll();
    persistState();
  });

  // Theme & Dimness controls
  els.selTheme.addEventListener('change', () => {
    const th = window.YI_RESTYLER.THEMES[els.selTheme.value];
    state.cfg.themeId = els.selTheme.value;
    if (th) {
      state.cfg.mainColor = th.defaultMain;
      state.cfg.subColor = th.defaultSub;
      state.cfg.verseColor = th.defaultVerse;
    }
    renderAll();
    persistState();
  });

  els.rngDimness.addEventListener('input', () => {
    state.cfg.bgDimness = Number(els.rngDimness.value);
    els.valDimness.textContent = state.cfg.bgDimness + '%';
    renderPreviewOnly();
    persistState();
  });

  document.querySelectorAll('[data-aspect]').forEach((btn) => {
    btn.addEventListener('click', () => {
      state.cfg.aspect = btn.dataset.aspect;
      renderAll();
      persistState();
    });
  });

  els.fileBg.addEventListener('change', (e) => {
    const f = e.target.files && e.target.files[0];
    if (!f) return;
    const fr = new FileReader();
    fr.onload = () => {
      state.cfg.customBgDataUrl = String(fr.result || '');
      loadCustomBgFromDataUrl(state.cfg.customBgDataUrl);
      persistState();
    };
    fr.readAsDataURL(f);
    els.fileBg.value = '';
  });

  els.btnClearBg.addEventListener('click', () => {
    state.cfg.customBgDataUrl = '';
    loadCustomBgFromDataUrl('');
    persistState();
  });

  // Main Point vs Sub-Point Color & Contrast controls
  els.clrMain.addEventListener('input', () => {
    state.cfg.mainColor = els.clrMain.value;
    syncControlsFromCfg();
    renderPreviewOnly();
    persistState();
  });
  document.querySelectorAll('[data-main-color]').forEach((b) => {
    b.addEventListener('click', () => {
      state.cfg.mainColor = b.dataset.mainColor;
      syncControlsFromCfg();
      renderPreviewOnly();
      persistState();
    });
  });

  els.clrSub.addEventListener('input', () => {
    state.cfg.subColor = els.clrSub.value;
    syncControlsFromCfg();
    renderPreviewOnly();
    persistState();
  });
  document.querySelectorAll('[data-sub-color]').forEach((b) => {
    b.addEventListener('click', () => {
      state.cfg.subColor = b.dataset.subColor;
      syncControlsFromCfg();
      renderPreviewOnly();
      persistState();
    });
  });

  els.rngSubBright.addEventListener('input', () => {
    state.cfg.subBrightness = Number(els.rngSubBright.value);
    els.valSubBright.textContent = state.cfg.subBrightness + '%';
    renderPreviewOnly();
    persistState();
  });

  els.rngTextScale.addEventListener('input', () => {
    state.cfg.textScale = Number(els.rngTextScale.value);
    els.valTextScale.textContent = state.cfg.textScale + '%';
    renderPreviewOnly();
    persistState();
  });

  els.selFont.addEventListener('change', async () => {
    state.cfg.fontPreset = els.selFont.value;
    await window.YI_RESTYLER.ensureFontsLoaded(state.cfg.fontPreset);
    renderPreviewOnly();
    persistState();
  });

  document.querySelectorAll('[data-align-global]').forEach((b) => {
    b.addEventListener('click', () => {
      const nextAlign = b.dataset.alignGlobal;
      state.cfg.textAlign = nextAlign;
      state.slides.forEach((sl) => { sl.align = nextAlign; });
      renderAll();
      persistState();
    });
  });

  document.querySelectorAll('[data-slide-align]').forEach((b) => {
    b.addEventListener('click', () => {
      currentSlide().align = b.dataset.slideAlign;
      renderAll();
      persistState();
    });
  });

  // Slide navigation, layouts & line addition
  els.btnPrevSlide.addEventListener('click', () => {
    if (state.activeIndex > 0) {
      state.activeIndex--;
      showOriginalMode = false;
      renderAll();
      persistState();
    }
  });
  els.btnNextSlide.addEventListener('click', () => {
    if (state.activeIndex < state.slides.length - 1) {
      state.activeIndex++;
      showOriginalMode = false;
      renderAll();
      persistState();
    }
  });

  document.querySelectorAll('[data-layout]').forEach((b) => {
    b.addEventListener('click', () => {
      currentSlide().layout = b.dataset.layout;
      renderAll();
      persistState();
    });
  });

  els.btnCompareOrig.addEventListener('click', () => {
    showOriginalMode = !showOriginalMode;
    renderPreviewOnly();
  });

  els.inpKicker.addEventListener('input', () => {
    currentSlide().kicker = els.inpKicker.value;
    renderPreviewOnly();
    persistState();
  });

  // Per-slide Main / Sub / Verse section sizes
  function wireSlideSizeSlider(rngEl, valEl, key) {
    if (!rngEl) return;
    rngEl.addEventListener('input', () => {
      const sz = ensureSlideSizes(currentSlide());
      sz[key] = Number(rngEl.value);
      valEl.textContent = sz[key] + '%';
      renderPreviewOnly();
      persistState();
    });
  }
  wireSlideSizeSlider(els.rngSzMain, els.valSzMain, 'main');
  wireSlideSizeSlider(els.rngSzSub, els.valSzSub, 'sub');
  wireSlideSizeSlider(els.rngSzVerse, els.valSzVerse, 'verse');

  if (els.btnSzReset) {
    els.btnSzReset.addEventListener('click', () => {
      const sl = currentSlide();
      sl.sizes = { main: 100, sub: 100, verse: 100 };
      syncSlideSizeControls(sl);
      renderPreviewOnly();
      persistState();
      showToast('Reset slide section sizes to 100%');
    });
  }

  if (els.btnSzApplyAll) {
    els.btnSzApplyAll.addEventListener('click', () => {
      const curSz = ensureSlideSizes(currentSlide());
      state.slides.forEach((s) => {
        s.sizes = { main: curSz.main, sub: curSz.sub, verse: curSz.verse };
      });
      persistState();
      showToast(`Applied sizes (Main ${curSz.main}% · Sub ${curSz.sub}% · Verse ${curSz.verse}%) to all ${state.slides.length} slides`);
    });
  }

  if (els.btnDupSlide) {
    els.btnDupSlide.addEventListener('click', () => {
      const src = currentSlide();
      const copy = {
        id: 'sl-' + Date.now(),
        layout: src.layout || 'points',
        align: src.align || '',
        sizes: src.sizes ? { ...src.sizes } : { main: 100, sub: 100, verse: 100 },
        kicker: src.kicker || '',
        items: (src.items || []).map((x) => ({ role: x.role, text: x.text })),
        notes: src.notes || '',
      };
      state.slides.splice(state.activeIndex + 1, 0, copy);
      state.activeIndex++;
      renderAll();
      persistState();
      showToast('Duplicated current slide');
    });
  }

  els.btnAddSlide.addEventListener('click', () => {
    state.slides.splice(state.activeIndex + 1, 0, {
      id: 'sl-' + Date.now(),
      layout: 'points',
      align: state.cfg.textAlign || '',
      sizes: { main: 100, sub: 100, verse: 100 },
      kicker: '',
      items: [
        { role: 'main', text: 'NEW MAIN POINT' },
        { role: 'sub', text: 'Supporting sub-point detail goes here.' },
      ],
    });
    state.activeIndex++;
    renderAll();
    persistState();
  });

  function addLineAndFocus(role, defaultText) {
    currentSlide().items.push({ role, text: defaultText });
    renderAll();
    persistState();
    const inputs = els.linesList.querySelectorAll('.line-input');
    const last = inputs[inputs.length - 1];
    if (last) {
      last.focus();
      last.select();
    }
  }

  els.btnAddMain.addEventListener('click', () => addLineAndFocus('main', 'NEW MAIN POINT'));
  els.btnAddSub.addEventListener('click', () => addLineAndFocus('sub', 'New sub-point explanation'));
  els.btnAddVerse.addEventListener('click', () => addLineAndFocus('verse', 'Matthew 28:19–20'));

  // Paste outline modal
  const closePaste = () => { els.pasteModal.hidden = true; };
  els.btnPasteOpen.addEventListener('click', () => { els.pasteModal.hidden = false; els.pasteTextarea.focus(); });
  els.btnPasteClose.addEventListener('click', closePaste);
  els.btnPasteCancel.addEventListener('click', closePaste);
  els.btnPasteApply.addEventListener('click', () => {
    const raw = els.pasteTextarea.value.trim();
    if (!raw) return closePaste();
    const parsed = window.YI_PARSER.parseTextOutline(raw);
    state.sourceName = parsed.sourceName;
    state.slides = parsed.slides;
    state.activeIndex = 0;
    closePaste();
    renderAll();
    persistState();
  });

  // Exporters (.PDF, .PPTX, .ZIP)
  els.btnExportPdf.addEventListener('click', async () => {
    showBusy('Exporting Broadcast PDF', 'Rendering high-contrast slides with exact event fonts...');
    try {
      const blob = await window.YI_RESTYLER.exportRestyledPdf(state.slides, state.cfg, customBgImg, (m) => {
        els.busySub.textContent = m;
      });
      triggerDownload(blob, baseExportName() + '.pdf');
    } catch (err) {
      alert('PDF export error: ' + err.message);
    } finally {
      hideBusy();
    }
  });

  els.btnExportPptx.addEventListener('click', async () => {
    showBusy('Exporting Editable PowerPoint (.PPTX)', 'Packing ultra-dim backdrop and high-contrast slides...');
    try {
      const blob = await window.YI_RESTYLER.exportRestyledPptx(state.slides, state.cfg, customBgImg, (m) => {
        els.busySub.textContent = m;
      });
      triggerDownload(blob, baseExportName() + '.pptx');
    } catch (err) {
      alert('PPTX export error: ' + err.message);
    } finally {
      hideBusy();
    }
  });

  els.btnExportZip.addEventListener('click', async () => {
    showBusy('Exporting Slide Images (.ZIP)', 'Rendering crisp PNGs...');
    try {
      const blob = await window.YI_RESTYLER.exportSlidesPngZip(state.slides, state.cfg, customBgImg, (m) => {
        els.busySub.textContent = m;
      });
      triggerDownload(blob, baseExportName() + '_PNGs.zip');
    } catch (err) {
      alert('PNG ZIP export error: ' + err.message);
    } finally {
      hideBusy();
    }
  });

  // Fullscreen Presenter Mode
  function enterPresent() {
    isPresenting = true;
    els.presentOverlay.hidden = false;
    renderPreviewOnly();
    if (els.presentOverlay.requestFullscreen) {
      els.presentOverlay.requestFullscreen().catch(() => {});
    }
  }
  function exitPresent() {
    isPresenting = false;
    els.presentOverlay.hidden = true;
    if (document.fullscreenElement && document.exitFullscreen) {
      document.exitFullscreen().catch(() => {});
    }
  }

  els.btnPresent.addEventListener('click', enterPresent);
  if (els.btnPresentExit) {
    els.btnPresentExit.addEventListener('click', (e) => {
      e.stopPropagation();
      exitPresent();
    });
  }
  els.presentOverlay.addEventListener('click', (e) => {
    if (e.target === els.btnPresentExit) return;
    const rect = els.presentOverlay.getBoundingClientRect();
    const relX = (e.clientX - rect.left) / Math.max(1, rect.width);
    if (relX < 0.28) {
      if (state.activeIndex > 0) {
        state.activeIndex--;
        renderAll();
      }
    } else {
      if (state.activeIndex < state.slides.length - 1) {
        state.activeIndex++;
        renderAll();
      }
    }
  });
  document.addEventListener('fullscreenchange', () => {
    if (!document.fullscreenElement && isPresenting) {
      isPresenting = false;
      els.presentOverlay.hidden = true;
    }
  });

  document.addEventListener('keydown', (e) => {
    if (e.target && /^(INPUT|TEXTAREA|SELECT)$/.test(e.target.tagName)) return;
    if (e.key === 'ArrowRight' || e.key === 'PageDown' || (isPresenting && e.key === ' ')) {
      if (state.activeIndex < state.slides.length - 1) {
        state.activeIndex++;
        renderAll();
      }
      e.preventDefault();
    } else if (e.key === 'ArrowLeft' || e.key === 'PageUp') {
      if (state.activeIndex > 0) {
        state.activeIndex--;
        renderAll();
      }
      e.preventDefault();
    } else if (e.key === 'Escape' && isPresenting) {
      exitPresent();
    }
  });

  // Automated QA test hook (?qa=1) for headless verification of PPTX/PDF import & contrast!
  window.__YI_RESTYLER_QA__ = {
    getState: () => state,
    setSlide: (idx) => { state.activeIndex = idx; renderAll(); },
    setCfg: async (patch) => {
      state.cfg = { ...state.cfg, ...patch };
      await window.YI_RESTYLER.ensureFontsLoaded(state.cfg.fontPreset);
      renderAll();
    },
    setSlideSizes: (sizes) => {
      currentSlide().sizes = { main: 100, sub: 100, verse: 100, ...sizes };
      renderAll();
    },
    exportPptxBlob: () => window.YI_RESTYLER.exportRestyledPptx(state.slides, state.cfg, customBgImg),
    exportPdfBlob: () => window.YI_RESTYLER.exportRestyledPdf(state.slides, state.cfg, customBgImg),
    importPptxBlob: async (blob, name) => {
      const f = new File([blob], name || 'test.pptx');
      await handleDeckFile(f);
    },
    importPdfBlob: async (blob, name) => {
      const f = new File([blob], name || 'test.pdf');
      await handleDeckFile(f);
    },
    importDocxBlob: async (blob, name) => {
      const f = new File([blob], name || 'test.docx');
      await handleDeckFile(f);
    },
  };

  async function init() {
    await loadInitialState();
    await window.YI_RESTYLER.ensureFontsLoaded(state.cfg.fontPreset);
    await window.YI_RESTYLER.ensureFontsLoaded();
    renderAll();
  }

  init();
})();
