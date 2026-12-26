/* ==========================================================================
   YOUTH IGNITE 2026 - EVENT SLIDE RESTYLER
   Ultra-Dim High-Contrast Canvas Renderer + Native PPTX / PDF / ZIP Exporters
   Strictly high-contrast text: Brighter Main Points vs. Distinct Calmer Sub-Points
   ========================================================================== */

'use strict';

(function (global) {
  const THEMES = {
    'youth-ignite': {
      id: 'youth-ignite',
      name: 'Youth Ignite 2026 · UNSTOPPABLE',
      bgBase: '#04060A',
      glowLeft: '#FF6B1A',
      glowRight: '#08C4E8',
      accentPrimary: '#FF6B1A',
      accentSecondary: '#08C4E8',
      defaultMain: '#FFFFFF',
      defaultSub: '#7AD4EA',
      defaultVerse: '#FF9E57',
      brandTag: 'YOUTH IGNITE 2026  ·  UNSTOPPABLE',
      compass: true,
    },
    'obsidian-pure': {
      id: 'obsidian-pure',
      name: 'Obsidian Ultra-Dim (Zero Distraction)',
      bgBase: '#030407',
      glowLeft: '#FF6B1A',
      glowRight: '#08C4E8',
      accentPrimary: '#FF7D33',
      accentSecondary: '#47D2EE',
      defaultMain: '#FFFFFF',
      defaultSub: '#9EC5DA',
      defaultVerse: '#FFB070',
      brandTag: 'YOUTH IGNITE 2026',
      compass: false,
    },
    'fire-ember': {
      id: 'fire-ember',
      name: 'Ember Night Rally (Dim Warm)',
      bgBase: '#070403',
      glowLeft: '#FF5E14',
      glowRight: '#C4380A',
      accentPrimary: '#FF6B1A',
      accentSecondary: '#FFA65C',
      defaultMain: '#FFFFFF',
      defaultSub: '#F0B688',
      defaultVerse: '#FFD08A',
      brandTag: 'YOUTH IGNITE 2026  ·  NIGHT RALLY',
      compass: true,
    },
    'cyan-focus': {
      id: 'cyan-focus',
      name: 'Cyan Deep Focus (Dim Cool)',
      bgBase: '#03060B',
      glowLeft: '#067FA8',
      glowRight: '#08C4E8',
      accentPrimary: '#08C4E8',
      accentSecondary: '#70E8FF',
      defaultMain: '#FFFFFF',
      defaultSub: '#8AD9ED',
      defaultVerse: '#FF9A52',
      brandTag: 'YOUTH IGNITE 2026  ·  EMPOWERMENT',
      compass: true,
    },
  };

  function clamp(v, lo, hi) {
    return Math.max(lo, Math.min(hi, v));
  }

  function hexToRgb(hex) {
    const clean = String(hex || '#FFFFFF').replace('#', '');
    const full = clean.length === 3 ? clean.split('').map((c) => c + c).join('') : clean.padEnd(6, 'F');
    const n = parseInt(full.slice(0, 6), 16);
    return { r: (n >> 16) & 255, g: (n >> 8) & 255, b: n & 255 };
  }

  function rgbaStr(hex, alpha) {
    const { r, g, b } = hexToRgb(hex);
    return `rgba(${r}, ${g}, ${b}, ${clamp(alpha, 0, 1).toFixed(3)})`;
  }

  function hexClean6(hex, fallback = 'FFFFFF') {
    const c = String(hex || '').replace('#', '').toUpperCase();
    if (/^[0-9A-F]{6}$/.test(c)) return c;
    if (/^[0-9A-F]{3}$/.test(c)) return c.split('').map((ch) => ch + ch).join('');
    return fallback;
  }

  function dimHexColor(hex, factor) {
    const { r, g, b } = hexToRgb(hex);
    const f = clamp(factor, 0.25, 1);
    const toHex = (v) => Math.round(v * f).toString(16).padStart(2, '0').toUpperCase();
    return toHex(r) + toHex(g) + toHex(b);
  }

  function drawRoundedRect(c, x, y, w, h, r) {
    const rr = Math.min(r, w / 2, h / 2);
    c.beginPath();
    c.moveTo(x + rr, y);
    c.arcTo(x + w, y, x + w, y + h, rr);
    c.arcTo(x + w, y + h, x, y + h, rr);
    c.arcTo(x, y + h, x, y, rr);
    c.arcTo(x, y, x + w, y, rr);
    c.closePath();
  }

  function wrapLines(c, text, maxW) {
    const words = String(text || '').trim().split(/\s+/);
    const lines = [];
    let cur = '';
    for (const w of words) {
      const test = cur ? cur + ' ' + w : w;
      if (c.measureText(test).width > maxW && cur) {
        lines.push(cur);
        cur = w;
      } else {
        cur = test;
      }
    }
    if (cur) lines.push(cur);
    return lines;
  }

  function getDimensions(aspect) {
    return aspect === '16:9' ? { W: 1920, H: 1080 } : { W: 1440, H: 1080 };
  }

  /* ========================================================================
     1. ULTRA-DIM EVENT BACKGROUND RENDERER (Only text pops at high contrast!)
     ======================================================================== */
  function renderDimBackground(c, W, H, cfg, customBgImage = null) {
    const theme = THEMES[cfg.themeId] || THEMES['youth-ignite'];
    // dimness: 65..98 (default 88 -> very dim atmospheric background!)
    const dimness = clamp(Number(cfg.bgDimness ?? 88), 50, 98);
    // Glow intensity scales inversely with dimness so background stays super quiet
    const glowFactor = clamp((100 - dimness) / 28, 0.08, 1.0);

    c.save();
    c.fillStyle = theme.bgBase;
    c.fillRect(0, 0, W, H);

    if (customBgImage && customBgImage.complete && customBgImage.naturalWidth > 0) {
      // Cover-fit custom uploaded event poster/backdrop, softly blurred + heavily dimmed
      const ir = customBgImage.naturalWidth / customBgImage.naturalHeight;
      const cr = W / H;
      let dw = W, dh = H, dx = 0, dy = 0;
      if (ir > cr) {
        dw = H * ir;
        dx = (W - dw) / 2;
      } else {
        dh = W / ir;
        dy = (H - dh) / 2;
      }
      c.save();
      c.filter = 'blur(8px) saturate(0.85)';
      c.drawImage(customBgImage, dx - 16, dy - 16, dw + 32, dh + 32);
      c.restore();

      // Heavy obsidian dimness veil so ONLY text is high contrast!
      c.fillStyle = `rgba(4, 6, 10, ${(dimness / 100).toFixed(3)})`;
      c.fillRect(0, 0, W, H);
    } else {
      // Subtle atmospheric poster corner glows (very dim by default!)
      const gL = c.createRadialGradient(W * 0.04, H * 0.08, 10, W * 0.1, H * 0.14, W * 0.58);
      gL.addColorStop(0, rgbaStr(theme.glowLeft, 0.34 * glowFactor));
      gL.addColorStop(0.5, rgbaStr(theme.glowLeft, 0.09 * glowFactor));
      gL.addColorStop(1, 'rgba(4, 6, 10, 0)');
      c.fillStyle = gL;
      c.fillRect(0, 0, W, H);

      const gR = c.createRadialGradient(W * 0.96, H * 0.92, 10, W * 0.88, H * 0.86, W * 0.62);
      gR.addColorStop(0, rgbaStr(theme.glowRight, 0.32 * glowFactor));
      gR.addColorStop(0.5, rgbaStr(theme.glowRight, 0.09 * glowFactor));
      gR.addColorStop(1, 'rgba(4, 6, 10, 0)');
      c.fillStyle = gR;
      c.fillRect(0, 0, W, H);

      // Ultra-faint compass watermark (pure atmosphere, zero distraction)
      if (theme.compass) {
        c.save();
        c.translate(W * 0.86, H * 0.22);
        c.globalAlpha = 0.065 * glowFactor + 0.025;
        c.strokeStyle = theme.accentSecondary;
        c.lineWidth = 1.6;
        c.beginPath();
        c.arc(0, 0, 150, Math.PI, 0, false);
        c.stroke();

        // Faceted silhouette star
        c.fillStyle = theme.accentPrimary;
        c.beginPath(); c.moveTo(0, 0); c.lineTo(0, -165); c.lineTo(-18, -18); c.closePath(); c.fill();
        c.fillStyle = theme.accentSecondary;
        c.beginPath(); c.moveTo(0, 0); c.lineTo(145, 0); c.lineTo(18, -18); c.closePath(); c.fill();
        c.fillStyle = '#FFFFFF';
        c.beginPath(); c.moveTo(0, 0); c.lineTo(0, 75); c.lineTo(18, 18); c.closePath(); c.fill();
        c.fillStyle = theme.accentPrimary;
        c.beginPath(); c.moveTo(0, 0); c.lineTo(-145, 0); c.lineTo(-18, 18); c.closePath(); c.fill();
        c.restore();
      }

      // Ultra-dim corner halftone dots (poster DNA)
      c.save();
      const dotAlpha = 0.14 * glowFactor + 0.03;
      for (let r = 0; r < 8; r++) {
        for (let col = 0; col < 10; col++) {
          const d = Math.hypot(col, r);
          if (d > 9) continue;
          const rad = Math.max(0.8, 2.4 - d * 0.18);
          c.fillStyle = rgbaStr(theme.accentSecondary, dotAlpha * (1 - d / 10));
          c.beginPath();
          c.arc(W - 24 - col * 16, 24 + r * 16, rad, 0, Math.PI * 2);
          c.fill();
          c.fillStyle = rgbaStr(theme.accentPrimary, dotAlpha * (1 - d / 10));
          c.beginPath();
          c.arc(24 + col * 16, H - 24 - r * 16, rad, 0, Math.PI * 2);
          c.fill();
        }
      }
      c.restore();

      // Master dimming vignette so center text zone is pitch-quiet
      const vig = c.createRadialGradient(W * 0.5, H * 0.5, W * 0.12, W * 0.5, H * 0.5, W * 0.72);
      vig.addColorStop(0, `rgba(3, 5, 8, ${(clamp((dimness - 65) / 48, 0.15, 0.72)).toFixed(3)})`);
      vig.addColorStop(1, 'rgba(2, 3, 6, 0.72)');
      c.fillStyle = vig;
      c.fillRect(0, 0, W, H);
    }

    // Subtle hairline top & bottom event edge accent (quiet, dim, premium)
    const barG = c.createLinearGradient(0, 0, W, 0);
    barG.addColorStop(0, rgbaStr(theme.accentPrimary, 0.55));
    barG.addColorStop(0.5, rgbaStr('#FFFFFF', 0.16));
    barG.addColorStop(1, rgbaStr(theme.accentSecondary, 0.55));
    c.fillStyle = barG;
    c.fillRect(0, 0, W, 4);

    if (cfg.showBrandFooter !== false) {
      c.fillStyle = 'rgba(255, 255, 255, 0.24)';
      c.font = '700 14px "Montserrat", sans-serif';
      c.textAlign = 'left';
      c.textBaseline = 'bottom';
      c.fillText(cfg.brandFooterText || theme.brandTag, 64, H - 30);
    }

    c.restore();
  }

  /* ========================================================================
     2. HIGH-CONTRAST SLIDE RENDERER (Main Points Brighter, Sub-Points Distinct)
     ======================================================================== */
  function getFontFamilies(fontPreset) {
    if (fontPreset === 'days') {
      return { main: '"Days", "Montserrat", sans-serif', sub: '"Days", "Inter", "Segoe UI", sans-serif', weightMain: 700, weightSub: 400 };
    }
    if (fontPreset === 'montserrat') {
      return { main: '"Montserrat", sans-serif', sub: '"Inter", "Segoe UI", sans-serif', weightMain: 800, weightSub: 500 };
    }
    if (fontPreset === 'clean-sans') {
      return { main: '"Inter", "Segoe UI", sans-serif', sub: '"Inter", "Segoe UI", sans-serif', weightMain: 800, weightSub: 500 };
    }
    // Default: Youth Ignite Poster Condensed Display + Crisp Inter Sub-Points
    return { main: '"Barlow Condensed", "Bahnschrift Condensed", sans-serif', sub: '"Inter", "Segoe UI", sans-serif', weightMain: 900, weightSub: 500 };
  }

  let _fontsPreloadPromise = null;
  async function ensureFontsLoaded(fontPreset) {
    if (typeof document === 'undefined' || !document.fonts) return;
    try {
      const specs = [
        '700 48px "Days"',
        '400 32px "Days"',
        '900 48px "Barlow Condensed"',
        '700 48px "Barlow Condensed"',
        '800 48px "Montserrat"',
        '700 28px "Montserrat"',
        '800 48px "Inter"',
        '500 32px "Inter"',
      ];
      if (fontPreset === 'days') {
        await Promise.all([
          document.fonts.load('700 48px "Days"', 'UNSTOPPABLE 123'),
          document.fonts.load('400 32px "Days"', 'Surrender aligns your direction'),
        ]);
      } else if (!_fontsPreloadPromise) {
        _fontsPreloadPromise = Promise.all(specs.map((s) => document.fonts.load(s, 'AaBbCc123').catch(() => [])));
        await _fontsPreloadPromise;
      }
      await document.fonts.ready;
    } catch {}
  }

  function resolveAlign(slide, cfg) {
    const raw = (slide && slide.align) || (cfg && cfg.textAlign) || '';
    if (raw === 'left' || raw === 'center' || raw === 'right') return raw;
    const layout = (slide && slide.layout) || 'points';
    return layout === 'cover' || layout === 'statement' ? 'center' : 'left';
  }

  function resolveSlideSizes(slide) {
    const s = (slide && slide.sizes) || {};
    return {
      main: clamp(Number(s.main ?? 100), 60, 160) / 100,
      sub: clamp(Number(s.sub ?? 100), 60, 160) / 100,
      verse: clamp(Number(s.verse ?? 100), 60, 160) / 100,
    };
  }

  function renderSlideToCanvas(canvas, slide, slideIndex, totalSlides, cfg, customBgImage = null) {
    const { W, H } = getDimensions(cfg.aspect || '4:3');
    if (canvas.width !== W || canvas.height !== H) {
      canvas.width = W;
      canvas.height = H;
    }
    const c = canvas.getContext('2d');
    const theme = THEMES[cfg.themeId] || THEMES['youth-ignite'];
    const fonts = getFontFamilies(cfg.fontPreset || 'poster');

    // 1. Ultra-Dim Event Background
    renderDimBackground(c, W, H, cfg, customBgImage);

    // Subtle dim slide number in bottom-right
    if (cfg.showSlideNum !== false) {
      c.save();
      c.fillStyle = 'rgba(255, 255, 255, 0.22)';
      c.font = '700 14px "Montserrat", sans-serif';
      c.textAlign = 'right';
      c.textBaseline = 'bottom';
      c.fillText(`${String(slideIndex + 1).padStart(2, '0')} / ${String(totalSlides).padStart(2, '0')}`, W - 64, H - 30);
      c.restore();
    }

    const mainColor = cfg.mainColor || theme.defaultMain;
    const subColor = cfg.subColor || theme.defaultSub;
    const verseColor = cfg.verseColor || theme.defaultVerse;
    const subAlpha = clamp((Number(cfg.subBrightness ?? 82)) / 100, 0.45, 0.96);
    const scaleMul = clamp((Number(cfg.textScale ?? 100)) / 100, 0.65, 1.45);
    const szMul = resolveSlideSizes(slide);
    const layout = slide.layout || 'points';
    const align = resolveAlign(slide, cfg);
    const items = Array.isArray(slide.items) ? slide.items : [];

    // Safe text margins tailored for 4:3 vs 16:9 LED walls
    const padX = W === 1440 ? 96 : 136;
    const padTop = 94;
    const padBot = 96;
    const contentW = W - padX * 2;
    const availH = H - padTop - padBot;
    const anchorX = align === 'right' ? W - padX : align === 'center' ? W * 0.5 : padX;

    /* --- LAYOUT 1: COVER / MESSAGE TITLE SLIDE --- */
    if (layout === 'cover') {
      const mainItems = items.filter((x) => x.role === 'main');
      const subItems = items.filter((x) => x.role === 'sub');
      const verseItems = items.filter((x) => x.role === 'verse');
      const titleText = mainItems.map((x) => x.text).join(' ') || (items[0] ? items[0].text : 'MESSAGE TITLE');
      const subText = subItems.map((x) => x.text).join('  ·  ');
      const verseText = verseItems.map((x) => x.text).join('  ·  ');

      c.save();
      // Kicker / Event Eyebrow
      const kicker = (slide.kicker || theme.brandTag).toUpperCase();
      c.fillStyle = rgbaStr(theme.accentPrimary, 0.9);
      c.font = '800 20px "Montserrat", sans-serif';
      c.textAlign = align;
      c.textBaseline = 'middle';
      c.fillText(kicker, anchorX, H * 0.27);

      // Auto-fit blazing bright Main Title
      let titleSize = Math.round(118 * scaleMul * szMul.main);
      let titleLines = [];
      while (titleSize > 48) {
        c.font = `${fonts.weightMain} ${titleSize}px ${fonts.main}`;
        titleLines = wrapLines(c, titleText.toUpperCase(), contentW * 0.94);
        if (titleLines.length * (titleSize * 1.06) <= H * 0.48) break;
        titleSize -= 6;
      }

      const lineH = titleSize * 1.06;
      const totalTitleH = titleLines.length * lineH;
      let ty = H * 0.49 - totalTitleH * 0.5 - (subText || verseText ? 26 : 0);

      c.fillStyle = mainColor;
      c.shadowColor = 'rgba(0,0,0,0.95)';
      c.shadowBlur = 24;
      c.shadowOffsetY = 5;
      c.textAlign = align;
      c.textBaseline = 'top';
      for (const l of titleLines) {
        c.fillText(l, anchorX, ty);
        ty += lineH;
      }
      c.shadowBlur = 0;
      c.shadowOffsetY = 0;

      // Razor-thin Poster Accent Rule
      const ruleW = 240;
      const ruleX = align === 'right' ? W - padX - ruleW : align === 'center' ? W * 0.5 - ruleW / 2 : padX;
      const rg = c.createLinearGradient(ruleX, 0, ruleX + ruleW, 0);
      rg.addColorStop(0, theme.accentPrimary);
      rg.addColorStop(1, theme.accentSecondary);
      c.fillStyle = rg;
      drawRoundedRect(c, ruleX, ty + 18, ruleW, 4, 2);
      c.fill();

      let belowY = ty + 48;

      // Distinct Softer-Color Subtitle / Speaker
      if (subText) {
        const subSz = Math.round(34 * scaleMul * szMul.sub);
        c.font = `${fonts.weightSub || 600} ${subSz}px ${fonts.sub}`;
        c.fillStyle = rgbaStr(subColor, subAlpha);
        c.textAlign = align;
        const sLines = wrapLines(c, subText, contentW * 0.86);
        for (const sl of sLines) {
          c.fillText(sl, anchorX, belowY);
          belowY += subSz * 1.32;
        }
      }

      if (verseText) {
        const vSz = Math.round(26 * scaleMul * szMul.verse);
        c.font = `800 ${vSz}px "Montserrat", sans-serif`;
        c.fillStyle = verseColor;
        c.textAlign = align;
        const vLines = wrapLines(c, '✦  ' + verseText.toUpperCase(), contentW * 0.86);
        belowY += subText ? 12 : 0;
        for (const vl of vLines) {
          c.fillText(vl, anchorX, belowY);
          belowY += vSz * 1.3;
        }
      }
      c.restore();
      return;
    }

    /* --- LAYOUT 2: SCRIPTURE / BIBLE VERSE SLIDE --- */
    if (layout === 'scripture') {
      const verseRefs = items.filter((x) => x.role === 'verse');
      const verseBodies = items.filter((x) => x.role !== 'verse');
      const bodyStr = verseBodies.map((x) => x.text).join(' ') || (items[0] ? items[0].text : '');
      const refStr = verseRefs.map((x) => x.text).join(' · ');

      c.save();
      const quoteW = align === 'center' ? contentW * 0.90 : contentW - 64;
      const quoteX = align === 'right' ? W - padX - 44 : align === 'center' ? W * 0.5 : padX + 44;

      // Auto-fit crisp blazing bright Scripture text
      let vSize = Math.round(56 * scaleMul * szMul.main);
      let vLines = [];
      while (vSize > 26) {
        c.font = `${fonts.weightSub === 400 ? 400 : 700} ${vSize}px ${fonts.sub}`;
        vLines = wrapLines(c, bodyStr, quoteW);
        if (vLines.length * (vSize * 1.38) <= availH - 140) break;
        vSize -= 3;
      }

      const lh = vSize * 1.38;
      const refSz = Math.round(28 * scaleMul * szMul.verse);
      const blockH = vLines.length * lh + (refStr ? refSz + 54 : 0);
      const startY = padTop + Math.max(0, (availH - blockH) * 0.46);

      if (align === 'center') {
        const barW = 220;
        const bgG = c.createLinearGradient(W * 0.5 - barW / 2, 0, W * 0.5 + barW / 2, 0);
        bgG.addColorStop(0, theme.accentPrimary);
        bgG.addColorStop(1, theme.accentSecondary);
        c.fillStyle = bgG;
        drawRoundedRect(c, W * 0.5 - barW / 2, startY - 26, barW, 5, 3);
        c.fill();
      } else {
        // Glowing Vertical Accent Quote Bar on Left or Right
        const barX = align === 'right' ? W - padX - 7 : padX;
        const bgG = c.createLinearGradient(0, startY, 0, startY + vLines.length * lh);
        bgG.addColorStop(0, theme.accentPrimary);
        bgG.addColorStop(1, theme.accentSecondary);
        c.fillStyle = bgG;
        drawRoundedRect(c, barX, startY + 6, 7, Math.max(80, vLines.length * lh - 12), 4);
        c.fill();
      }

      // Blazing Bright Verse Body (High Contrast!)
      c.font = `${fonts.weightSub === 400 ? 400 : 700} ${vSize}px ${fonts.sub}`;
      c.fillStyle = mainColor;
      c.shadowColor = 'rgba(0,0,0,0.94)';
      c.shadowBlur = 18;
      c.textAlign = align;
      c.textBaseline = 'top';
      let y = startY;
      for (const l of vLines) {
        c.fillText(l, quoteX, y);
        y += lh;
      }
      c.shadowBlur = 0;

      // Distinct Glowing Reference Badge (em-dash always on the LEFT start of text!)
      if (refStr) {
        const refY = y + 30;
        c.font = `800 ${refSz}px "Montserrat", sans-serif`;
        c.fillStyle = verseColor;
        c.textAlign = align;
        c.fillText('—  ' + refStr.toUpperCase(), quoteX, refY);
      }

      c.restore();
      return;
    }

    /* --- LAYOUT 3: BIG STATEMENT / TAKEAWAY SLIDE --- */
    if (layout === 'statement') {
      const mainItems = items.filter((x) => x.role === 'main');
      const subItems = items.filter((x) => x.role === 'sub');
      const verseItems = items.filter((x) => x.role === 'verse');
      const stmtText = mainItems.map((x) => x.text).join(' ') || (items[0] ? items[0].text : '');
      const subText = subItems.map((x) => x.text).join(' · ');
      const verseText = verseItems.map((x) => x.text).join(' · ');

      c.save();
      let stSize = Math.round(92 * scaleMul * szMul.main);
      let stLines = [];
      while (stSize > 40) {
        c.font = `${fonts.weightMain} ${stSize}px ${fonts.main}`;
        stLines = wrapLines(c, stmtText.toUpperCase(), contentW * 0.92);
        if (stLines.length * (stSize * 1.12) <= availH - 130) break;
        stSize -= 5;
      }

      const lh = stSize * 1.12;
      const totalH = stLines.length * lh + (subText ? 84 : 0) + (verseText ? 54 : 0);
      let y = padTop + Math.max(0, (availH - totalH) * 0.48);

      if (slide.kicker) {
        c.fillStyle = theme.accentPrimary;
        c.font = '800 18px "Montserrat", sans-serif';
        c.textAlign = align;
        c.textBaseline = 'bottom';
        c.fillText(slide.kicker.toUpperCase(), anchorX, y - 24);
      }

      c.font = `${fonts.weightMain} ${stSize}px ${fonts.main}`;
      c.fillStyle = mainColor;
      c.shadowColor = 'rgba(0,0,0,0.95)';
      c.shadowBlur = 24;
      c.textAlign = align;
      c.textBaseline = 'top';
      for (const l of stLines) {
        c.fillText(l, anchorX, y);
        y += lh;
      }
      c.shadowBlur = 0;

      let sy = y + 32;
      if (subText) {
        const subSz = Math.round(32 * scaleMul * szMul.sub);
        c.font = `${fonts.weightSub || 600} ${subSz}px ${fonts.sub}`;
        c.fillStyle = rgbaStr(subColor, subAlpha);
        c.textAlign = align;
        const sLines = wrapLines(c, subText, contentW * 0.85);
        for (const sl of sLines) {
          c.fillText(sl, anchorX, sy);
          sy += subSz * 1.34;
        }
      }

      if (verseText) {
        const vSz = Math.round(26 * scaleMul * szMul.verse);
        c.font = `800 ${vSz}px "Montserrat", sans-serif`;
        c.fillStyle = verseColor;
        c.textAlign = align;
        const vLines = wrapLines(c, '✦  ' + verseText.toUpperCase(), contentW * 0.85);
        sy += subText ? 12 : 0;
        for (const vl of vLines) {
          c.fillText(vl, anchorX, sy);
          sy += vSz * 1.3;
        }
      }

      c.restore();
      return;
    }

    /* --- LAYOUT 4 (DEFAULT): MAIN POINTS (BRIGHTEST) + SUB-POINTS (DISTINCT CALMER COLOR) --- */
    c.save();

    // Auto-fit iterative scaler so even dense preacher slides NEVER clip!
    let fitFactor = 1.0;
    let measuredBlocks = [];
    let totalBlockH = 0;

    for (let attempt = 0; attempt < 12; attempt++) {
      measuredBlocks = [];
      totalBlockH = slide.kicker ? 44 : 0;

      const mainSz = Math.round(72 * scaleMul * szMul.main * fitFactor);
      const subSz = Math.round(38 * scaleMul * szMul.sub * fitFactor);
      const verseSz = Math.round(28 * scaleMul * szMul.verse * fitFactor);

      for (let idx = 0; idx < items.length; idx++) {
        const it = items[idx];
        const prev = idx > 0 ? items[idx - 1] : null;
        if (it.role === 'main') {
          c.font = `${fonts.weightMain} ${mainSz}px ${fonts.main}`;
          const lines = wrapLines(c, it.text, contentW - 28);
          const lh = mainSz * 1.08;
          const gapBefore = prev ? Math.round(34 * fitFactor) : 0;
          const h = gapBefore + lines.length * lh + Math.round(18 * fitFactor);
          measuredBlocks.push({ role: 'main', lines, size: mainSz, lh, gapBefore, h });
          totalBlockH += h;
        } else if (it.role === 'verse') {
          c.font = `800 ${verseSz}px "Montserrat", sans-serif`;
          const lines = wrapLines(c, '✦  ' + it.text, contentW - 40);
          const lh = verseSz * 1.3;
          const gapBefore = prev ? Math.round(20 * fitFactor) : 0;
          const h = gapBefore + lines.length * lh + 8;
          measuredBlocks.push({ role: 'verse', lines, size: verseSz, lh, gapBefore, h });
          totalBlockH += h;
        } else {
          // Sub-Point (reserve comfortable space for the left-side bullet dot!)
          c.font = `${fonts.weightSub || 500} ${subSz}px ${fonts.sub}`;
          const subMaxW = align === 'center' ? contentW - 40 : contentW - 76;
          const lines = wrapLines(c, it.text, subMaxW);
          const lh = subSz * 1.34;
          const gapBefore = prev && prev.role === 'main' ? Math.round(18 * fitFactor) : Math.round(14 * fitFactor);
          const h = gapBefore + lines.length * lh;
          measuredBlocks.push({ role: 'sub', lines, size: subSz, lh, gapBefore, h });
          totalBlockH += h;
        }
      }

      if (totalBlockH <= availH) break;
      fitFactor *= 0.90;
    }

    // Vertically center the entire block cleanly inside the ultra-dim stage!
    let curY = padTop + Math.max(0, (availH - totalBlockH) * 0.46);

    // Optional Kicker Pill
    if (slide.kicker) {
      c.fillStyle = theme.accentPrimary;
      c.font = '800 18px "Montserrat", sans-serif';
      c.textAlign = align;
      c.textBaseline = 'top';
      c.fillText(slide.kicker.toUpperCase(), anchorX, curY);
      curY += 40;
    }

    for (let bi = 0; bi < measuredBlocks.length; bi++) {
      const blk = measuredBlocks[bi];
      curY += blk.gapBefore;

      if (blk.role === 'main') {
        const accentBarH = Math.max(blk.size * 0.78, blk.lines.length * blk.lh - 10);
        if (align === 'left') {
          c.fillStyle = theme.accentPrimary;
          drawRoundedRect(c, padX, curY + 6, 7, accentBarH, 4);
          c.fill();
        } else if (align === 'right') {
          c.fillStyle = theme.accentPrimary;
          drawRoundedRect(c, W - padX - 7, curY + 6, 7, accentBarH, 4);
          c.fill();
        }

        const mainX = align === 'right' ? W - padX - 26 : align === 'center' ? W * 0.5 : padX + 26;

        // ULTRA-BRIGHT HIGH-CONTRAST MAIN POINT!
        c.font = `${fonts.weightMain} ${blk.size}px ${fonts.main}`;
        c.fillStyle = mainColor;
        c.shadowColor = 'rgba(0, 0, 0, 0.96)';
        c.shadowBlur = 20;
        c.shadowOffsetY = 4;
        c.textAlign = align;
        c.textBaseline = 'top';
        for (const l of blk.lines) {
          c.fillText(l, mainX, curY);
          curY += blk.lh;
        }
        c.shadowBlur = 0;
        c.shadowOffsetY = 0;

        // Subtle razor-thin gradient underline under Main Point
        const uW = Math.min(240, contentW * 0.25);
        if (align === 'right') {
          const ux = W - padX - 26 - uW;
          const ug = c.createLinearGradient(ux, 0, ux + uW, 0);
          ug.addColorStop(0, rgbaStr(theme.accentSecondary, 0.0));
          ug.addColorStop(1, rgbaStr(theme.accentPrimary, 0.85));
          c.fillStyle = ug;
          c.fillRect(ux, curY + 4, uW, 3);
        } else if (align === 'center') {
          const ux = W * 0.5 - uW / 2;
          const ug = c.createLinearGradient(ux, 0, ux + uW, 0);
          ug.addColorStop(0, rgbaStr(theme.accentPrimary, 0.0));
          ug.addColorStop(0.5, rgbaStr(theme.accentPrimary, 0.9));
          ug.addColorStop(1, rgbaStr(theme.accentSecondary, 0.0));
          c.fillStyle = ug;
          c.fillRect(ux, curY + 4, uW, 3);
        } else {
          const ug = c.createLinearGradient(padX + 26, 0, padX + 26 + uW, 0);
          ug.addColorStop(0, rgbaStr(theme.accentPrimary, 0.85));
          ug.addColorStop(1, rgbaStr(theme.accentSecondary, 0.0));
          c.fillStyle = ug;
          c.fillRect(padX + 26, curY + 4, uW, 3);
        }
        curY += Math.round(18 * fitFactor);
      } else if (blk.role === 'verse') {
        const vX = align === 'right' ? W - padX - 26 : align === 'center' ? W * 0.5 : padX + 26;
        c.font = `800 ${blk.size}px "Montserrat", sans-serif`;
        c.fillStyle = verseColor;
        c.textAlign = align;
        c.textBaseline = 'top';
        for (const l of blk.lines) {
          c.fillText(l, vX, curY);
          curY += blk.lh;
        }
        curY += 8;
      } else {
        // SUB-POINT: Distinct Color, Softer Brightness than Main Point!
        // Bullet ALWAYS sits on the LEFT (leading) side of the text, even when right-aligned!
        const subX = align === 'right' ? W - padX - 26 : align === 'center' ? W * 0.5 : padX + 64;
        const bulletR = Math.max(4, blk.size * 0.14);
        c.font = `${fonts.weightSub || 500} ${blk.size}px ${fonts.sub}`;

        if (align === 'left') {
          c.fillStyle = rgbaStr(theme.accentSecondary, subAlpha * 0.92);
          c.beginPath();
          c.arc(padX + 40, curY + blk.size * 0.56, bulletR, 0, Math.PI * 2);
          c.fill();
        } else if (align === 'right' && blk.lines.length > 0) {
          const firstLineW = c.measureText(blk.lines[0]).width;
          const dotGap = Math.max(18, blk.size * 0.52);
          const dotX = Math.max(padX + bulletR + 4, subX - firstLineW - dotGap);
          c.fillStyle = rgbaStr(theme.accentSecondary, subAlpha * 0.92);
          c.beginPath();
          c.arc(dotX, curY + blk.size * 0.56, bulletR, 0, Math.PI * 2);
          c.fill();
        }

        c.fillStyle = rgbaStr(subColor, subAlpha);
        c.shadowColor = 'rgba(0, 0, 0, 0.85)';
        c.shadowBlur = 10;
        c.textAlign = align;
        c.textBaseline = 'top';
        for (const l of blk.lines) {
          c.fillText(l, subX, curY);
          curY += blk.lh;
        }
        c.shadowBlur = 0;
      }
    }

    c.restore();
  }

  /* ========================================================================
     PURE-JS STORED ZIP BUILDER (Used for Native .PPTX + PNG .ZIP Exports!)
     ======================================================================== */
  const CRC_TABLE = (() => {
    const t = new Uint32Array(256);
    for (let n = 0; n < 256; n++) {
      let c = n;
      for (let k = 0; k < 8; k++) c = (c & 1) ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
      t[n] = c >>> 0;
    }
    return t;
  })();

  function crc32(u8) {
    let c = 0xffffffff;
    for (let i = 0; i < u8.length; i++) c = CRC_TABLE[(c ^ u8[i]) & 0xff] ^ (c >>> 8);
    return (c ^ 0xffffffff) >>> 0;
  }

  function buildZipBlob(fileEntries, mime = 'application/zip') {
    // fileEntries: Array<{ name: string, data: Uint8Array | string }>
    const enc = new TextEncoder();
    const localParts = [];
    const centralParts = [];
    let offset = 0;

    for (const fe of fileEntries) {
      const nameBytes = enc.encode(fe.name);
      const dataBytes = typeof fe.data === 'string' ? enc.encode(fe.data) : fe.data;
      const crc = crc32(dataBytes);
      const size = dataBytes.length;

      // Local file header (30 + nameLen)
      const lh = new Uint8Array(30 + nameBytes.length);
      const ldv = new DataView(lh.buffer);
      ldv.setUint32(0, 0x04034b50, true);
      ldv.setUint16(4, 20, true);
      ldv.setUint16(6, 0x0800, true); // UTF-8
      ldv.setUint16(8, 0, true);      // Store (no compression)
      ldv.setUint16(10, 0, true);
      ldv.setUint16(12, 0x5421, true);
      ldv.setUint32(14, crc, true);
      ldv.setUint32(18, size, true);
      ldv.setUint32(22, size, true);
      ldv.setUint16(26, nameBytes.length, true);
      ldv.setUint16(28, 0, true);
      lh.set(nameBytes, 30);

      localParts.push(lh, dataBytes);

      // Central directory header (46 + nameLen)
      const ch = new Uint8Array(46 + nameBytes.length);
      const cdv = new DataView(ch.buffer);
      cdv.setUint32(0, 0x02014b50, true);
      cdv.setUint16(4, 20, true);
      cdv.setUint16(6, 20, true);
      cdv.setUint16(8, 0x0800, true);
      cdv.setUint16(10, 0, true);
      cdv.setUint16(12, 0, true);
      cdv.setUint16(14, 0x5421, true);
      cdv.setUint32(16, crc, true);
      cdv.setUint32(20, size, true);
      cdv.setUint32(24, size, true);
      cdv.setUint16(28, nameBytes.length, true);
      cdv.setUint16(30, 0, true);
      cdv.setUint16(32, 0, true);
      cdv.setUint16(34, 0, true);
      cdv.setUint16(36, 0, true);
      cdv.setUint32(38, 0, true);
      cdv.setUint32(42, offset, true);
      ch.set(nameBytes, 46);

      centralParts.push(ch);
      offset += lh.length + dataBytes.length;
    }

    const cdStart = offset;
    let cdSize = 0;
    for (const cp of centralParts) cdSize += cp.length;

    const eocd = new Uint8Array(22);
    const edv = new DataView(eocd.buffer);
    edv.setUint32(0, 0x06054b50, true);
    edv.setUint16(4, 0, true);
    edv.setUint16(6, 0, true);
    edv.setUint16(8, fileEntries.length, true);
    edv.setUint16(10, fileEntries.length, true);
    edv.setUint32(12, cdSize, true);
    edv.setUint32(16, cdStart, true);
    edv.setUint16(20, 0, true);

    return new Blob([...localParts, ...centralParts, eocd], { type: mime });
  }

  function dataUrlToUint8(dataUrl) {
    const b64 = dataUrl.split(',')[1] || '';
    const bin = atob(b64);
    const out = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
    return out;
  }

  function escXml(s) {
    return String(s || '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&apos;');
  }

  /* ========================================================================
     3. EXPORT NATIVE EDITABLE POWERPOINT (.PPTX) - 100% OFFLINE!
     Embeds the exact ultra-dim event backdrop + real editable Main/Sub text!
     ======================================================================== */
  async function exportRestyledPptx(slides, cfg, customBgImage = null, onProgress = () => {}) {
    await ensureFontsLoaded(cfg.fontPreset);
    const { W, H } = getDimensions(cfg.aspect || '4:3');
    const theme = THEMES[cfg.themeId] || THEMES['youth-ignite'];

    // PowerPoint EMU dimensions: 4:3 = 9144000 x 6858000 | 16:9 = 12192000 x 6858000
    const cxEmu = cfg.aspect === '16:9' ? 12192000 : 9144000;
    const cyEmu = 6858000;

    // Render crisp ultra-dim background image once to embed in ppt/media/bg.jpg
    onProgress('Rendering ultra-dim event backdrop for PowerPoint...');
    const bgCanv = document.createElement('canvas');
    bgCanv.width = W;
    bgCanv.height = H;
    renderDimBackground(bgCanv.getContext('2d'), W, H, cfg, customBgImage);
    const bgJpgBytes = dataUrlToUint8(bgCanv.toDataURL('image/jpeg', 0.92));

    const mainHex = hexClean6(cfg.mainColor || theme.defaultMain, 'FFFFFF');
    const subHex = dimHexColor(cfg.subColor || theme.defaultSub, clamp((Number(cfg.subBrightness ?? 82)) / 100, 0.45, 0.98));
    const verseHex = hexClean6(cfg.verseColor || theme.defaultVerse, 'FF9E57');
    const accentHex = hexClean6(theme.accentPrimary, 'FF6B1A');
    const fontScale = clamp((Number(cfg.textScale ?? 100)) / 100, 0.65, 1.45);
    const mainFont = cfg.fontPreset === 'days' ? 'Days' : cfg.fontPreset === 'montserrat' ? 'Montserrat' : cfg.fontPreset === 'clean-sans' ? 'Segoe UI' : 'Bahnschrift Condensed';
    const subFont = cfg.fontPreset === 'days' ? 'Days' : 'Segoe UI';

    const files = [];
    const slideOverrides = [];
    const presRelLines = [
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>',
    ];
    const sldIdLines = [];

    for (let i = 0; i < slides.length; i++) {
      onProgress(`Building editable PowerPoint slide ${i + 1} of ${slides.length}...`);
      const sNum = i + 1;
      const rId = `rId${sNum + 1}`;
      const sl = slides[i];
      const items = Array.isArray(sl.items) ? sl.items : [];
      const effAlign = resolveAlign(sl, cfg);
      const isCenter = effAlign === 'center';
      const isRight = effAlign === 'right';
      const align = isCenter ? 'ctr' : isRight ? 'r' : 'l';

      slideOverrides.push(
        `<Override PartName="/ppt/slides/slide${sNum}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`
      );
      presRelLines.push(
        `<Relationship Id="${rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${sNum}.xml"/>`
      );
      sldIdLines.push(`<p:sldId id="${255 + sNum}" r:id="${rId}"/>`);

      // Build paragraphs for native PowerPoint text frame
      const pXml = [];
      if (sl.kicker) {
        pXml.push(
          `<a:p><a:pPr algn="${align}" spcAft="1200"/><a:r><a:rPr lang="en-US" sz="1400" b="1"><a:solidFill><a:srgbClr val="${accentHex}"/></a:solidFill><a:latin typeface="Montserrat"/></a:rPr><a:t>${escXml(sl.kicker.toUpperCase())}</a:t></a:r></a:p>`
        );
      }

      const densityShrink = items.length > 6 ? 0.78 : items.length > 4 ? 0.88 : 1.0;
      const szMul = resolveSlideSizes(sl);

      for (const it of items) {
        if (it.role === 'main') {
          const basePt = sl.layout === 'cover' ? 52 : sl.layout === 'statement' ? 44 : sl.layout === 'scripture' ? 30 : 38;
          const sz = Math.round(basePt * fontScale * szMul.main * densityShrink) * 100;
          const txt = sl.layout === 'cover' || sl.layout === 'statement' ? it.text.toUpperCase() : it.text;
          pXml.push(
            `<a:p><a:pPr algn="${align}" spcBef="800" spcAft="600"/><a:r><a:rPr lang="en-US" sz="${sz}" b="1"><a:solidFill><a:srgbClr val="${mainHex}"/></a:solidFill><a:latin typeface="${escXml(mainFont)}"/></a:rPr><a:t>${escXml(txt)}</a:t></a:r></a:p>`
          );
        } else if (it.role === 'verse') {
          const sz = Math.round(20 * fontScale * szMul.verse * densityShrink) * 100;
          pXml.push(
            `<a:p><a:pPr algn="${align}" spcBef="1000" spcAft="400"/><a:r><a:rPr lang="en-US" sz="${sz}" b="1"><a:solidFill><a:srgbClr val="${verseHex}"/></a:solidFill><a:latin typeface="Montserrat"/></a:rPr><a:t>${escXml('— ' + it.text.toUpperCase())}</a:t></a:r></a:p>`
          );
        } else {
          const sz = Math.round(22 * fontScale * szMul.sub * densityShrink) * 100;
          const bulletText = isCenter ? it.text : '▸  ' + it.text;
          const marL = isCenter || isRight ? '0' : '274320';
          pXml.push(
            `<a:p><a:pPr algn="${align}" marL="${marL}" spcBef="350" spcAft="350"/><a:r><a:rPr lang="en-US" sz="${sz}" b="0"><a:solidFill><a:srgbClr val="${subHex}"/></a:solidFill><a:latin typeface="${escXml(subFont)}"/></a:rPr><a:t>${escXml(bulletText)}</a:t></a:r></a:p>`
          );
        }
      }

      if (pXml.length === 0) {
        pXml.push('<a:p><a:endParaRPr lang="en-US"/></a:p>');
      }

      const boxX = Math.round(cxEmu * 0.075);
      const boxY = Math.round(cyEmu * 0.11);
      const boxW = Math.round(cxEmu * 0.85);
      const boxH = Math.round(cyEmu * 0.78);

      const slideXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:bg>
      <p:bgPr>
        <a:blipFill dpi="0" rotWithShape="1">
          <a:blip r:embed="rId2"/>
          <a:stretch><a:fillRect/></a:stretch>
        </a:blipFill>
        <a:effectLst/>
      </p:bgPr>
    </p:bg>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Restyled Content"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="${boxX}" y="${boxY}"/><a:ext cx="${boxW}" cy="${boxH}"/></a:xfrm>
          <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
          <a:noFill/>
        </p:spPr>
        <p:txBody>
          <a:bodyPr wrap="square" anchor="ctr" lIns="91440" tIns="91440" rIns="91440" bIns="91440"><a:normAutofit/></a:bodyPr>
          <a:lstStyle/>
          ${pXml.join('\n          ')}
        </p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sld>`;

      const slideRelXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/bg.jpg"/>
</Relationships>`;

      files.push({ name: `ppt/slides/slide${sNum}.xml`, data: slideXml });
      files.push({ name: `ppt/slides/_rels/slide${sNum}.xml.rels`, data: slideRelXml });
    }

    // Standard minimal Office OpenXML scaffolding
    files.push({
      name: '[Content_Types].xml',
      data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="jpg" ContentType="image/jpeg"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
  ${slideOverrides.join('\n  ')}
</Types>`,
    });

    files.push({
      name: '_rels/.rels',
      data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
</Relationships>`,
    });

    files.push({
      name: 'ppt/presentation.xml',
      data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>
  <p:sldIdLst>${sldIdLines.join('')}</p:sldIdLst>
  <p:sldSz cx="${cxEmu}" cy="${cyEmu}" type="${cfg.aspect === '16:9' ? 'screen16x9' : 'screen4x3'}"/>
  <p:notesSz cx="6858000" cy="9144000"/>
</p:presentation>`,
    });

    files.push({
      name: 'ppt/_rels/presentation.xml.rels',
      data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  ${presRelLines.join('\n  ')}
</Relationships>`,
    });

    files.push({
      name: 'ppt/slideMasters/slideMaster1.xml',
      data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val="04060A"/></a:solidFill><a:effectLst/></p:bgPr></p:bg><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree></p:cSld>
  <p:clrMap bg1="dk1" tx1="lt1" bg2="dk2" tx2="lt2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
  <p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>
</p:sldMaster>`,
    });

    files.push({
      name: 'ppt/slideMasters/_rels/slideMaster1.xml.rels',
      data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>
</Relationships>`,
    });

    files.push({
      name: 'ppt/slideLayouts/slideLayout1.xml',
      data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank" preserve="1">
  <p:cSld name="Blank"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree></p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sldLayout>`,
    });

    files.push({
      name: 'ppt/slideLayouts/_rels/slideLayout1.xml.rels',
      data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>
</Relationships>`,
    });

    files.push({
      name: 'ppt/theme/theme1.xml',
      data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="YouthIgnite2026">
  <a:themeElements>
    <a:clrScheme name="YouthIgnite2026">
      <a:dk1><a:srgbClr val="04060A"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="0C121C"/></a:dk2><a:lt2><a:srgbClr val="7AD4EA"/></a:lt2>
      <a:accent1><a:srgbClr val="FF6B1A"/></a:accent1><a:accent2><a:srgbClr val="08C4E8"/></a:accent2>
      <a:accent3><a:srgbClr val="FF944D"/></a:accent3><a:accent4><a:srgbClr val="70E8FF"/></a:accent4>
      <a:accent5><a:srgbClr val="E6A876"/></a:accent5><a:accent6><a:srgbClr val="A5B8CE"/></a:accent6>
      <a:hlink><a:srgbClr val="08C4E8"/></a:hlink><a:folHlink><a:srgbClr val="FF6B1A"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="YouthIgnite2026">
      <a:majorFont><a:latin typeface="Bahnschrift Condensed"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>
      <a:minorFont><a:latin typeface="Segoe UI"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>
    </a:fontScheme>
    <a:fmtScheme name="YouthIgnite2026">
      <a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>
      <a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>
      <a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>
      <a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>
    </a:fmtScheme>
  </a:themeElements>
</a:theme>`,
    });

    files.push({ name: 'ppt/media/bg.jpg', data: bgJpgBytes });

    return buildZipBlob(files, 'application/vnd.openxmlformats-officedocument.presentationml.presentation');
  }

  /* ========================================================================
     4. EXPORT BROADCAST HIGH-RES PDF (.PDF) - 100% OFFLINE PURE-JS PDF 1.4!
     Pixel-exact poster fonts & contrast -> Drop straight into LED Wall Controller!
     ======================================================================== */
  async function exportRestyledPdf(slides, cfg, customBgImage = null, onProgress = () => {}) {
    await ensureFontsLoaded(cfg.fontPreset);
    const { W, H } = getDimensions(cfg.aspect || '4:3');
    const ptW = W === 1440 ? 720 : 960;
    const ptH = 540;
    const enc = new TextEncoder();
    const workCanvas = document.createElement('canvas');

    const chunks = [];
    const offsets = [0]; // Object 0 is free
    let bytePos = 0;

    function pushBytes(u8) {
      chunks.push(u8);
      bytePos += u8.length;
    }
    function pushStr(s) {
      pushBytes(enc.encode(s));
    }

    pushStr('%PDF-1.4\n%\xE2\xE3\xCF\xD3\n');

    // Reserve Obj 1 (Catalog) and Obj 2 (Pages) -> write pages starting at Obj 3
    // Each slide uses 3 objects: Image (3 + i*3), Content (4 + i*3), Page (5 + i*3)
    const pageObjNums = [];
    const bodyObjs = [];

    for (let i = 0; i < slides.length; i++) {
      onProgress(`Rendering broadcast PDF page ${i + 1} of ${slides.length}...`);
      renderSlideToCanvas(workCanvas, slides[i], i, slides.length, cfg, customBgImage);
      const jpgBytes = dataUrlToUint8(workCanvas.toDataURL('image/jpeg', 0.93));

      const imgId = 3 + i * 3;
      const contentId = 4 + i * 3;
      const pageId = 5 + i * 3;
      pageObjNums.push(pageId);

      bodyObjs.push({
        id: imgId,
        header: `${imgId} 0 obj\n<< /Type /XObject /Subtype /Image /Width ${W} /Height ${H} /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length ${jpgBytes.length} >>\nstream\n`,
        stream: jpgBytes,
        footer: '\nendstream\nendobj\n',
      });

      const drawCmd = `q\n${ptW} 0 0 ${ptH} 0 0 cm\n/Im0 Do\nQ\n`;
      bodyObjs.push({
        id: contentId,
        text: `${contentId} 0 obj\n<< /Length ${drawCmd.length} >>\nstream\n${drawCmd}endstream\nendobj\n`,
      });

      bodyObjs.push({
        id: pageId,
        text: `${pageId} 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${ptW} ${ptH}] /Resources << /XObject << /Im0 ${imgId} 0 R >> >> /Contents ${contentId} 0 R >>\nendobj\n`,
      });
    }

    // Write Obj 1 (Catalog)
    offsets.push(bytePos);
    pushStr('1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n');

    // Write Obj 2 (Pages)
    offsets.push(bytePos);
    pushStr(`2 0 obj\n<< /Type /Pages /Kids [${pageObjNums.map((n) => n + ' 0 R').join(' ')}] /Count ${pageObjNums.length} >>\nendobj\n`);

    // Write Slide Objects in order
    for (const obj of bodyObjs) {
      offsets.push(bytePos);
      if (obj.stream) {
        pushStr(obj.header);
        pushBytes(obj.stream);
        pushStr(obj.footer);
      } else {
        pushStr(obj.text);
      }
    }

    // XRef table
    const xrefPos = bytePos;
    pushStr(`xref\n0 ${offsets.length}\n`);
    pushStr('0000000000 65535 f \n');
    for (let i = 1; i < offsets.length; i++) {
      pushStr(String(offsets[i]).padStart(10, '0') + ' 00000 n \n');
    }

    pushStr(`trailer\n<< /Size ${offsets.length} /Root 1 0 R >>\nstartxref\n${xrefPos}\n%%EOF`);
    return new Blob(chunks, { type: 'application/pdf' });
  }

  /* ========================================================================
     5. EXPORT ALL SLIDES AS CRISP PNG IMAGES (.ZIP)
     ======================================================================== */
  async function exportSlidesPngZip(slides, cfg, customBgImage = null, onProgress = () => {}) {
    await ensureFontsLoaded(cfg.fontPreset);
    const workCanvas = document.createElement('canvas');
    const files = [];

    for (let i = 0; i < slides.length; i++) {
      onProgress(`Rendering PNG slide ${i + 1} of ${slides.length}...`);
      renderSlideToCanvas(workCanvas, slides[i], i, slides.length, cfg, customBgImage);
      const pngBytes = dataUrlToUint8(workCanvas.toDataURL('image/png'));
      files.push({ name: `Slide_${String(i + 1).padStart(2, '0')}.png`, data: pngBytes });
    }

    return buildZipBlob(files, 'application/zip');
  }

  global.YI_RESTYLER = {
    THEMES,
    getDimensions,
    ensureFontsLoaded,
    renderSlideToCanvas,
    exportRestyledPptx,
    exportRestyledPdf,
    exportSlidesPngZip,
  };
})(window);
