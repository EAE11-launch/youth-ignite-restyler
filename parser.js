/* ==========================================================================
   YOUTH IGNITE 2026 - EVENT SLIDE RESTYLER
   100% Offline PPTX (OpenXML ZIP) + PDF (PDF.js) + Text Deck Parser
   Automatically detects Main Points, Sub-Points, and Scripture References
   ========================================================================== */

'use strict';

(function (global) {
  // Regex for detecting Bible book + chapter:verse references
  const BIBLE_REF_RE =
    /\b(?:(?:1|2|3|I|II|III)\s*)?(?:Genesis|Gen|Exodus|Exod?|Leviticus|Lev|Numbers|Num|Deuteronomy|Deut|Joshua|Josh|Judges|Judg|Ruth|Samuel|Sam|Kings|Kgs|Chronicles|Chron|Ezra|Nehemiah|Neh|Esther|Esth|Job|Psalms?|Ps|Proverbs|Prov|Ecclesiastes|Eccl|Song of Solomon|Isaiah|Isa|Jeremiah|Jer|Lamentations|Lam|Ezekiel|Ezek|Daniel|Dan|Hosea|Joel|Amos|Obadiah|Jonah|Micah|Nahum|Habakkuk|Zephaniah|Haggai|Zechariah|Zech|Malachi|Mal|Matthew|Matt|Mark|Luke|John|Acts|Romans|Rom|Corinthians|Cor|Galatians|Gal|Ephesians|Eph|Philippians|Phil|Colossians|Col|Thessalonians|Thess|Timothy|Tim|Titus|Philemon|Hebrews|Heb|James|Jas|Peter|Pet|Jude|Revelation|Rev)\.?\s+\d{1,3}\s*:\s*\d{1,3}(?:\s*[-–—]\s*\d{1,3})?(?:\s*\([A-Z]{2,6}\))?/i;

  const MAIN_PREFIX_RE =
    /^(?:point\s*\d+|part\s*\d+|step\s*\d+|principle\s*\d+|\d{1,2}[\.\)]\s+|[IVX]{1,4}[\.\)]\s+)/i;

  const BULLET_STRIP_RE = /^[\u2022\u2023\u25E6\u2043\u2219\u25AA\u25AB\u25B8\u25BA\u25CF\u25CB\-\*–—·►▸▪•]+\s*/;

  function cleanLine(str) {
    return String(str || '')
      .replace(/\r?\n/g, ' ')
      .replace(/\s+/g, ' ')
      .trim();
  }

  function stripBullet(str) {
    return cleanLine(str).replace(BULLET_STRIP_RE, '').trim();
  }

  function isLikelyBibleRef(str) {
    const t = cleanLine(str);
    return t.length <= 72 && BIBLE_REF_RE.test(t);
  }

  function isSlideNumberNoise(str) {
    const t = cleanLine(str);
    return /^\d{1,3}$/.test(t) || /^slide\s*\d+$/i.test(t);
  }

  /* ========================================================================
     PURE-JS ZIP READER (Native DecompressionStream 'deflate-raw' - 0 deps)
     ======================================================================== */
  async function inflateRaw(u8) {
    if (typeof DecompressionStream === 'undefined') {
      throw new Error('Browser does not support DecompressionStream for PPTX extraction.');
    }
    const ds = new DecompressionStream('deflate-raw');
    const writer = ds.writable.getWriter();
    writer.write(u8);
    writer.close();
    const out = await new Response(ds.readable).arrayBuffer();
    return new Uint8Array(out);
  }

  function parseZipDirectory(arrayBuffer) {
    const bytes = new Uint8Array(arrayBuffer);
    const dv = new DataView(arrayBuffer);
    // Find End of Central Directory (0x06054b50)
    let eocd = -1;
    const minOff = Math.max(0, bytes.length - 65558);
    for (let i = bytes.length - 22; i >= minOff; i--) {
      if (dv.getUint32(i, true) === 0x06054b50) {
        eocd = i;
        break;
      }
    }
    if (eocd < 0) throw new Error('Not a valid .pptx (ZIP) archive.');

    const totalEntries = dv.getUint16(eocd + 10, true);
    const cdOffset = dv.getUint32(eocd + 16, true);
    const entries = new Map();
    const dec = new TextDecoder('utf-8');
    let p = cdOffset;

    for (let i = 0; i < totalEntries && p + 46 <= bytes.length; i++) {
      if (dv.getUint32(p, true) !== 0x02014b50) break;
      const method = dv.getUint16(p + 10, true);
      const compSize = dv.getUint32(p + 20, true);
      const nameLen = dv.getUint16(p + 28, true);
      const extraLen = dv.getUint16(p + 30, true);
      const commentLen = dv.getUint16(p + 32, true);
      const localOff = dv.getUint32(p + 42, true);
      const name = dec.decode(bytes.subarray(p + 46, p + 46 + nameLen));
      entries.set(name, { name, method, compSize, localOff });
      p += 46 + nameLen + extraLen + commentLen;
    }

    async function readEntry(name) {
      const e = entries.get(name);
      if (!e) return null;
      const lp = e.localOff;
      if (dv.getUint32(lp, true) !== 0x04034b50) return null;
      const fnLen = dv.getUint16(lp + 26, true);
      const exLen = dv.getUint16(lp + 28, true);
      const dataStart = lp + 30 + fnLen + exLen;
      const slice = bytes.subarray(dataStart, dataStart + e.compSize);
      if (e.method === 0) return slice;
      if (e.method === 8) return await inflateRaw(slice);
      return null;
    }

    return { entries, readEntry };
  }

  /* ========================================================================
     SMART SLIDE CLASSIFIER: TURNS RAW ITEMS INTO STRUCTURED MAIN/SUB/VERSE
     ======================================================================== */
  function classifySlideItems(rawItems, slideIndex, totalSlides) {
    // Filter noise & duplicates
    const cleaned = [];
    for (const it of rawItems) {
      const text = stripBullet(it.text);
      if (!text || isSlideNumberNoise(text)) continue;
      cleaned.push({
        text,
        size: Number(it.size) || 24,
        bold: Boolean(it.bold),
        lvl: Number(it.lvl) || 0,
        phType: it.phType || '',
        hadBullet: Boolean(it.hadBullet) || BULLET_STRIP_RE.test(cleanLine(it.text)),
        y: Number(it.y) || 0,
      });
    }

    if (cleaned.length === 0) {
      return {
        id: 'sl-' + Date.now() + '-' + slideIndex + '-' + Math.random().toString(36).slice(2, 6),
        layout: 'points',
        kicker: '',
        items: [{ role: 'main', text: `Slide ${slideIndex + 1}` }],
        notes: '',
      };
    }

    // Compute font size distribution on this slide
    const sizes = cleaned.map((x) => x.size).sort((a, b) => a - b);
    const maxSize = sizes[sizes.length - 1] || 24;
    const medianSize = sizes[Math.floor(sizes.length / 2)] || 24;

    const items = cleaned.map((it, idx) => {
      // Explicit Bible reference detection
      if (isLikelyBibleRef(it.text) && cleaned.length >= 2) {
        return { role: 'verse', text: it.text };
      }

      // Explicit PPTX placeholder roles
      if (it.phType === 'title' || it.phType === 'ctrTitle') {
        return { role: 'main', text: it.text };
      }
      if (it.phType === 'subTitle') {
        return { role: 'sub', text: it.text };
      }

      // Indented bullet or smaller body text -> Sub-Point
      if (it.lvl >= 1) {
        return { role: 'sub', text: it.text };
      }

      // First item on slide is almost always Main Point unless another item is much bigger
      if (idx === 0 && it.size >= maxSize * 0.88 && !it.hadBullet) {
        return { role: 'main', text: it.text };
      }

      // Numbered / Point header OR clearly larger font size -> Main Point
      if (
        MAIN_PREFIX_RE.test(it.text) ||
        (it.size >= medianSize * 1.18 && it.size >= maxSize * 0.86) ||
        (it.bold && it.size > medianSize * 1.05 && it.text.length < 95)
      ) {
        return { role: 'main', text: it.text };
      }

      return { role: 'sub', text: it.text };
    });

    // Guarantee at least one Main Point (unless purely Scripture quote)
    const hasMain = items.some((x) => x.role === 'main');
    const hasVerse = items.some((x) => x.role === 'verse');
    if (!hasMain && items.length > 0) {
      const firstNonVerse = items.find((x) => x.role !== 'verse');
      if (firstNonVerse) firstNonVerse.role = 'main';
    }

    // Auto-select the best broadcast layout
    let layout = 'points';
    const subCount = items.filter((x) => x.role === 'sub').length;
    const mainCount = items.filter((x) => x.role === 'main').length;

    if (slideIndex === 0 && items.length <= 3 && !hasVerse) {
      layout = 'cover';
    } else if (hasVerse && (items.length <= 2 || (subCount === 0 && items.length <= 3))) {
      layout = 'scripture';
      // Ensure the verse text itself is bright 'main' so it pops!
      for (const it of items) {
        if (it.role === 'sub') it.role = 'main';
      }
    } else if (items.length === 1 && items[0].text.length <= 130) {
      layout = 'statement';
    } else if (mainCount === 1 && subCount === 0) {
      layout = 'statement';
    }

    return {
      id: 'sl-' + Date.now() + '-' + slideIndex + '-' + Math.random().toString(36).slice(2, 6),
      layout,
      kicker: '',
      items,
      notes: '',
    };
  }

  /* ========================================================================
     1. PARSE POWERPOINT (.PPTX) - 100% OFFLINE WITH EXACT SLIDE ORDER
     ======================================================================== */
  async function parsePptxFile(file, onProgress) {
    const report = typeof onProgress === 'function' ? onProgress : () => {};
    report('Opening PowerPoint (.pptx) archive...');
    const buf = await file.arrayBuffer();
    const { entries, readEntry } = parseZipDirectory(buf);
    const parser = new DOMParser();
    const dec = new TextDecoder('utf-8');

    // Determine authoritative slide order from ppt/presentation.xml + rels
    let slidePaths = [];
    const presBytes = await readEntry('ppt/presentation.xml');
    const presRelBytes = await readEntry('ppt/_rels/presentation.xml.rels');
    if (presBytes && presRelBytes) {
      const relMap = new Map();
      const relDoc = parser.parseFromString(dec.decode(presRelBytes), 'application/xml');
      const rels = relDoc.getElementsByTagName('Relationship');
      for (const r of rels) {
        const id = r.getAttribute('Id');
        const target = r.getAttribute('Target') || '';
        if (id && target) {
          const cleanT = target.replace(/^\/+/, '').replace(/^ppt\//, '');
          relMap.set(id, 'ppt/' + cleanT);
        }
      }
      const presDoc = parser.parseFromString(dec.decode(presBytes), 'application/xml');
      const sldIds = presDoc.getElementsByTagNameNS('*', 'sldId');
      for (const node of sldIds) {
        const rId =
          node.getAttribute('r:id') ||
          node.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
        if (rId && relMap.has(rId)) {
          slidePaths.push(relMap.get(rId));
        }
      }
    }

    // Fallback: sort ppt/slides/slideN.xml numerically
    if (slidePaths.length === 0) {
      slidePaths = Array.from(entries.keys())
        .filter((k) => /^ppt\/slides\/slide\d+\.xml$/i.test(k))
        .sort((a, b) => {
          const na = parseInt((a.match(/slide(\d+)/i) || [])[1] || '0', 10);
          const nb = parseInt((b.match(/slide(\d+)/i) || [])[1] || '0', 10);
          return na - nb;
        });
    }

    if (slidePaths.length === 0) {
      throw new Error('No slides found inside this .pptx file.');
    }

    const slides = [];
    for (let i = 0; i < slidePaths.length; i++) {
      report(`Restyling slide ${i + 1} of ${slidePaths.length}...`);
      const xmlBytes = await readEntry(slidePaths[i]);
      if (!xmlBytes) continue;
      const doc = parser.parseFromString(dec.decode(xmlBytes), 'application/xml');
      const rawItems = [];

      // Walk each shape (<p:sp>) so we keep placeholder type (title / subTitle / body)
      const shapes = doc.getElementsByTagNameNS('*', 'sp');
      for (const sp of shapes) {
        const ph = sp.getElementsByTagNameNS('*', 'ph')[0];
        const phType = ph ? (ph.getAttribute('type') || 'body') : '';
        // Skip slide-number / footer / date placeholders
        if (phType === 'sldNum' || phType === 'dt' || phType === 'ftr') continue;

        // Read shape Y position (EMU) for top-to-bottom sorting
        let shapeY = 0;
        const off = sp.getElementsByTagNameNS('*', 'off')[0];
        if (off && off.getAttribute('y')) {
          shapeY = parseInt(off.getAttribute('y'), 10) || 0;
        }

        const paragraphs = sp.getElementsByTagNameNS('*', 'p');
        for (const p of paragraphs) {
          const pPr = p.getElementsByTagNameNS('*', 'pPr')[0];
          const lvl = pPr && pPr.getAttribute('lvl') ? parseInt(pPr.getAttribute('lvl'), 10) : 0;
          const hasBu = Boolean(
            pPr &&
              (pPr.getElementsByTagNameNS('*', 'buChar').length > 0 ||
                pPr.getElementsByTagNameNS('*', 'buAutoNum').length > 0)
          );

          const runs = p.getElementsByTagNameNS('*', 'r');
          let text = '';
          let maxSz = 0;
          let anyBold = false;
          for (const r of runs) {
            const tNode = r.getElementsByTagNameNS('*', 't')[0];
            if (!tNode) continue;
            text += tNode.textContent || '';
            const rPr = r.getElementsByTagNameNS('*', 'rPr')[0];
            if (rPr) {
              const sz = parseInt(rPr.getAttribute('sz') || '0', 10);
              if (sz > maxSz) maxSz = sz / 100;
              if (rPr.getAttribute('b') === '1' || rPr.getAttribute('b') === 'true') anyBold = true;
            }
          }

          // Fallback for field text (<a:fld>) or direct <a:t>
          if (!text.trim()) {
            const tNodes = p.getElementsByTagNameNS('*', 't');
            for (const tn of tNodes) text += tn.textContent || '';
          }

          const cleaned = cleanLine(text);
          if (!cleaned) continue;

          // Estimate default size from placeholder if sz wasn't explicit on run
          let estSize = maxSz;
          if (!estSize) {
            estSize =
              phType === 'title' || phType === 'ctrTitle'
                ? 44
                : phType === 'subTitle'
                ? 26
                : Math.max(18, 28 - lvl * 4);
          }

          rawItems.push({
            text: cleaned,
            size: estSize,
            bold: anyBold || phType === 'title' || phType === 'ctrTitle',
            lvl,
            phType,
            hadBullet: hasBu,
            y: shapeY,
          });
        }
      }

      // Sort by visual top-to-bottom shape order while keeping titles first
      rawItems.sort((a, b) => {
        const aTitle = a.phType === 'title' || a.phType === 'ctrTitle' ? 0 : 1;
        const bTitle = b.phType === 'title' || b.phType === 'ctrTitle' ? 0 : 1;
        if (aTitle !== bTitle) return aTitle - bTitle;
        return a.y - b.y;
      });

      const slideObj = classifySlideItems(rawItems, i, slidePaths.length);
      slides.push(slideObj);
    }

    return {
      sourceName: file.name,
      sourceType: 'pptx',
      slides,
    };
  }

  /* ========================================================================
     2. PARSE PDF (.PDF) - 100% OFFLINE WITH LOCAL PDF.JS + FONT SIZE DETECTION
     ======================================================================== */
  async function parsePdfFile(file, onProgress) {
    const report = typeof onProgress === 'function' ? onProgress : () => {};
    if (!global.pdfjsLib) {
      throw new Error('Offline PDF.js engine failed to load. Check lib/pdf.min.js.');
    }
    global.pdfjsLib.GlobalWorkerOptions.workerSrc = 'lib/pdf.worker.min.js';

    report('Reading PDF presentation offline...');
    const buf = await file.arrayBuffer();
    const pdf = await global.pdfjsLib.getDocument({ data: new Uint8Array(buf) }).promise;
    const total = pdf.numPages;
    const slides = [];

    for (let pageNum = 1; pageNum <= total; pageNum++) {
      report(`Extracting & restyling PDF page ${pageNum} of ${total}...`);
      const page = await pdf.getPage(pageNum);
      const tc = await page.getTextContent();

      // Group text spans into horizontal lines by Y-coordinate
      const lineGroups = [];
      for (const item of tc.items) {
        const str = String(item.str || '');
        if (!str.trim()) continue;
        const tr = item.transform || [1, 0, 0, 1, 0, 0];
        const x = tr[4] || 0;
        const y = tr[5] || 0;
        const fontSize = Math.max(8, Math.hypot(tr[0], tr[1]) || item.height || 18);
        const fontName = String(item.fontName || '').toLowerCase();
        const isBold = fontName.includes('bold') || fontName.includes('black') || fontName.includes('heavy');

        // Find existing line within Y tolerance
        let target = null;
        for (const lg of lineGroups) {
          if (Math.abs(lg.y - y) <= Math.max(fontSize, lg.size) * 0.48) {
            target = lg;
            break;
          }
        }
        if (!target) {
          target = { y, x, size: fontSize, bold: isBold, parts: [] };
          lineGroups.push(target);
        }
        target.parts.push({ x, str });
        target.x = Math.min(target.x, x);
        target.size = Math.max(target.size, fontSize);
        if (isBold) target.bold = true;
      }

      // Sort lines top-to-bottom (PDF Y origin is bottom-left!)
      lineGroups.sort((a, b) => b.y - a.y);

      // Compute minimum X margin to detect indented sub-bullets
      const minX = lineGroups.length ? Math.min(...lineGroups.map((l) => l.x)) : 0;

      // Merge wrapped continuation lines that share the exact same font size & close Y gap
      const rawItems = [];
      for (let idx = 0; idx < lineGroups.length; idx++) {
        const lg = lineGroups[idx];
        lg.parts.sort((a, b) => a.x - b.x);
        const lineText = cleanLine(lg.parts.map((p) => p.str).join(' '));
        if (!lineText) continue;

        const indented = lg.x - minX > lg.size * 1.1;
        const prev = rawItems[rawItems.length - 1];
        const yGap = prev ? prev._pdfY - lg.y : 9999;
        const sameStyle = prev && Math.abs(prev.size - lg.size) < 2.2 && !BULLET_STRIP_RE.test(lineText) && !MAIN_PREFIX_RE.test(lineText);

        // Join tightly wrapped multi-line sentence belonging to same bullet/heading
        if (prev && sameStyle && yGap > 0 && yGap < lg.size * 1.65 && !isLikelyBibleRef(lineText)) {
          prev.text = cleanLine(prev.text + ' ' + lineText);
          prev._pdfY = lg.y;
        } else {
          rawItems.push({
            text: lineText,
            size: lg.size,
            bold: lg.bold,
            lvl: indented ? 1 : 0,
            phType: '',
            hadBullet: BULLET_STRIP_RE.test(lineText),
            y: idx * 100,
            _pdfY: lg.y,
          });
        }
      }

      // Render a lightweight original "Before" thumbnail so the media team can compare!
      let originalThumb = null;
      try {
        const vp = page.getViewport({ scale: 0.45 });
        const tcCanv = document.createElement('canvas');
        tcCanv.width = Math.max(1, Math.round(vp.width));
        tcCanv.height = Math.max(1, Math.round(vp.height));
        const tctx = tcCanv.getContext('2d');
        await page.render({ canvasContext: tctx, viewport: vp }).promise;
        originalThumb = tcCanv.toDataURL('image/jpeg', 0.72);
      } catch {
        originalThumb = null;
      }

      const slideObj = classifySlideItems(rawItems, pageNum - 1, total);
      slideObj.originalThumb = originalThumb;
      slides.push(slideObj);
    }

    return {
      sourceName: file.name,
      sourceType: 'pdf',
      slides,
    };
  }

  /* ========================================================================
     3. SAMPLE "MESSY PREACHER DECK" FOR 1-CLICK LIVE DEMO & TESTING
     ======================================================================== */
  function createSamplePreacherDeck() {
    return {
      sourceName: 'Guest_Speaker_Empowerment1_Unstoppable.pptx',
      sourceType: 'sample',
      slides: [
        {
          id: 'demo-1',
          layout: 'cover',
          kicker: 'EMPOWERMENT SESSION 1 · YOUTH IGNITE 2026',
          items: [
            { role: 'main', text: 'WALKING IN UNSTOPPABLE MOMENTUM' },
            { role: 'sub', text: 'Empowered by the Spirit · Matthew 28:19–20' },
          ],
          notes: 'Opening title slide',
        },
        {
          id: 'demo-2',
          layout: 'scripture',
          kicker: 'KEY SCRIPTURE',
          items: [
            {
              role: 'main',
              text: '“Therefore go and make disciples of all nations, baptizing them in the name of the Father and of the Son and of the Holy Spirit, and surely I am with you always, to the very end of the age.”',
            },
            { role: 'verse', text: 'Matthew 28:19–20 (NIV)' },
          ],
          notes: 'Theme scripture',
        },
        {
          id: 'demo-3',
          layout: 'points',
          kicker: 'POINT 01',
          items: [
            { role: 'main', text: '1. MOMENTUM STARTS WITH SURRENDER' },
            { role: 'sub', text: 'You cannot carry God’s calling while holding on to yesterday’s fears.' },
            { role: 'sub', text: 'Daily obedience in small things unlocks supernatural breakthroughs.' },
            { role: 'sub', text: 'Surrender aligns your direction with God’s compass.' },
          ],
          notes: '',
        },
        {
          id: 'demo-4',
          layout: 'points',
          kicker: 'POINT 02',
          items: [
            { role: 'main', text: '2. STAY ROOTED IN THE WORD & PRAYER' },
            { role: 'sub', text: 'Public fire requires private devotion in the secret place.' },
            { role: 'sub', text: 'Write down what God speaks so you can walk it out after camp.' },
            { role: 'main', text: '3. NEVER WALK ALONE' },
            { role: 'sub', text: 'Community and accountability keep your faith burning strong.' },
          ],
          notes: '',
        },
        {
          id: 'demo-5',
          layout: 'statement',
          kicker: 'CLOSING CHALLENGE',
          items: [
            { role: 'main', text: 'WHEN GOD IS WITH YOU, NOTHING CAN STOP HIS PURPOSE IN YOUR LIFE.' },
            { role: 'sub', text: 'Step out in faith · Youth Ignite 2026' },
          ],
          notes: '',
        },
      ],
    };
  }

  /* ========================================================================
     4. PASTE OUTLINE / .TXT PARSER (Bonus for Messenger/Viber Preacher Notes)
     ======================================================================== */
  function parseTextOutline(rawText, name = 'Pasted_Message_Outline.txt') {
    const blocks = String(rawText || '')
      .replace(/\r\n/g, '\n')
      .split(/\n\s*\n+/)
      .map((b) => b.trim())
      .filter(Boolean);

    const slides = blocks.map((blk, i) => {
      const lines = blk.split('\n').filter((l) => l.trim());
      const rawItems = lines.map((l, idx) => {
        const leadingSpaces = (l.match(/^(\s+)/) || ['', ''])[1].length;
        const hadBullet = BULLET_STRIP_RE.test(l.trim());
        const isMain = idx === 0 && !hadBullet && leadingSpaces < 2;
        return {
          text: l,
          size: isMain ? 40 : 24,
          bold: isMain,
          lvl: leadingSpaces >= 2 || hadBullet ? 1 : 0,
          phType: isMain ? 'title' : 'body',
          hadBullet,
          y: idx * 100,
        };
      });
      return classifySlideItems(rawItems, i, blocks.length);
    });

    return {
      sourceName: name,
      sourceType: 'text',
      slides: slides.length ? slides : createSamplePreacherDeck().slides,
    };
  }

  global.YI_PARSER = {
    parsePptxFile,
    parsePdfFile,
    parseTextOutline,
    createSamplePreacherDeck,
    isLikelyBibleRef,
  };
})(window);
