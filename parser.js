/* ==========================================================================
   YOUTH IGNITE 2026 - EVENT SLIDE RESTYLER
   100% Offline PPTX + DOCX (OpenXML ZIP) + PDF (PDF.js) + Text Deck Parser
   Automatically detects Main Points, Sub-Points, and Scripture References
   & sorts Word (.docx) message notes into multiple camp-styled slides
   ========================================================================== */

'use strict';

(function (global) {
  // Regex for detecting Bible book + chapter:verse references
  const BIBLE_REF_RE =
    /\b(?:(?:1st|2nd|3rd|1|2|3|I{1,3})\s*)?(?:Genesis|Gen|Exodus|Exod?|Leviticus|Lev|Numbers|Num|Deuteronomy|Deut|Joshua|Josh|Judges|Judg|Ruth|Samuel|Sam|Kings|Kgs|Chronicles|Chron|Ezra|Nehemiah|Neh|Esther|Esth|Job|Psalms?|Ps|Proverbs|Prov|Ecclesiastes|Eccl|Song of Solomon|Song of Songs|Isaiah|Isa|Jeremiah|Jer|Lamentations|Lam|Ezekiel|Ezek|Daniel|Dan|Hosea|Joel|Amos|Obadiah|Jonah|Micah|Nahum|Habakkuk|Zephaniah|Haggai|Zechariah|Zech|Malachi|Mal|Matthew|Matt|Mt|Mark|Mk|Luke|Lk|John|Jn|Acts|Romans|Rom|Corinthians|Cor|Galatians|Gal|Ephesians|Eph|Philippians|Phil|Colossians|Col|Thessalonians|Thess|Timothy|Tim|Titus|Philemon|Phlm|Hebrews|Heb|James|Jas|Peter|Pet|Jude|Revelation|Rev)\.?\s+\d{1,3}\s*:\s*\d{1,3}(?:\s*(?:[-–—]|,)\s*\d{1,3})*(?:\s*(?:\([A-Za-z0-9]{2,8}\)|(?:NIV|ESV|NLT|NKJV|KJV|NASB|CSB|AMP|MSG|TLB|RSV|NRSV|ASND|MBB|RTPV05)\b))?/i;

  const MAIN_PREFIX_RE =
    /^(?:main\s*point\s*#?\s*\d+|point\s*#?\s*\d+|part\s*#?\s*\d+|step\s*#?\s*\d+|principle\s*#?\s*\d+|truth\s*#?\s*\d+|key\s*#?\s*\d+|lesson\s*#?\s*\d+|session\s*#?\s*\d+|empowerment\s*#?\s*\d+|\d{1,2}[\.\)]\s+|[IVX]{1,4}[\.\)]\s+)/i;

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
      throw new Error('Browser does not support DecompressionStream for Office (.pptx/.docx) extraction.');
    }
    const ds = new DecompressionStream('deflate-raw');
    const outPromise = new Response(ds.readable).arrayBuffer();
    const writer = ds.writable.getWriter();
    writer.write(u8);
    writer.close();
    const out = await outPromise;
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
    if (eocd < 0) throw new Error('Not a valid Office (.pptx / .docx) ZIP archive.');

    const totalEntries = dv.getUint16(eocd + 10, true);
    const cdOffset = dv.getUint32(eocd + 16, true);
    const entries = new Map();
    const entriesLower = new Map();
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
      const name = dec.decode(bytes.subarray(p + 46, p + 46 + nameLen)).replace(/\\/g, '/').replace(/^\.\//, '');
      const meta = { name, method, compSize, localOff };
      entries.set(name, meta);
      entriesLower.set(name.toLowerCase(), meta);
      p += 46 + nameLen + extraLen + commentLen;
    }

    async function readEntry(name) {
      const norm = String(name || '').replace(/\\/g, '/').replace(/^\/+/, '').replace(/^\.\//, '');
      const e = entries.get(norm) || entriesLower.get(norm.toLowerCase());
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

  /* ========================================================================
     5. PARSE WORD (.DOCX) - 100% OFFLINE + SMART CAMP MULTI-SLIDE SORTER
     Reads headings, numbering, bullets, scriptures, quotes & prose from
     word/document.xml and sorts them into balanced camp-look slides!
     ======================================================================== */
  const DOCX_SECTION_LABEL_RE =
    /^(?:introduction|intro|opening|welcome|overview|background|context|main\s+idea|big\s+idea|key\s+truth|core\s+truth|theme|application|practical\s+application|takeaway|takeaways|reflection|discussion|small\s+group|questions|challenge|closing\s+challenge|closing|conclusion|summary|prayer|altar\s+call|response|declaration|action\s+step|action\s+steps|call\s+to\s+action)\b/i;

  const DOCX_DIVIDER_RE = /^[-_=*•✦─—~·]{3,}$/;

  function makeSlideId(prefix, idx) {
    return (
      prefix +
      '-' +
      Date.now() +
      '-' +
      idx +
      '-' +
      Math.random().toString(36).slice(2, 6)
    );
  }

  function docxAttr(node, localName) {
    if (!node || !node.attributes) return null;
    for (let i = 0; i < node.attributes.length; i++) {
      const a = node.attributes[i];
      if (a.localName === localName || a.name === 'w:' + localName || a.name === localName) {
        return a.value;
      }
    }
    return null;
  }

  function docxChild(node, localName) {
    if (!node || !node.childNodes) return null;
    for (let i = 0; i < node.childNodes.length; i++) {
      const ch = node.childNodes[i];
      if (ch.nodeType === 1 && ch.localName === localName) return ch;
    }
    return null;
  }

  function docxToggleOn(el) {
    if (!el) return null;
    const val = docxAttr(el, 'val');
    if (val === '0' || val === 'false' || val === 'off' || val === 'none') return false;
    return true;
  }

  function parseDocxStyles(stylesXmlBytes, parser, dec) {
    const rawMap = new Map();
    let docDefaultSize = 11;
    if (!stylesXmlBytes) return { styles: rawMap, docDefaultSize };

    const doc = parser.parseFromString(dec.decode(stylesXmlBytes), 'application/xml');
    const docDef = doc.getElementsByTagNameNS('*', 'docDefaults')[0];
    if (docDef) {
      const szEl = docDef.getElementsByTagNameNS('*', 'sz')[0];
      const szVal = szEl ? parseInt(docxAttr(szEl, 'val') || '0', 10) : 0;
      if (szVal > 0) docDefaultSize = szVal / 2;
    }

    const styleNodes = doc.getElementsByTagNameNS('*', 'style');
    for (const st of styleNodes) {
      const type = docxAttr(st, 'type') || '';
      if (type && type !== 'paragraph' && type !== 'character') continue;
      const styleId = docxAttr(st, 'styleId') || '';
      if (!styleId) continue;

      const nameEl = docxChild(st, 'name');
      const name = (nameEl && docxAttr(nameEl, 'val')) || styleId;
      const basedOnEl = docxChild(st, 'basedOn');
      const basedOn = (basedOnEl && docxAttr(basedOnEl, 'val')) || '';

      const pPr = docxChild(st, 'pPr');
      const rPr = docxChild(st, 'rPr');

      let outlineLvl = null;
      let jc = '';
      let numId = '';
      let ilvl = null;
      let indentTwips = 0;
      if (pPr) {
        const olEl = docxChild(pPr, 'outlineLvl');
        if (olEl) {
          const ov = parseInt(docxAttr(olEl, 'val') || '', 10);
          if (!Number.isNaN(ov)) outlineLvl = ov;
        }
        const jcEl = docxChild(pPr, 'jc');
        if (jcEl) jc = (docxAttr(jcEl, 'val') || '').toLowerCase();
        const numPr = docxChild(pPr, 'numPr');
        if (numPr) {
          const nIdEl = docxChild(numPr, 'numId');
          const ilEl = docxChild(numPr, 'ilvl');
          if (nIdEl) numId = docxAttr(nIdEl, 'val') || '';
          if (ilEl) {
            const iv = parseInt(docxAttr(ilEl, 'val') || '0', 10);
            if (!Number.isNaN(iv)) ilvl = iv;
          }
        }
        const indEl = docxChild(pPr, 'ind');
        if (indEl) {
          indentTwips = parseInt(docxAttr(indEl, 'left') || docxAttr(indEl, 'start') || '0', 10) || 0;
        }
      }

      let size = null;
      let bold = null;
      let italic = null;
      let caps = null;
      if (rPr) {
        const szEl = docxChild(rPr, 'sz');
        if (szEl) {
          const sv = parseInt(docxAttr(szEl, 'val') || '0', 10);
          if (sv > 0) size = sv / 2;
        }
        const bEl = docxChild(rPr, 'b');
        if (bEl) bold = docxToggleOn(bEl);
        const iEl = docxChild(rPr, 'i');
        if (iEl) italic = docxToggleOn(iEl);
        const cEl = docxChild(rPr, 'caps');
        if (cEl) caps = docxToggleOn(cEl);
      }

      rawMap.set(styleId, {
        styleId,
        name,
        basedOn,
        outlineLvl,
        jc,
        numId,
        ilvl,
        indentTwips,
        size,
        bold,
        italic,
        caps,
      });
    }

    // Resolve inheritance chain (with cycle guard)
    const resolved = new Map();
    function resolveOne(id, seen) {
      if (resolved.has(id)) return resolved.get(id);
      const raw = rawMap.get(id);
      if (!raw) return null;
      if (seen.has(id)) return raw;
      seen.add(id);
      const parent = raw.basedOn ? resolveOne(raw.basedOn, seen) : null;
      const merged = {
        styleId: raw.styleId,
        name: raw.name,
        outlineLvl: raw.outlineLvl !== null ? raw.outlineLvl : parent ? parent.outlineLvl : null,
        jc: raw.jc || (parent ? parent.jc : ''),
        numId: raw.numId || (parent ? parent.numId : ''),
        ilvl: raw.ilvl !== null ? raw.ilvl : parent ? parent.ilvl : null,
        indentTwips: raw.indentTwips || (parent ? parent.indentTwips : 0),
        size: raw.size !== null ? raw.size : parent ? parent.size : null,
        bold: raw.bold !== null ? raw.bold : parent ? parent.bold : false,
        italic: raw.italic !== null ? raw.italic : parent ? parent.italic : false,
        caps: raw.caps !== null ? raw.caps : parent ? parent.caps : false,
      };
      // Classify semantic styleKind
      const nm = (merged.name + ' ' + merged.styleId).toLowerCase();
      let kind = 'normal';
      if (/\btitle\b/.test(nm) && !/\bsub/.test(nm)) kind = 'title';
      else if (/\bsubtitle\b/.test(nm)) kind = 'subtitle';
      else if (merged.outlineLvl === 0 || /\bheading\s*1\b|\bh1\b/.test(nm)) kind = 'heading1';
      else if (merged.outlineLvl === 1 || /\bheading\s*2\b|\bh2\b/.test(nm)) kind = 'heading2';
      else if (
        (merged.outlineLvl !== null && merged.outlineLvl >= 2 && merged.outlineLvl <= 5) ||
        /\bheading\s*[3-6]\b|\bh[3-6]\b/.test(nm)
      ) {
        kind = 'heading3';
      } else if (/\bquote\b|\bcallout\b|\bintense\s*quote\b/.test(nm)) kind = 'quote';
      else if (/\blist\b/.test(nm)) kind = 'list';
      merged.kind = kind;
      resolved.set(id, merged);
      return merged;
    }

    for (const id of rawMap.keys()) resolveOne(id, new Set());
    return { styles: resolved, docDefaultSize };
  }

  function parseDocxNumbering(numXmlBytes, parser, dec) {
    const numToAbstract = new Map();
    const abstractLevels = new Map(); // key: `${abstractId}:${ilvl}` -> { fmt, lvlText }
    if (!numXmlBytes) return { getListFmt: () => null };

    const doc = parser.parseFromString(dec.decode(numXmlBytes), 'application/xml');
    const abstracts = doc.getElementsByTagNameNS('*', 'abstractNum');
    for (const abs of abstracts) {
      const absId = docxAttr(abs, 'abstractNumId');
      if (!absId) continue;
      const lvls = abs.getElementsByTagNameNS('*', 'lvl');
      for (const lvl of lvls) {
        const ilvl = docxAttr(lvl, 'ilvl') || '0';
        const fmtEl = docxChild(lvl, 'numFmt');
        const txtEl = docxChild(lvl, 'lvlText');
        const fmt = (fmtEl && docxAttr(fmtEl, 'val')) || 'bullet';
        const lvlText = (txtEl && docxAttr(txtEl, 'val')) || '';
        abstractLevels.set(`${absId}:${ilvl}`, { fmt: fmt.toLowerCase(), lvlText });
      }
    }

    const nums = doc.getElementsByTagNameNS('*', 'num');
    for (const n of nums) {
      const numId = docxAttr(n, 'numId');
      const absRef = docxChild(n, 'abstractNumId');
      const absId = absRef && docxAttr(absRef, 'val');
      if (numId && absId) numToAbstract.set(numId, absId);
    }

    return {
      getListFmt(numId, ilvl) {
        if (!numId || numId === '0') return null;
        const absId = numToAbstract.get(String(numId));
        if (!absId) return 'bullet';
        const info = abstractLevels.get(`${absId}:${ilvl || 0}`);
        return info ? info.fmt : 'bullet';
      },
    };
  }

  function splitInlineScripture(text) {
    const t = cleanLine(text);
    const m = t.match(BIBLE_REF_RE);
    if (!m) return null;
    const refRaw = cleanLine(m[0]);
    const idx = m.index || 0;
    const before = cleanLine(t.slice(0, idx)).replace(/^[\s\-–—:|(]+|[\s\-–—:|(]+$/g, '');
    const after = cleanLine(t.slice(idx + m[0].length)).replace(/^[\s\-–—:|)]+|[\s\-–—:|)]+$/g, '');

    // Pure standalone reference
    if (!before && !after) {
      return { standalone: true, verseRef: refRaw, verseText: '' };
    }
    // Reference at start followed by verse text: "Matthew 28:19-20 — Therefore go..."
    if (!before && after.length >= 24) {
      return { standalone: false, verseRef: refRaw, verseText: after };
    }
    // Verse text followed by reference at end: "For God so loved... — John 3:16 (NIV)"
    if (before.length >= 24 && after.length <= 16) {
      const fullRef = after && /^\(?[A-Za-z0-9]{2,8}\)?$/.test(after) ? `${refRaw} ${after}` : refRaw;
      return { standalone: false, verseRef: cleanLine(fullRef), verseText: before };
    }
    // Short prefix like "Key Scripture: Matthew 28:19-20"
    if (before.length <= 28 && !after && /^(?:key\s+)?(?:scripture|verse|text|bible|reading|passage|theme\s+verse)\b/i.test(before)) {
      return { standalone: true, verseRef: refRaw, verseText: '', label: before };
    }
    return null;
  }

  function splitIntoSentences(text) {
    const t = cleanLine(text);
    if (!t) return [];
    // Protect common abbreviations and Bible book abbreviations from false sentence splits
    const protectedText = t
      .replace(
        /\b(Dr|Mr|Mrs|Ms|Rev|Ps|Gen|Exod?|Lev|Num|Deut|Josh|Judg|Sam|Kgs|Chron|Neh|Esth|Prov|Eccl|Isa|Jer|Lam|Ezek|Dan|Zech|Mal|Matt|Mt|Mk|Lk|Jn|Rom|Cor|Gal|Eph|Phil|Col|Thess|Tim|Phlm|Heb|Jas|Pet|St|Jr|Sr|vs|etc|e\.g|i\.e)\./gi,
        '$1\u0001'
      )
      .replace(/(\d)\.(\d)/g, '$1\u0001$2');

    const rawParts = protectedText
      .split(/(?<=[.!?]["”’')\]]?)\s+(?=[A-Z0-9“"‘'(\[])/)
      .map((s) => cleanLine(s.replace(/\u0001/g, '.')))
      .filter(Boolean);

    return rawParts.length ? rawParts : [t];
  }

  function chunkLongText(text, maxChars) {
    const t = cleanLine(text);
    if (t.length <= maxChars) return [t];

    const sentences = splitIntoSentences(t);
    const chunks = [];
    let cur = '';

    for (const s of sentences) {
      if (s.length > maxChars) {
        if (cur) {
          chunks.push(cur);
          cur = '';
        }
        // Split very long single sentence at semicolons/em-dashes/commas or word boundaries
        const clauses = s.split(/(?<=[;—–])\s+|(?<=,)\s+(?=.{35,})/);
        let cBuf = '';
        for (const cl of clauses) {
          if (cl.length > maxChars) {
            if (cBuf) {
              chunks.push(cBuf);
              cBuf = '';
            }
            const words = cl.split(/\s+/);
            let wBuf = '';
            for (const w of words) {
              if (wBuf && wBuf.length + 1 + w.length > maxChars) {
                chunks.push(wBuf);
                wBuf = w;
              } else {
                wBuf = wBuf ? wBuf + ' ' + w : w;
              }
            }
            if (wBuf) cBuf = wBuf;
          } else if (cBuf && cBuf.length + 1 + cl.length > maxChars) {
            chunks.push(cBuf);
            cBuf = cl;
          } else {
            cBuf = cBuf ? cBuf + ' ' + cl : cl;
          }
        }
        if (cBuf) chunks.push(cBuf);
      } else if (cur && cur.length + 1 + s.length > maxChars) {
        chunks.push(cur);
        cur = s;
      } else {
        cur = cur ? cur + ' ' + s : s;
      }
    }
    if (cur) chunks.push(cur);
    return chunks.length ? chunks : [t];
  }

  function deriveCampKicker(headingText, pointCounter) {
    const t = cleanLine(headingText);
    const pointM = t.match(/^(point|part|step|principle|truth|key|lesson|session|empowerment)\s*#?\s*(\d{1,2})\b/i);
    if (pointM) {
      return `${pointM[1].toUpperCase()} ${String(pointM[2]).padStart(2, '0')}`;
    }
    const numM = t.match(/^(\d{1,2})[\.\)]\s+/);
    if (numM) {
      return `POINT ${String(numM[1]).padStart(2, '0')}`;
    }
    const romM = t.match(/^([IVX]{1,4})[\.\)]\s+/);
    if (romM) {
      return `PART ${romM[1].toUpperCase()}`;
    }
    const secM = t.match(DOCX_SECTION_LABEL_RE);
    if (secM) {
      return secM[0].toUpperCase();
    }
    if (pointCounter > 0) {
      return `POINT ${String(pointCounter).padStart(2, '0')}`;
    }
    return '';
  }

  function isQuotedText(text) {
    const t = cleanLine(text);
    return (
      (t.startsWith('“') && t.endsWith('”')) ||
      (t.startsWith('"') && t.endsWith('"')) ||
      (t.startsWith('‘') && t.endsWith('’'))
    );
  }

  function extractDocxParagraphLines(pNode, stylesMap, numbering, docDefaultSize) {
    const pPr = docxChild(pNode, 'pPr');
    let styleId = '';
    let jc = '';
    let numId = '';
    let ilvl = 0;
    let hasNumPr = false;
    let indentTwips = 0;
    let pageBreakBefore = false;
    let hasSectPr = false;
    let hasBottomRule = false;

    if (pPr) {
      const pStyleEl = docxChild(pPr, 'pStyle');
      if (pStyleEl) styleId = docxAttr(pStyleEl, 'val') || '';
      const jcEl = docxChild(pPr, 'jc');
      if (jcEl) jc = (docxAttr(jcEl, 'val') || '').toLowerCase();
      const numPr = docxChild(pPr, 'numPr');
      if (numPr) {
        const nIdEl = docxChild(numPr, 'numId');
        const ilEl = docxChild(numPr, 'ilvl');
        if (nIdEl) numId = docxAttr(nIdEl, 'val') || '';
        if (ilEl) ilvl = parseInt(docxAttr(ilEl, 'val') || '0', 10) || 0;
        if (numId && numId !== '0') hasNumPr = true;
      }
      const indEl = docxChild(pPr, 'ind');
      if (indEl) {
        indentTwips = parseInt(docxAttr(indEl, 'left') || docxAttr(indEl, 'start') || '0', 10) || 0;
      }
      const pbEl = docxChild(pPr, 'pageBreakBefore');
      if (pbEl && docxToggleOn(pbEl) !== false) pageBreakBefore = true;
      if (docxChild(pPr, 'sectPr')) hasSectPr = true;
      const pBdr = docxChild(pPr, 'pBdr');
      if (pBdr) {
        const bot = docxChild(pBdr, 'bottom');
        if (bot) {
          const bv = (docxAttr(bot, 'val') || '').toLowerCase();
          if (bv && bv !== 'none' && bv !== 'nil') hasBottomRule = true;
        }
      }
    }

    const st = stylesMap.get(styleId) || null;
    if (!jc && st && st.jc) jc = st.jc;
    if (!hasNumPr && st && st.numId && st.numId !== '0') {
      numId = st.numId;
      ilvl = st.ilvl || 0;
      hasNumPr = true;
    }
    if (!indentTwips && st && st.indentTwips) indentTwips = st.indentTwips;

    const baseSize = (st && st.size) || docDefaultSize || 11;
    const baseBold = Boolean(st && st.bold);
    const baseItalic = Boolean(st && st.italic);
    const baseCaps = Boolean(st && st.caps);
    const styleKind = (st && st.kind) || 'normal';
    const listFmt = hasNumPr ? numbering.getListFmt(numId, ilvl) : null;

    // Collect logical lines inside this paragraph (respecting <w:br/> and <w:br w:type="page"/>)
    const segments = [];
    let cur = { text: '', charTotal: 0, boldChars: 0, italicChars: 0, capsChars: 0, sizeWeighted: 0 };

    function flushLine() {
      const text = cleanLine(cur.text);
      if (text) {
        const denom = Math.max(1, cur.charTotal);
        segments.push({
          type: 'line',
          text,
          styleKind,
          fontSize: cur.sizeWeighted > 0 ? cur.sizeWeighted / denom : baseSize,
          bold: cur.boldChars / denom >= 0.65,
          italic: cur.italicChars / denom >= 0.7,
          allCaps: cur.capsChars / denom >= 0.8 || (text.length >= 4 && text === text.toUpperCase() && /[A-Z]/.test(text)),
          centered: jc === 'center',
          isList: hasNumPr || styleKind === 'list',
          numId: hasNumPr ? String(numId) : '',
          listFmt,
          ilvl,
          indentTwips,
        });
      }
      cur = { text: '', charTotal: 0, boldChars: 0, italicChars: 0, capsChars: 0, sizeWeighted: 0 };
    }

    function walkRun(rNode) {
      const rPr = docxChild(rNode, 'rPr');
      let rSize = baseSize;
      let rBold = baseBold;
      let rItalic = baseItalic;
      let rCaps = baseCaps;
      if (rPr) {
        const szEl = docxChild(rPr, 'sz');
        if (szEl) {
          const sv = parseInt(docxAttr(szEl, 'val') || '0', 10);
          if (sv > 0) rSize = sv / 2;
        }
        const bEl = docxChild(rPr, 'b');
        if (bEl) rBold = docxToggleOn(bEl);
        const iEl = docxChild(rPr, 'i');
        if (iEl) rItalic = docxToggleOn(iEl);
        const cEl = docxChild(rPr, 'caps');
        if (cEl) rCaps = docxToggleOn(cEl);
      }

      for (let i = 0; i < rNode.childNodes.length; i++) {
        const ch = rNode.childNodes[i];
        if (ch.nodeType !== 1) continue;
        const ln = ch.localName;
        if (ln === 't') {
          const txt = ch.textContent || '';
          if (txt) {
            cur.text += txt;
            const visibleLen = txt.replace(/\s+/g, '').length;
            if (visibleLen > 0) {
              cur.charTotal += visibleLen;
              cur.sizeWeighted += rSize * visibleLen;
              if (rBold) cur.boldChars += visibleLen;
              if (rItalic) cur.italicChars += visibleLen;
              if (rCaps) cur.capsChars += visibleLen;
            }
          }
        } else if (ln === 'tab') {
          cur.text += ' ';
        } else if (ln === 'br') {
          const bType = (docxAttr(ch, 'type') || '').toLowerCase();
          flushLine();
          if (bType === 'page') segments.push({ type: 'break' });
        } else if (ln === 'cr') {
          flushLine();
        }
      }
    }

    function walkInline(parent) {
      for (let i = 0; i < parent.childNodes.length; i++) {
        const ch = parent.childNodes[i];
        if (ch.nodeType !== 1) continue;
        const ln = ch.localName;
        if (ln === 'r') {
          walkRun(ch);
        } else if (ln === 'hyperlink' || ln === 'ins' || ln === 'smartTag' || ln === 'sdt' || ln === 'sdtContent' || ln === 'fldSimple') {
          walkInline(ch);
        }
        // Skip <w:del>, <w:pPr>, <w:bookmarkStart>, <w:bookmarkEnd>, <w:proofErr>, <w:commentRangeStart>
      }
    }

    if (pageBreakBefore) segments.push({ type: 'break' });
    walkInline(pNode);
    flushLine();

    // Empty paragraph with bottom border rule -> slide divider
    if (segments.length === 0 && hasBottomRule) {
      segments.push({ type: 'break' });
    }
    if (hasSectPr) {
      segments.push({ type: 'break' });
    }
    return segments;
  }

  function extractDocxBodyBlocks(bodyNode, stylesMap, numbering, docDefaultSize) {
    const out = [];

    function walkContainer(container) {
      for (let i = 0; i < container.childNodes.length; i++) {
        const ch = container.childNodes[i];
        if (ch.nodeType !== 1) continue;
        const ln = ch.localName;
        if (ln === 'p') {
          const segs = extractDocxParagraphLines(ch, stylesMap, numbering, docDefaultSize);
          for (const s of segs) out.push(s);
        } else if (ln === 'tbl') {
          // Extract table rows cleanly in reading order
          const rows = [];
          for (let r = 0; r < ch.childNodes.length; r++) {
            const tr = ch.childNodes[r];
            if (tr.nodeType !== 1 || tr.localName !== 'tr') continue;
            const cells = [];
            for (let c = 0; c < tr.childNodes.length; c++) {
              const tc = tr.childNodes[c];
              if (tc.nodeType !== 1 || tc.localName !== 'tc') continue;
              const cellTexts = [];
              const ps = tc.getElementsByTagNameNS('*', 'p');
              for (const p of ps) {
                const segs = extractDocxParagraphLines(p, stylesMap, numbering, docDefaultSize);
                for (const s of segs) {
                  if (s.type === 'line' && s.text) cellTexts.push(s.text);
                }
              }
              const joined = cleanLine(cellTexts.join(' · '));
              if (joined) cells.push(joined);
            }
            if (cells.length) rows.push(cells);
          }
          if (rows.length) {
            out.push({ type: 'break' });
            rows.forEach((cells, rIdx) => {
              const rowText = cells.length >= 2 ? `${cells[0]} — ${cells.slice(1).join(' · ')}` : cells[0];
              out.push({
                type: 'line',
                text: rowText,
                styleKind: rIdx === 0 && rows.length > 1 ? 'heading2' : 'list',
                fontSize: rIdx === 0 && rows.length > 1 ? docDefaultSize + 3 : docDefaultSize,
                bold: rIdx === 0 && rows.length > 1,
                italic: false,
                allCaps: false,
                centered: false,
                isList: rIdx > 0,
                listFmt: 'bullet',
                ilvl: rIdx > 0 ? 1 : 0,
                indentTwips: 0,
              });
            });
            out.push({ type: 'break' });
          }
        } else if (ln === 'sdt') {
          const content = docxChild(ch, 'sdtContent');
          if (content) walkContainer(content);
        } else if (ln === 'sdtContent') {
          walkContainer(ch);
        }
      }
    }

    walkContainer(bodyNode);
    return out;
  }

  function sortDocxBlocksIntoCampSlides(rawBlocks, fileName) {
    // 1. Compute document body font size (median of regular lines)
    const sizeSamples = rawBlocks
      .filter((b) => b.type === 'line' && b.text && !DOCX_DIVIDER_RE.test(b.text))
      .map((b) => b.fontSize || 11)
      .sort((a, b) => a - b);
    const bodySize = sizeSamples.length ? sizeSamples[Math.floor(sizeSamples.length * 0.45)] : 11;

    // 2. Semantic token pass
    const tokens = [];
    let seenFirstLine = false;
    let justSawTitle = false;
    const autoListCounters = new Map(); // Tracks Word/Google Docs auto-numbering per numId

    function formatAutoNumPrefix(fmt, n) {
      if (fmt === 'upperroman') {
        const vals = [[10,'X'],[9,'IX'],[5,'V'],[4,'IV'],[1,'I']];
        let rem = n, out = '';
        for (const [v, s] of vals) { while (rem >= v) { out += s; rem -= v; } }
        return (out || String(n)) + '. ';
      }
      if (fmt === 'upperletter') {
        return String.fromCharCode(64 + ((n - 1) % 26) + 1) + '. ';
      }
      return n + '. ';
    }

    for (const blk of rawBlocks) {
      if (blk.type === 'break') {
        tokens.push({ kind: 'break' });
        justSawTitle = false;
        continue;
      }
      const rawText = cleanLine(blk.text);
      if (!rawText || isSlideNumberNoise(rawText)) continue;
      if (DOCX_DIVIDER_RE.test(rawText)) {
        tokens.push({ kind: 'break' });
        justSawTitle = false;
        continue;
      }

      const hadManualBullet = BULLET_STRIP_RE.test(rawText);
      let text = stripBullet(rawText);
      if (!text) continue;

      const isBulletFmt = blk.isList && (blk.listFmt === 'bullet' || blk.ilvl >= 1);
      const isTopNumberedList =
        blk.isList &&
        blk.ilvl === 0 &&
        /^(decimal|upperroman|upperletter|ordinal)$/.test(blk.listFmt || '');
      // Word & Google Docs apply left indent (e.g. 720 twips) even to level-0 numbered lists,
      // so do NOT treat top-level numbered main points as indented sub-bullets!
      const isIndented = !isTopNumberedList && ((blk.indentTwips || 0) >= 360 || blk.ilvl >= 1);
      const isLarger = (blk.fontSize || bodySize) >= bodySize * 1.18;
      const isMuchLarger = (blk.fontSize || bodySize) >= bodySize * 1.32;

      // Check inline or standalone Bible scripture first
      const sc = splitInlineScripture(text);
      if (sc && !sc.standalone && sc.verseText.length >= 24) {
        tokens.push({
          kind: 'scripture',
          verseText: sc.verseText,
          verseRef: sc.verseRef,
        });
        seenFirstLine = true;
        justSawTitle = false;
        continue;
      }
      if ((sc && sc.standalone) || isLikelyBibleRef(text)) {
        tokens.push({
          kind: 'verse_ref',
          text: sc && sc.verseRef ? sc.verseRef : text,
          label: (sc && sc.label) || '',
        });
        seenFirstLine = true;
        justSawTitle = false;
        continue;
      }

      // Opening Title detection
      if (
        !seenFirstLine &&
        (blk.styleKind === 'title' ||
          blk.styleKind === 'heading1' ||
          (text.length <= 105 && (isLarger || blk.bold || blk.centered || blk.allCaps)) ||
          (text.length <= 75 && !hadManualBullet && !isBulletFmt && !/[.?!]$/.test(text)))
      ) {
        tokens.push({ kind: 'title', text, raw: blk });
        seenFirstLine = true;
        justSawTitle = true;
        continue;
      }

      // Opening Subtitle / Speaker / Camp Session line right after Title
      if (
        justSawTitle &&
        (blk.styleKind === 'subtitle' ||
          (!hadManualBullet &&
            !isBulletFmt &&
            !isTopNumberedList &&
            !MAIN_PREFIX_RE.test(text) &&
            !DOCX_SECTION_LABEL_RE.test(text) &&
            blk.styleKind === 'normal' &&
            text.length <= 105 &&
            (blk.centered || blk.italic || text.length <= 72)))
      ) {
        tokens.push({ kind: 'subtitle', text, raw: blk });
        continue;
      }

      seenFirstLine = true;
      justSawTitle = false;

      // Explicit Title / Heading styles
      if (blk.styleKind === 'title' || blk.styleKind === 'heading1') {
        tokens.push({ kind: 'heading', level: 1, text, raw: blk });
        continue;
      }
      if (blk.styleKind === 'heading2' || blk.styleKind === 'heading3') {
        tokens.push({ kind: 'heading', level: blk.styleKind === 'heading2' ? 2 : 3, text, raw: blk });
        continue;
      }

      // Top-level Word/Google Docs auto-numbered main points (e.g. 1., 2., I., A.)
      // Checked BEFORE isIndented because Word sets w:ind on numbered lists!
      if (isTopNumberedList && text.length <= 145) {
        const key = blk.numId || 'default';
        const nextN = (autoListCounters.get(key) || 0) + 1;
        autoListCounters.set(key, nextN);
        if (!MAIN_PREFIX_RE.test(text) && !/^[A-Z][\.\)]\s+/.test(text)) {
          text = formatAutoNumPrefix(blk.listFmt, nextN) + text;
        }
        tokens.push({ kind: 'heading', level: 2, text, raw: blk });
        continue;
      }

      // Explicit bullets / indented list items -> sub-point
      if (hadManualBullet || isBulletFmt || isIndented) {
        tokens.push({ kind: 'bullet', text, raw: blk });
        continue;
      }

      // Visual or structural Main Point Heading detection
      const endsLikeLongSentence = /[.?!]$/.test(text) && text.length > 88;
      if (
        (MAIN_PREFIX_RE.test(text) && text.length <= 140) ||
        (DOCX_SECTION_LABEL_RE.test(text) && text.length <= 95) ||
        (isMuchLarger && text.length <= 130) ||
        (isLarger && blk.bold && text.length <= 130) ||
        (blk.bold && !endsLikeLongSentence && text.length <= 105) ||
        (blk.allCaps && text.length >= 4 && text.length <= 95)
      ) {
        tokens.push({ kind: 'heading', level: isMuchLarger ? 1 : 2, text, raw: blk });
        continue;
      }

      // Quote / Callout detection
      if (blk.styleKind === 'quote' || isQuotedText(text) || (blk.italic && blk.centered && text.length <= 220)) {
        tokens.push({ kind: 'quote', text, raw: blk });
        continue;
      }

      tokens.push({ kind: 'prose', text, raw: blk });
    }

    // 3. Pair adjacent verse_ref + verse body paragraphs into unified 'scripture' tokens
    const paired = [];
    for (let i = 0; i < tokens.length; i++) {
      const cur = tokens[i];
      if (cur.kind === 'verse_ref') {
        // Case A: Followed by verse text (quote or prose, possibly multi-verse lines)
        const next = tokens[i + 1];
        if (next && (next.kind === 'quote' || next.kind === 'prose')) {
          const verseParts = [next.text];
          let j = i + 2;
          // Absorb consecutive verse-numbered or quoted lines right after
          while (
            j < tokens.length &&
            (tokens[j].kind === 'quote' ||
              (tokens[j].kind === 'prose' && (/^\d{1,3}\s+/.test(tokens[j].text) || isQuotedText(tokens[j].text))))
          ) {
            verseParts.push(tokens[j].text);
            j++;
          }
          paired.push({
            kind: 'scripture',
            verseRef: cur.text,
            verseText: verseParts.join(' '),
            kicker: cur.label ? cur.label.toUpperCase() : 'KEY SCRIPTURE',
          });
          i = j - 1;
          continue;
        }
        // Case B: Preceded by a quote OR unquoted verse paragraph on the immediately prior slot
        const prev = paired[paired.length - 1];
        if (prev && (prev.kind === 'quote' || (prev.kind === 'prose' && prev.text.length >= 24 && prev.text.length <= 650))) {
          paired[paired.length - 1] = {
            kind: 'scripture',
            verseRef: cur.text,
            verseText: prev.text,
            kicker: cur.label ? cur.label.toUpperCase() : 'KEY SCRIPTURE',
          };
          continue;
        }
      }
      paired.push(cur);
    }

    // 4. Build balanced, camp-styled slides!
    const slides = [];
    const cleanDocTitle = cleanLine(
      String(fileName || 'Camp Message')
        .replace(/\.docx$/i, '')
        .replace(/[_-]+/g, ' ')
    );

    function pushSlide(layout, kicker, items) {
      if (!items || !items.length) return;
      slides.push({
        id: makeSlideId('docx', slides.length),
        layout,
        kicker: kicker || '',
        items,
        notes: '',
      });
    }

    function pushScriptureSlides(verseText, verseRef, baseKicker) {
      const chunks = chunkLongText(verseText, 300);
      chunks.forEach((chunk, idx) => {
        const kicker =
          chunks.length > 1
            ? `${baseKicker || 'KEY SCRIPTURE'} (${idx + 1}/${chunks.length})`
            : baseKicker || 'KEY SCRIPTURE';
        pushSlide('scripture', kicker, [
          { role: 'main', text: chunk },
          { role: 'verse', text: verseRef },
        ]);
      });
    }

    function pushPaginatedPointSlides(headingText, subTexts, verseRefs, kickerBase) {
      // Split any overly long sub-point prose into readable bullets
      const expandedSubs = [];
      for (const s of subTexts) {
        const pieces = chunkLongText(s, 155);
        for (const p of pieces) expandedSubs.push(p);
      }

      if (expandedSubs.length === 0) {
        const items = [{ role: 'main', text: headingText }];
        for (const vr of verseRefs) items.push({ role: 'verse', text: vr });
        const layout = headingText.length <= 135 && verseRefs.length <= 1 ? 'statement' : 'points';
        pushSlide(layout, kickerBase, items);
        return;
      }

      // Pack sub-points into slides: max 4 sub-points and ~320 chars per slide so LED wall stays huge & crisp
      const pages = [];
      let curPage = [];
      let curChars = 0;
      const MAX_SUBS = 4;
      const MAX_CHARS = 320;

      for (const sub of expandedSubs) {
        if (curPage.length > 0 && (curPage.length >= MAX_SUBS || curChars + sub.length > MAX_CHARS)) {
          pages.push(curPage);
          curPage = [];
          curChars = 0;
        }
        curPage.push(sub);
        curChars += sub.length;
      }
      if (curPage.length) pages.push(curPage);

      pages.forEach((subs, pIdx) => {
        const items = [{ role: 'main', text: headingText }];
        for (const s of subs) items.push({ role: 'sub', text: s });
        // Place any standalone section verse reference on the first slide of this point
        if (pIdx === 0) {
          for (const vr of verseRefs) items.push({ role: 'verse', text: vr });
        }
        const kicker =
          pages.length > 1
            ? `${kickerBase || 'MESSAGE'} · (${pIdx + 1}/${pages.length})`
            : kickerBase;
        pushSlide('points', kicker, items);
      });
    }

    let cursor = 0;
    // Build Opening Cover Slide (Slide 1)
    if (paired.length > 0 && paired[0].kind === 'title') {
      const coverItems = [{ role: 'main', text: paired[0].text }];
      cursor = 1;
      let coverSubCount = 0;
      while (cursor < paired.length && coverSubCount < 3) {
        const tk = paired[cursor];
        if (tk.kind === 'subtitle') {
          coverItems.push({ role: 'sub', text: tk.text });
          coverSubCount++;
          cursor++;
        } else if (tk.kind === 'verse_ref') {
          coverItems.push({ role: 'verse', text: tk.text });
          coverSubCount++;
          cursor++;
        } else {
          break;
        }
      }
      pushSlide('cover', '', coverItems);
    } else if (paired.length > 0 && paired[0].kind !== 'scripture') {
      // Document didn't have an explicit cover title — create a clean Camp Cover Slide from filename
      pushSlide('cover', 'YOUTH IGNITE 2026', [{ role: 'main', text: cleanDocTitle || 'CAMP MESSAGE' }]);
    }

    // Track current open section while walking remaining tokens
    let activeHeading = null;
    let activeKicker = '';
    let activeSubs = [];
    let activeVerses = [];
    let pointCounter = 0;
    let looseProse = [];

    function flushLooseProse() {
      if (!looseProse.length) return;
      // Sort heading-less paragraphs into balanced multi-slide chunks!
      const expanded = [];
      for (const p of looseProse) {
        const chunks = chunkLongText(p, 165);
        for (const c of chunks) expanded.push(c);
      }
      looseProse = [];

      let i = 0;
      while (i < expanded.length) {
        // Pack 1 main + up to 2–3 supporting sub lines (<= ~320 chars total)
        const head = expanded[i];
        i++;
        const subs = [];
        let chars = head.length;
        while (i < expanded.length && subs.length < 3 && chars + expanded[i].length <= 340) {
          subs.push(expanded[i]);
          chars += expanded[i].length;
          i++;
        }
        if (subs.length === 0 && head.length <= 135) {
          pushSlide('statement', '', [{ role: 'main', text: head }]);
        } else {
          const items = [{ role: 'main', text: head }];
          for (const s of subs) items.push({ role: 'sub', text: s });
          pushSlide('points', '', items);
        }
      }
    }

    function flushSection() {
      if (activeHeading !== null) {
        pushPaginatedPointSlides(activeHeading, activeSubs, activeVerses, activeKicker);
        activeHeading = null;
        activeKicker = '';
        activeSubs = [];
        activeVerses = [];
      } else {
        flushLooseProse();
        if (activeVerses.length) {
          for (const vr of activeVerses) {
            pushSlide('scripture', 'KEY SCRIPTURE', [{ role: 'verse', text: vr }]);
          }
          activeVerses = [];
        }
      }
    }

    for (let i = cursor; i < paired.length; i++) {
      const tk = paired[i];
      if (tk.kind === 'break') {
        flushSection();
        continue;
      }

      if (tk.kind === 'scripture') {
        const resumeHeading = activeHeading;
        const resumeKicker = activeKicker;
        const hadSubsBefore = activeSubs.length > 0;
        flushSection();
        pushScriptureSlides(tk.verseText, tk.verseRef, tk.kicker || 'KEY SCRIPTURE');
        const nextTk = paired[i + 1];
        if (resumeHeading !== null && nextTk && nextTk.kind === 'bullet') {
          activeHeading = resumeHeading;
          activeKicker = hadSubsBefore
            ? resumeKicker
              ? `${resumeKicker} · CONT.`
              : 'CONT.'
            : resumeKicker;
          activeSubs = [];
          activeVerses = [];
        }
        continue;
      }

      if (tk.kind === 'heading' || tk.kind === 'title') {
        flushSection();
        if (!DOCX_SECTION_LABEL_RE.test(tk.text)) pointCounter++;
        activeHeading = tk.text;
        activeKicker = deriveCampKicker(tk.text, pointCounter);
        activeSubs = [];
        activeVerses = [];
        continue;
      }

      if (tk.kind === 'verse_ref') {
        if (activeHeading !== null) {
          activeVerses.push(tk.text);
        } else {
          flushLooseProse();
          activeVerses.push(tk.text);
        }
        continue;
      }

      if (tk.kind === 'quote') {
        // Standalone quote gets its own punchy Big Quote slide if not mid-bullet list
        if (activeHeading === null || activeSubs.length === 0) {
          if (activeHeading !== null && activeSubs.length === 0) {
            // Quote right under a heading -> pair cleanly if short, else flush heading first
            if (tk.text.length <= 160) {
              activeSubs.push(tk.text);
              continue;
            }
            flushSection();
          } else {
            flushSection();
          }
          const qChunks = chunkLongText(tk.text, 220);
          for (const qc of qChunks) {
            pushSlide('statement', 'KEY QUOTE', [{ role: 'main', text: qc }]);
          }
          continue;
        }
        activeSubs.push(tk.text);
        continue;
      }

      // bullet, subtitle, or prose
      if (activeHeading !== null) {
        activeSubs.push(tk.text);
      } else {
        looseProse.push(tk.text);
      }
    }

    flushSection();

    if (slides.length === 0) {
      pushSlide('cover', 'YOUTH IGNITE 2026', [{ role: 'main', text: cleanDocTitle || 'EMPTY DOCUMENT' }]);
    }

    return slides;
  }

  async function parseDocxFile(file, onProgress) {
    const report = typeof onProgress === 'function' ? onProgress : () => {};
    report('Opening Word (.docx) archive...');
    const buf = await file.arrayBuffer();
    const { readEntry } = parseZipDirectory(buf);
    const parser = new DOMParser();
    const dec = new TextDecoder('utf-8');

    // Locate main document path from _rels/.rels if present, fallback to word/document.xml
    let docPath = 'word/document.xml';
    const rootRels = await readEntry('_rels/.rels');
    if (rootRels) {
      const relDoc = parser.parseFromString(dec.decode(rootRels), 'application/xml');
      const rels = relDoc.getElementsByTagName('Relationship');
      for (const r of rels) {
        const type = r.getAttribute('Type') || '';
        const target = r.getAttribute('Target') || '';
        if (type.includes('officeDocument') && target) {
          docPath = target.replace(/^\/+/, '');
          break;
        }
      }
    }

    const docBytes = await readEntry(docPath);
    if (!docBytes) {
      throw new Error('Could not find Word document content (word/document.xml) inside this .docx file.');
    }

    report('Reading Word styles & numbering...');
    const stylesBytes = await readEntry('word/styles.xml');
    const numberingBytes = await readEntry('word/numbering.xml');
    const { styles, docDefaultSize } = parseDocxStyles(stylesBytes, parser, dec);
    const numbering = parseDocxNumbering(numberingBytes, parser, dec);

    report('Extracting paragraphs, headings & scriptures...');
    const xmlDoc = parser.parseFromString(dec.decode(docBytes), 'application/xml');
    const body = xmlDoc.getElementsByTagNameNS('*', 'body')[0];
    if (!body) {
      throw new Error('This .docx file has no readable document body.');
    }

    const rawBlocks = extractDocxBodyBlocks(body, styles, numbering, docDefaultSize);
    report('Sorting into camp-look multi-slide deck...');
    const slides = sortDocxBlocksIntoCampSlides(rawBlocks, file.name);

    return {
      sourceName: file.name,
      sourceType: 'docx',
      slides,
    };
  }

  global.YI_PARSER = {
    parsePptxFile,
    parsePdfFile,
    parseDocxFile,
    parseTextOutline,
    createSamplePreacherDeck,
    isLikelyBibleRef,
  };
})(window);
