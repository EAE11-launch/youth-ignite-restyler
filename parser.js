/* ==========================================================================
   YOUTH IGNITE 2026 - EVENT SLIDE RESTYLER
   100% Offline PPTX + DOCX (OpenXML ZIP) + PDF (PDF.js) + Text Deck Parser
   Automatically detects Main Points, Sub-Points, and Scripture References
   & sorts Word (.docx) message notes into multiple camp-styled slides
   ========================================================================== */

'use strict';

(function (global) {
  // Regex for detecting Bible book + chapter:verse references (English + Filipino/Tagalog + common translations)
  const BIBLE_REF_RE =
    /\b(?:(?:1st|2nd|3rd|1|2|3|I{1,3})\s*)?(?:Genesis|Gen|Exodus|Exodo|Exod?|Leviticus|Levitico|Lev|Numbers|Mga\s+Bilang|Bilang|Num|Deuteronomy|Deuteronomio|Deut|Joshua|Josue|Josh|Judges|Mga\s+Hukom|Judg|Ruth|Samuel|Sam|Kings|Mga\s+Hari|Kgs|Chronicles|Mga\s+Cronica|Chron|Ezra|Nehemiah|Nehemias|Neh|Esther|Ester|Esth|Job|Psalms?|Mga\s+Awit|Awit|Ps|Proverbs|Mga\s+Kawikaan|Kawikaan|Prov|Ecclesiastes|Mangangaral|Eccl|Song\s+of\s+Solomon|Song\s+of\s+Songs|Awit\s+ni\s+Solomon|Isaiah|Isaias|Isa|Jeremiah|Jeremias|Jer|Lamentations|Mga\s+Panaghoy|Lam|Ezekiel|Ezek|Daniel|Dan|Hosea|Oseas|Joel|Amos|Obadiah|Abdias|Jonah|Jonas|Micah|Mikas|Nahum|Habakkuk|Habacuc|Zephaniah|Sofonias|Haggai|Hagai|Zechariah|Zacarias|Zech|Malachi|Malakias|Mal|Matthew|Mateo|Matt|Mt|Mark|Marcos|Mk|Luke|Lucas|Lk|John|Juan|Jn|Acts|Mga\s+Gawa|Gawa|Romans|Mga\s+Taga-?Roma|Roma|Rom|Corinthians|Mga\s+Taga-?Corinto|Corinto|Cor|Galatians|Mga\s+Taga-?Galacia|Galacia|Gal|Ephesians|Mga\s+Taga-?Efeso|Efeso|Eph|Philippians|Mga\s+Taga-?Filipos|Filipos|Phil|Colossians|Mga\s+Taga-?Colosas|Colosas|Col|Thessalonians|Mga\s+Taga-?Tesalonica|Tesalonica|Thess|Timothy|Timoteo|Tim|Titus|Tito|Philemon|Filemon|Phlm|Hebrews|Mga\s+Hebreo|Hebreo|Heb|James|Santiago|Jas|Peter|Pedro|Pet|Jude|Judas|Revelation|Pahayag|Rev)\.?\s+\d{1,3}\s*:\s*\d{1,3}(?:\s*(?:[-–—]|,)\s*\d{1,3})*(?:\s*(?:\([A-Za-z0-9\s]{2,14}\)|(?:NIV|ESV|NLT|NKJV|KJV|NASB|CSB|AMP|MSG|TLB|RSV|NRSV|ASND|MBB|RTPV05|ABTAG|BBE|GNT|CEV|ICB)\b))?/i;

  const ORDINAL_WORD_MAP = {
    first: 1, '1st': 1, one: 1,
    second: 2, '2nd': 2, two: 2,
    third: 3, '3rd': 3, three: 3,
    fourth: 4, '4th': 4, four: 4,
    fifth: 5, '5th': 5, five: 5,
    sixth: 6, '6th': 6, six: 6,
    seventh: 7, '7th': 7, seven: 7,
    eighth: 8, '8th': 8, eight: 8,
    ninth: 9, '9th': 9, nine: 9,
    tenth: 10, '10th': 10, ten: 10,
  };

  // Decimal sub-numbering like "1.1", "1.2)", "2.1.3" (MUST be checked BEFORE main numbering!)
  const SUB_DECIMAL_RE = /^\d{1,2}\.\d{1,2}(?:\.\d{1,2})?[\.\):\-–—]?\s+(.+)$/;

  // Explicit sub-point / body / explanation text labels (works with ZERO bold/italic/bullets!)
  const SUB_LABEL_WITH_BODY_RE =
    /^(?:sub[\s\-]?point|subpoint|sub[\s\-]?heading|sub[\s\-]?topic|sub|supporting\s+point|supporting\s+detail|supporting\s+idea|body\s+text|body|explanation|elaboration|detail|details|illustration|example|notes?|context|meaning|point\s+detail)(?:\s*#?\s*(?:\d{1,2}|[a-z]|[ivx]{1,4}|first|second|third|fourth|fifth|1st|2nd|3rd))?\s*[:\-–—]\s*(.+)$/i;

  const SUB_LABEL_STANDALONE_RE =
    /^(?:sub[\s\-]?point|subpoint|sub[\s\-]?heading|sub[\s\-]?topic|supporting\s+point|supporting\s+detail|body\s+text|body|explanation|elaboration|detail|details|illustration|example|notes?)(?:\s*#?\s*(?:\d{1,2}|[a-z]|[ivx]{1,4}|first|second|third|fourth|fifth|1st|2nd|3rd))?\s*[:\-–—]?$/i;

  // Lowercase lettered or parenthesized sub-items: "a. ...", "b) ...", "(a) ...", "(1) ..."
  const SUB_ALPHA_RE = /^(?:\([a-z0-9]{1,3}\)|[a-z][\.\)])\s+(.+)$/;
  // Uppercase lettered outline items ("A. ...", "B) ...") treated as sub-points when inside an active numbered main point
  const UPPER_ALPHA_RE = /^([A-Z])[\.\)]\s+(.+)$/;

  // Explicit Main Point labels including ordinal words ("Main First Point:", "First Main Point:", "Main Point 1:", "Point 2:", "Heading:")
  const MAIN_META_LABEL_WITH_BODY_RE =
    /^(?:(?:main\s+)?(?:first|second|third|fourth|fifth|sixth|seventh|eighth|ninth|tenth|1st|2nd|3rd|4th|5th|6th|7th)\s+(?:main\s+)?(?:point|part|step|principle|truth|key|lesson|topic)|(?:main\s+point|main\s+heading|main\s+topic|main|heading|header|point|part|step|principle|truth|key|lesson|topic|session|empowerment)(?:\s*#?\s*(?:\d{1,2}|[IVX]{1,4}|one|two|three|four|five|six|seven|eight|nine|ten|first|second|third|fourth|fifth|1st|2nd|3rd))?)\s*[:\-–—]\s*(.+)$/i;

  const MAIN_META_LABEL_STANDALONE_RE =
    /^(?:(?:main\s+)?(?:first|second|third|fourth|fifth|sixth|seventh|eighth|ninth|tenth|1st|2nd|3rd|4th|5th|6th|7th)\s+(?:main\s+)?(?:point|part|step|principle|truth|key|lesson|topic)|(?:main\s+point|main\s+heading|main\s+topic|heading|header|point|part|step|principle|truth|key|lesson|topic|session|empowerment)(?:\s*#?\s*(?:\d{1,2}|[IVX]{1,4}|one|two|three|four|five|six|seven|eight|nine|ten|first|second|third|fourth|fifth|1st|2nd|3rd))?)\s*[:\-–—]?$/i;

  // Standalone scripture / cover / callout label lines (label on line 1, content on line 2)
  const SCRIPTURE_LABEL_STANDALONE_RE =
    /^(?:(?:key|theme|main|memory|opening|closing|anchor|foundation)\s+)?(?:bible\s+verse|bible\s+text|bible\s+passage|bible\s+reading|scripture\s+reading|scripture|verse|bible|passage|reading|text)\s*[:\-–—]?$/i;
  const COVER_TITLE_STANDALONE_RE = /^(?:message\s+title|sermon\s+title|talk\s+title|session\s+title|title|topic)\s*[:\-–—]?$/i;
  const COVER_SUB_STANDALONE_RE = /^(?:speaker|preacher|teacher|facilitator|host|theme|subtitle)\s*[:\-–—]?$/i;
  const CALLOUT_STANDALONE_RE =
    /^(big\s+idea|main\s+idea|key\s+truth|core\s+truth|bottom\s+line|one\s+thing|remember|takeaway|declaration|closing\s+challenge|challenge|prayer|action\s+step|key\s+quote)\s*[:\-–—]?$/i;

  const MAIN_PREFIX_RE =
    /^(?:(?:main\s+)?(?:first|second|third|fourth|fifth|sixth|seventh|1st|2nd|3rd|4th|5th)\s+(?:main\s+)?(?:point|part|step|principle|truth|key|lesson)|main\s*point\s*#?\s*\d*|point\s*#?\s*\d+|part\s*#?\s*\d+|step\s*#?\s*\d+|principle\s*#?\s*\d+|truth\s*#?\s*\d+|key\s*#?\s*\d+|lesson\s*#?\s*\d+|session\s*#?\s*\d+|empowerment\s*#?\s*\d+|#\d{1,2}\s+|\d{1,2}[\.\)](?!\d)\s+|[IVX]{1,4}[\.\)]\s+)/i;

  const BULLET_STRIP_RE = /^[\u2022\u2023\u25E6\u2043\u2219\u25AA\u25AB\u25B8\u25BA\u25CF\u25CB\-\*–—·►▸▪•]+\s*/;

  function extractOrdinalOrNumber(labelPart) {
    const numM = labelPart.match(/\b(\d{1,2})\b/);
    if (numM) return parseInt(numM[1], 10);
    const low = labelPart.toLowerCase();
    for (const [word, val] of Object.entries(ORDINAL_WORD_MAP)) {
      if (new RegExp(`\\b${word}\\b`, 'i').test(low)) return val;
    }
    const romM = labelPart.match(/\b(I{1,3}|IV|VI{0,3}|IX|X)\b/);
    if (romM) {
      const rmap = { I: 1, II: 2, III: 3, IV: 4, V: 5, VI: 6, VII: 7, VIII: 8, IX: 9, X: 10 };
      if (rmap[romM[1]]) return rmap[romM[1]];
    }
    return null;
  }

  function cleanLabeledMainHeading(rawText) {
    const m = rawText.match(MAIN_META_LABEL_WITH_BODY_RE);
    if (!m) return null;
    const body = cleanLine(m[1]);
    if (!body) return null;
    const prefixPart = rawText.slice(0, rawText.length - m[1].length);
    const num = extractOrdinalOrNumber(prefixPart);
    // Keep clean number prefix ("1. Walk in Faith") if a number/ordinal was given, otherwise just the clean heading text!
    const text = num && !/^\d{1,2}[\.\)]\s+/.test(body) ? `${num}. ${body}` : body;
    return { text, num };
  }

  function cleanLine(str) {
    return String(str || '')
      .replace(/[\u200B-\u200D\uFEFF\u00AD]/g, '')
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
    if (!u8 || u8.byteLength === 0) return new Uint8Array(0);
    if (typeof DecompressionStream === 'undefined') {
      throw new Error('Browser does not support DecompressionStream for Office (.pptx/.docx) extraction.');
    }
    const ds = new DecompressionStream('deflate-raw');
    const outPromise = new Response(ds.readable).arrayBuffer();
    const writer = ds.writable.getWriter();
    const writePromise = writer.write(u8).then(() => writer.close());
    const [, out] = await Promise.all([writePromise, outPromise]);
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

    let totalEntries = dv.getUint16(eocd + 10, true);
    let cdOffset = dv.getUint32(eocd + 16, true);
    if (totalEntries === 0xffff) totalEntries = 100000;
    const entries = new Map();
    const entriesLower = new Map();
    const dec = new TextDecoder('utf-8');
    let p = cdOffset;

    for (let i = 0; i < totalEntries && p + 46 <= bytes.length; i++) {
      if (dv.getUint32(p, true) !== 0x02014b50) break;
      const method = dv.getUint16(p + 10, true);
      let compSize = dv.getUint32(p + 20, true);
      let uncompSize = dv.getUint32(p + 24, true);
      const nameLen = dv.getUint16(p + 28, true);
      const extraLen = dv.getUint16(p + 30, true);
      const commentLen = dv.getUint16(p + 32, true);
      let localOff = dv.getUint32(p + 42, true);
      const name = dec.decode(bytes.subarray(p + 46, p + 46 + nameLen)).replace(/\\/g, '/').replace(/^\.\//, '');

      // Parse ZIP64 extra field (0x0001) if needed
      if (compSize === 0xffffffff || uncompSize === 0xffffffff || localOff === 0xffffffff) {
        let ep = p + 46 + nameLen;
        const epEnd = ep + extraLen;
        while (ep + 4 <= epEnd && ep + 4 <= bytes.length) {
          const hdrId = dv.getUint16(ep, true);
          const dataSz = dv.getUint16(ep + 2, true);
          if (hdrId === 0x0001) {
            let z = ep + 4;
            if (uncompSize === 0xffffffff && z + 8 <= ep + 4 + dataSz) {
              uncompSize = dv.getUint32(z, true) + dv.getUint32(z + 4, true) * 4294967296;
              z += 8;
            }
            if (compSize === 0xffffffff && z + 8 <= ep + 4 + dataSz) {
              compSize = dv.getUint32(z, true) + dv.getUint32(z + 4, true) * 4294967296;
              z += 8;
            }
            if (localOff === 0xffffffff && z + 8 <= ep + 4 + dataSz) {
              localOff = dv.getUint32(z, true) + dv.getUint32(z + 4, true) * 4294967296;
            }
            break;
          }
          ep += 4 + dataSz;
        }
      }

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
      if (lp + 30 > bytes.length || dv.getUint32(lp, true) !== 0x04034b50) return null;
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

    // Detect if this PDF is a portrait Word/Google Docs document (height > width) rather than landscape slides!
    let isPortraitDoc = false;
    try {
      const p1 = await pdf.getPage(1);
      const vp1 = p1.getViewport({ scale: 1 });
      if (vp1.height > vp1.width * 1.05) {
        isPortraitDoc = true;
      }
    } catch {
      isPortraitDoc = false;
    }

    if (isPortraitDoc) {
      report('Detected portrait document PDF — sorting into multi-slide camp deck...');
      const docBlocks = [];
      for (let pageNum = 1; pageNum <= total; pageNum++) {
        report(`Extracting document PDF page ${pageNum} of ${total}...`);
        const page = await pdf.getPage(pageNum);
        const tc = await page.getTextContent();

        const lineGroups = [];
        for (const item of tc.items) {
          const str = String(item.str || '');
          if (!str.trim()) continue;
          const tr = item.transform || [1, 0, 0, 1, 0, 0];
          const x = tr[4] || 0;
          const y = tr[5] || 0;
          const fontSize = Math.max(8, Math.hypot(tr[0], tr[1]) || item.height || 12);
          const fontName = String(item.fontName || '').toLowerCase();
          const isBold = fontName.includes('bold') || fontName.includes('black') || fontName.includes('heavy');
          const isItalic = fontName.includes('italic') || fontName.includes('oblique');

          let target = null;
          for (const lg of lineGroups) {
            if (Math.abs(lg.y - y) <= Math.max(fontSize, lg.size) * 0.48) {
              target = lg;
              break;
            }
          }
          if (!target) {
            target = { y, x, size: fontSize, bold: isBold, italic: isItalic, parts: [] };
            lineGroups.push(target);
          }
          target.parts.push({ x, str });
          target.x = Math.min(target.x, x);
          target.size = Math.max(target.size, fontSize);
          if (isBold) target.bold = true;
          if (isItalic) target.italic = true;
        }

        lineGroups.sort((a, b) => b.y - a.y);
        const minX = lineGroups.length ? Math.min(...lineGroups.map((l) => l.x)) : 0;

        let prevY = null;
        let prevSize = 12;
        for (let idx = 0; idx < lineGroups.length; idx++) {
          const lg = lineGroups[idx];
          lg.parts.sort((a, b) => a.x - b.x);
          const lineText = cleanLine(lg.parts.map((p) => p.str).join(' '));
          if (!lineText || isSlideNumberNoise(lineText)) continue;

          const yGap = prevY !== null ? prevY - lg.y : 0;
          const isGap = prevY !== null && yGap > Math.max(prevSize, lg.size) * 1.85;
          if (isGap) {
            docBlocks.push({ type: 'gap' });
          }

          const indentPx = Math.max(0, lg.x - minX);
          const indentTwips = indentPx > lg.size * 1.1 ? Math.round(indentPx * 20) : 0;
          const prevBlk = docBlocks[docBlocks.length - 1];
          const startsNewItem =
            BULLET_STRIP_RE.test(lineText) ||
            MAIN_PREFIX_RE.test(lineText) ||
            MAIN_META_LABEL_WITH_BODY_RE.test(lineText) ||
            MAIN_META_LABEL_STANDALONE_RE.test(lineText) ||
            SUB_LABEL_WITH_BODY_RE.test(lineText) ||
            SUB_LABEL_STANDALONE_RE.test(lineText) ||
            SUB_DECIMAL_RE.test(lineText) ||
            SUB_ALPHA_RE.test(lineText) ||
            SCRIPTURE_LABEL_STANDALONE_RE.test(lineText) ||
            isLikelyBibleRef(lineText);

          // Join tightly wrapped continuation line inside same paragraph
          if (
            prevBlk &&
            prevBlk.type === 'line' &&
            !isGap &&
            !startsNewItem &&
            Math.abs(prevBlk.fontSize - lg.size) < 1.5 &&
            prevBlk.bold === lg.bold &&
            yGap > 0 &&
            yGap < lg.size * 1.55 &&
            prevBlk.text.length >= 38 &&
            !/[:]$/.test(prevBlk.text)
          ) {
            prevBlk.text = cleanLine(prevBlk.text + ' ' + lineText);
          } else {
            const lettersOnly = lineText.replace(/[^a-zA-Z]/g, '');
            const allCaps = lettersOnly.length >= 4 && lettersOnly === lettersOnly.toUpperCase();
            docBlocks.push({
              type: 'line',
              text: lineText,
              styleKind: 'normal',
              fontSize: lg.size,
              bold: lg.bold,
              italic: lg.italic,
              allCaps,
              centered: false,
              isList: false,
              numId: '',
              listFmt: null,
              ilvl: 0,
              indentTwips,
            });
          }
          prevY = lg.y;
          prevSize = lg.size;
        }
        if (pageNum < total) docBlocks.push({ type: 'gap' });
      }

      if (docBlocks.some((b) => b.type === 'line')) {
        return {
          sourceName: file.name,
          sourceType: 'pdf',
          slides: sortDocxBlocksIntoCampSlides(docBlocks, file.name),
        };
      }
    }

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
     4. PASTE OUTLINE / .TXT PARSER (Powered by Ultra-Smart Document Engine!)
     Automatically detects Main Points, Sub-Points, Body, Labels, Numbering &
     Bible Verses even when pasted as plain unformatted text with zero styling
     ======================================================================== */
  function parseTextOutline(rawText, name = 'Pasted_Message_Outline.txt') {
    const rawLines = String(rawText || '').replace(/\r\n/g, '\n').split('\n');
    const rawBlocks = [];
    let lastWasGap = true;

    for (const rawLine of rawLines) {
      const trimmed = rawLine.trim();
      if (!trimmed) {
        if (!lastWasGap && rawBlocks.length > 0) {
          rawBlocks.push({ type: 'gap' });
          lastWasGap = true;
        }
        continue;
      }
      lastWasGap = false;

      if (DOCX_DIVIDER_RE.test(trimmed)) {
        rawBlocks.push({ type: 'break' });
        continue;
      }

      const leadingMatch = rawLine.match(/^([ \t]+)/);
      let indentSpaces = 0;
      if (leadingMatch) {
        for (const ch of leadingMatch[1]) indentSpaces += ch === '\t' ? 4 : 1;
      }
      const indentTwips = indentSpaces >= 2 ? indentSpaces * 180 : 0;
      const lettersOnly = trimmed.replace(/[^a-zA-Z]/g, '');
      const allCaps = lettersOnly.length >= 4 && lettersOnly === lettersOnly.toUpperCase();

      rawBlocks.push({
        type: 'line',
        text: trimmed,
        styleKind: 'normal',
        fontSize: 11,
        bold: false,
        italic: false,
        allCaps,
        centered: false,
        isList: false,
        numId: '',
        listFmt: null,
        ilvl: indentSpaces >= 2 ? 1 : 0,
        indentTwips,
      });
    }

    const hasLines = rawBlocks.some((b) => b.type === 'line');
    const slides = hasLines
      ? sortDocxBlocksIntoCampSlides(rawBlocks, name, { skipAutoCover: true })
      : createSamplePreacherDeck().slides;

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

  function decodeXmlBytes(u8) {
    if (!u8 || !u8.byteLength) return '';
    let str = '';
    if (u8.byteLength >= 2 && u8[0] === 0xff && u8[1] === 0xfe) {
      str = new TextDecoder('utf-16le').decode(u8.subarray(2));
    } else if (u8.byteLength >= 2 && u8[0] === 0xfe && u8[1] === 0xff) {
      str = new TextDecoder('utf-16be').decode(u8.subarray(2));
    } else if (u8.byteLength >= 3 && u8[0] === 0xef && u8[1] === 0xbb && u8[2] === 0xbf) {
      str = new TextDecoder('utf-8').decode(u8.subarray(3));
    } else {
      str = new TextDecoder('utf-8').decode(u8);
    }
    // Strip BOM, illegal XML 1.0 raw control chars, and illegal XML 1.0 numeric char refs (e.g. &#x0B;, &#11;)
    return str
      .replace(/^\uFEFF/, '')
      .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g, '')
      .replace(/&#(?:0*[0-8]|0*1[12]|0*1[4-9]|0*2\d|0*3[01]);/g, '')
      .replace(/&#x0*(?:[0-8bBcCeEfF]|1[0-9a-fA-F]);/g, '');
  }

  function hasXmlParserError(doc) {
    if (!doc || !doc.documentElement) return true;
    const rootName = (doc.documentElement.localName || doc.documentElement.nodeName || '').toLowerCase();
    if (rootName === 'parsererror') return true;
    return doc.getElementsByTagName('parsererror').length > 0;
  }

  function repairXmlString(xmlStr) {
    let s = String(xmlStr || '').replace(/^\uFEFF/, '').trim();
    // Escape bare ampersands not part of an entity
    s = s.replace(/&(?!(?:amp|lt|gt|quot|apos|#\d+|#x[0-9a-fA-F]+);)/g, '&amp;');
    // Collect any undeclared namespace prefixes (e.g. w16cid:, mc:, cx:, wps:) and declare them on root element
    const declared = new Set(['xml', 'xmlns']);
    const declRe = /\bxmlns:([A-Za-z_][\w.-]*)\s*=/g;
    let m;
    while ((m = declRe.exec(s)) !== null) declared.add(m[1]);
    const missing = new Set();
    const useRe = /(?:<\/?|\s)([A-Za-z_][\w.-]*):[A-Za-z_][\w.-]*/g;
    while ((m = useRe.exec(s)) !== null) {
      if (!declared.has(m[1])) missing.add(m[1]);
    }
    if (missing.size > 0) {
      const extraNs = Array.from(missing)
        .map((pf) => ` xmlns:${pf}="urn:yi-recovered:${pf}"`)
        .join('');
      // Inject onto first non-processing-instruction opening tag
      s = s.replace(/(<(?!\?|!)[A-Za-z_][\w:.-]*\b)/, `$1${extraNs}`);
    }
    return s;
  }

  function parseXmlSafe(xmlStr, parser) {
    const clean = String(xmlStr || '').replace(/^\uFEFF/, '');
    // Tier 1: Strict XML
    let doc = parser.parseFromString(clean, 'application/xml');
    if (!hasXmlParserError(doc)) return doc;
    // Tier 2: Repaired XML (fixes unescaped & and undeclared Office 365 / WPS / Google Docs prefixes)
    try {
      const repaired = repairXmlString(clean);
      doc = parser.parseFromString(repaired, 'application/xml');
      if (!hasXmlParserError(doc)) return doc;
    } catch {}
    // Tier 3: Tolerant HTML5 DOM parser (never fails with parsererror; helpers handle prefix:tag case-insensitively)
    return parser.parseFromString(clean, 'text/html');
  }

  function docxLocalName(node) {
    if (!node || node.nodeType !== 1) return '';
    const raw = node.localName || node.nodeName || '';
    const idx = raw.indexOf(':');
    return (idx >= 0 ? raw.slice(idx + 1) : raw).toLowerCase();
  }

  function docxAttr(node, localName) {
    if (!node || !node.attributes) return null;
    const target = String(localName || '').toLowerCase();
    for (let i = 0; i < node.attributes.length; i++) {
      const a = node.attributes[i];
      const an = (a.localName || a.name || '').toLowerCase();
      const idx = an.indexOf(':');
      const stripped = idx >= 0 ? an.slice(idx + 1) : an;
      if (stripped === target || an === target) {
        return a.value;
      }
    }
    return null;
  }

  function docxChild(node, localName) {
    if (!node || !node.childNodes) return null;
    const target = String(localName || '').toLowerCase();
    for (let i = 0; i < node.childNodes.length; i++) {
      const ch = node.childNodes[i];
      if (ch.nodeType === 1 && docxLocalName(ch) === target) return ch;
    }
    return null;
  }

  function docxFindAll(root, localName) {
    const res = [];
    if (!root) return res;
    const target = String(localName || '').toLowerCase();
    const all = root.getElementsByTagName('*');
    for (let i = 0; i < all.length; i++) {
      if (docxLocalName(all[i]) === target) res.push(all[i]);
    }
    return res;
  }

  function docxFindFirst(root, localName) {
    if (!root) return null;
    const target = String(localName || '').toLowerCase();
    const all = root.getElementsByTagName('*');
    for (let i = 0; i < all.length; i++) {
      if (docxLocalName(all[i]) === target) return all[i];
    }
    return null;
  }

  function docxToggleOn(el) {
    if (!el) return null;
    const val = (docxAttr(el, 'val') || '').toLowerCase();
    if (val === '0' || val === 'false' || val === 'off' || val === 'none') return false;
    return true;
  }

  function parseDocxStyles(stylesXmlBytes, parser) {
    const rawMap = new Map();
    let docDefaultSize = 11;
    if (!stylesXmlBytes) return { styles: rawMap, docDefaultSize };

    const doc = parseXmlSafe(decodeXmlBytes(stylesXmlBytes), parser);
    const docDef = docxFindFirst(doc, 'docDefaults');
    if (docDef) {
      const szEl = docxFindFirst(docDef, 'sz');
      const szVal = szEl ? parseInt(docxAttr(szEl, 'val') || '0', 10) : 0;
      if (szVal > 0) docDefaultSize = szVal / 2;
    }

    const styleNodes = docxFindAll(doc, 'style');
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

  function parseDocxNumbering(numXmlBytes, parser) {
    const numToAbstract = new Map();
    const abstractLevels = new Map(); // key: `${abstractId}:${ilvl}` -> { fmt, lvlText }
    if (!numXmlBytes) return { getListFmt: () => null };

    const doc = parseXmlSafe(decodeXmlBytes(numXmlBytes), parser);
    const abstracts = docxFindAll(doc, 'abstractNum');
    for (const abs of abstracts) {
      const absId = docxAttr(abs, 'abstractNumId');
      if (!absId) continue;
      const lvls = docxFindAll(abs, 'lvl');
      for (const lvl of lvls) {
        const ilvl = docxAttr(lvl, 'ilvl') || '0';
        const fmtEl = docxChild(lvl, 'numFmt');
        const txtEl = docxChild(lvl, 'lvlText');
        const fmt = (fmtEl && docxAttr(fmtEl, 'val')) || 'bullet';
        const lvlText = (txtEl && docxAttr(txtEl, 'val')) || '';
        abstractLevels.set(`${absId}:${ilvl}`, { fmt: fmt.toLowerCase(), lvlText });
      }
    }

    const nums = docxFindAll(doc, 'num');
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
    let t = cleanLine(text);
    // Strip optional leading Bible label prefix (e.g. "Bible Verse: John 3:16 - For God so loved...")
    let label = '';
    const lblM = t.match(
      /^((?:(?:key|theme|main|memory|opening|closing|anchor|foundation)\s+)?(?:bible\s+verse|bible\s+text|bible\s+passage|bible\s+reading|scripture\s+reading|scripture|verse|bible|passage|reading|text|read))\s*[:\-–—]\s*(.+)$/i
    );
    if (lblM) {
      label = cleanLine(lblM[1]);
      t = cleanLine(lblM[2]);
    }

    const m = t.match(BIBLE_REF_RE);
    if (!m) return null;
    let refRaw = cleanLine(m[0]);
    if (refRaw.startsWith('(') && refRaw.endsWith(')')) {
      refRaw = refRaw.slice(1, -1).trim();
    }
    const idx = m.index || 0;
    const before = cleanLine(t.slice(0, idx)).replace(/^[\s\-–—:|(]+|[\s\-–—:|(]+$/g, '');
    const after = cleanLine(t.slice(idx + m[0].length)).replace(/^[\s\-–—:|)]+|[\s\-–—:|)]+$/g, '');

    // Pure standalone reference (with or without leading "Bible Verse:" label)
    if (!before && !after) {
      return { standalone: true, verseRef: refRaw, verseText: '', label };
    }
    // Reference at start followed by verse text: "(Bible Verse:) Matthew 28:19-20 — Therefore go..."
    if (!before && after.length >= 18) {
      return { standalone: false, verseRef: refRaw, verseText: after, label };
    }
    // Verse text followed by reference at end: "For God so loved... — John 3:16 (NIV)"
    if (before.length >= 18 && after.length <= 18) {
      const cleanAfter = after.replace(/^\(|\)$/g, '').trim();
      const fullRef = cleanAfter && /^[A-Za-z0-9]{2,8}$/.test(cleanAfter) ? `${refRaw} (${cleanAfter})` : refRaw;
      return { standalone: false, verseRef: cleanLine(fullRef), verseText: before, label };
    }
    // Short prefix like "Key Scripture Matthew 28:19-20" (no colon)
    if (before.length <= 32 && !after && /^(?:(?:key|theme|main|memory)\s+)?(?:bible\s+verse|scripture|verse|text|bible|reading|passage|read)\b/i.test(before)) {
      return { standalone: true, verseRef: refRaw, verseText: '', label: label || before };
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
    let cur = {
      text: '',
      charTotal: 0,
      boldChars: 0,
      italicChars: 0,
      capsChars: 0,
      sizeWeighted: 0,
      leadBold: '',
      leadBoldOpen: true,
    };

    function flushLine() {
      const text = cleanLine(cur.text);
      if (text) {
        const denom = Math.max(1, cur.charTotal);
        const lbClean = cleanLine(cur.leadBold).replace(/[\s:\-–—]+$/, '');
        let leadBold = '';
        let leadRest = '';
        if (
          !cur.leadBoldOpen &&
          lbClean.length >= 4 &&
          lbClean.length <= 110 &&
          text.length > lbClean.length + 18 &&
          cur.boldChars / denom < 0.65
        ) {
          const restRaw = text.slice(lbClean.length).replace(/^[\s:\-–—.]+/, '').trim();
          if (restRaw.length >= 16) {
            leadBold = lbClean;
            leadRest = restRaw;
          }
        }
        segments.push({
          type: 'line',
          text,
          leadBold,
          leadRest,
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
      cur = {
        text: '',
        charTotal: 0,
        boldChars: 0,
        italicChars: 0,
        capsChars: 0,
        sizeWeighted: 0,
        leadBold: '',
        leadBoldOpen: true,
      };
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
        const ln = docxLocalName(ch);
        if (ln === 't') {
          const txt = ch.textContent || '';
          if (txt) {
            cur.text += txt;
            const visibleLen = txt.replace(/\s+/g, '').length;
            if (visibleLen > 0) {
              cur.charTotal += visibleLen;
              cur.sizeWeighted += rSize * visibleLen;
              if (rBold) {
                cur.boldChars += visibleLen;
                if (cur.leadBoldOpen) cur.leadBold += txt;
              } else {
                cur.leadBoldOpen = false;
              }
              if (rItalic) cur.italicChars += visibleLen;
              if (rCaps) cur.capsChars += visibleLen;
            } else if (cur.leadBoldOpen && cur.leadBold) {
              cur.leadBold += txt;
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
        } else if (ln === 'drawing' || ln === 'pict' || ln === 'alternatecontent') {
          // Extract paragraphs inside Word Text Boxes / Shapes (skip mc:Fallback to avoid duplicates)
          extractTextBoxParagraphs(ch);
        }
      }
    }

    function extractTextBoxParagraphs(node) {
      if (!node || !node.childNodes) return;
      for (let i = 0; i < node.childNodes.length; i++) {
        const ch = node.childNodes[i];
        if (ch.nodeType !== 1) continue;
        const ln = docxLocalName(ch);
        if (ln === 'fallback') continue;
        if (ln === 'txbxcontent') {
          flushLine();
          const subPs = docxFindAll(ch, 'p');
          for (const sp of subPs) {
            const subSegs = extractDocxParagraphLines(sp, stylesMap, numbering, docDefaultSize);
            for (const ss of subSegs) segments.push(ss);
          }
        } else {
          extractTextBoxParagraphs(ch);
        }
      }
    }

    function walkInline(parent) {
      for (let i = 0; i < parent.childNodes.length; i++) {
        const ch = parent.childNodes[i];
        if (ch.nodeType !== 1) continue;
        const ln = docxLocalName(ch);
        if (ln === 'r') {
          walkRun(ch);
        } else if (ln === 'alternatecontent') {
          const choice = docxChild(ch, 'choice');
          if (choice) walkInline(choice);
        } else if (
          ln === 'hyperlink' ||
          ln === 'ins' ||
          ln === 'smarttag' ||
          ln === 'sdt' ||
          ln === 'sdtcontent' ||
          ln === 'fldsimple'
        ) {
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
        const ln = docxLocalName(ch);
        if (ln === 'p') {
          const segs = extractDocxParagraphLines(ch, stylesMap, numbering, docDefaultSize);
          if (segs.length === 0) {
            // Preserve blank spacer paragraphs so plain unformatted docs can auto-group cleanly!
            const prev = out[out.length - 1];
            if (prev && prev.type === 'line') out.push({ type: 'gap' });
          } else {
            for (const s of segs) out.push(s);
          }
        } else if (ln === 'tbl') {
          // Extract table rows cleanly in reading order
          const rows = [];
          for (let r = 0; r < ch.childNodes.length; r++) {
            const tr = ch.childNodes[r];
            if (tr.nodeType !== 1 || docxLocalName(tr) !== 'tr') continue;
            const cells = [];
            for (let c = 0; c < tr.childNodes.length; c++) {
              const tc = tr.childNodes[c];
              if (tc.nodeType !== 1 || docxLocalName(tc) !== 'tc') continue;
              const cellTexts = [];
              const ps = docxFindAll(tc, 'p');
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
            const headerCells = rows[0];
            const isHeaderLike =
              rows.length > 1 &&
              headerCells.length >= 2 &&
              headerCells.every((c) => c.length <= 36) &&
              headerCells.some((c) =>
                /^(?:time|day|date|session|activity|schedule|topic|speaker|old|new|before|after|fear|faith|world|god|point|scripture|verse|question|answer|category|item|role|leader|team)\b/i.test(
                  c
                )
              );
            const isComparison =
              isHeaderLike &&
              headerCells.length === 2 &&
              /(?:old|before|fear|world|flesh|lie|problem|weakness|my)/i.test(headerCells[0]) &&
              /(?:new|after|faith|god|spirit|truth|promise|strength|his)/i.test(headerCells[1]);

            if (isHeaderLike) {
              const tableTitle = isComparison
                ? `${headerCells[0].toUpperCase()}  VS.  ${headerCells[1].toUpperCase()}`
                : headerCells.join('  ·  ').toUpperCase();
              out.push({
                type: 'line',
                text: tableTitle,
                styleKind: 'heading2',
                fontSize: docDefaultSize + 3,
                bold: true,
                italic: false,
                allCaps: true,
                centered: false,
                isList: false,
                numId: '',
                listFmt: null,
                ilvl: 0,
                indentTwips: 0,
              });
              for (let rIdx = 1; rIdx < rows.length; rIdx++) {
                const cells = rows[rIdx];
                const sep = isComparison ? '  →  ' : ' — ';
                const rowText = cells.length >= 2 ? `${cells[0]}${sep}${cells.slice(1).join(' · ')}` : cells[0];
                out.push({
                  type: 'line',
                  text: rowText,
                  styleKind: 'list',
                  fontSize: docDefaultSize,
                  bold: false,
                  italic: false,
                  allCaps: false,
                  centered: false,
                  isList: true,
                  numId: '',
                  listFmt: 'bullet',
                  ilvl: 1,
                  indentTwips: 0,
                });
              }
            } else {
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
                  numId: '',
                  listFmt: 'bullet',
                  ilvl: rIdx > 0 ? 1 : 0,
                  indentTwips: 0,
                });
              });
            }
            out.push({ type: 'break' });
          }
        } else if (ln === 'sdt') {
          const content = docxChild(ch, 'sdtcontent');
          if (content) walkContainer(content);
        } else if (ln === 'sdtcontent' || ln === 'body' || ln === 'document' || ln === 'sect' || ln === 'div') {
          walkContainer(ch);
        } else if (ln === 'alternatecontent') {
          const choice = docxChild(ch, 'choice');
          if (choice) walkContainer(choice);
        }
      }
    }

    walkContainer(bodyNode);
    return out;
  }

  function decodeXmlEntities(str) {
    return String(str || '')
      .replace(/&#x([0-9a-fA-F]+);/g, (_, h) => String.fromCodePoint(parseInt(h, 16)))
      .replace(/&#(\d+);/g, (_, d) => String.fromCodePoint(parseInt(d, 10)))
      .replace(/&lt;/g, '<')
      .replace(/&gt;/g, '>')
      .replace(/&quot;/g, '"')
      .replace(/&apos;/g, "'")
      .replace(/&amp;/g, '&');
  }

  function extractDocxBlocksFromRawXml(xmlStr, stylesMap, numbering, docDefaultSize) {
    const out = [];
    // Strip tracked deletions (<w:del>...</w:del>) and mc:Fallback blocks before regex extraction
    const stripped = String(xmlStr || '')
      .replace(/<(?:\w+:)?del\b[\s\S]*?<\/(?:\w+:)?del>/gi, '')
      .replace(/<(?:\w+:)?Fallback\b[\s\S]*?<\/(?:\w+:)?Fallback>/gi, '');

    const pRe = /<(?:\w+:)?p(?:\s[^>]*)?>([\s\S]*?)<\/(?:\w+:)?p>/gi;
    let pm;
    while ((pm = pRe.exec(stripped)) !== null) {
      const inner = pm[1];
      if (/<(?:\w+:)?pageBreakBefore(?:\s|\/|>)/i.test(inner) || /<(?:\w+:)?br\b[^>]*type=["']page["']/i.test(inner)) {
        out.push({ type: 'break' });
      }
      const styleM = inner.match(/<(?:\w+:)?pStyle\b[^>]*val=["']([^"']+)["']/i);
      const styleId = styleM ? styleM[1] : '';
      const st = stylesMap ? stylesMap.get(styleId) : null;
      const szM = inner.match(/<(?:\w+:)?sz\b[^>]*val=["'](\d+)["']/i);
      const fontSize = szM ? parseInt(szM[1], 10) / 2 : (st && st.size) || docDefaultSize || 11;
      const bold = /<(?:\w+:)?b(?:\s*\/|\s+(?:w:)?val=["'](?:1|true|on)["']|\s*>)/i.test(inner) || Boolean(st && st.bold);
      const italic = /<(?:\w+:)?i(?:\s*\/|\s+(?:w:)?val=["'](?:1|true|on)["']|\s*>)/i.test(inner) || Boolean(st && st.italic);
      const centered = /<(?:\w+:)?jc\b[^>]*val=["']center["']/i.test(inner) || Boolean(st && st.jc === 'center');
      const numM = inner.match(/<(?:\w+:)?numId\b[^>]*val=["']([^"']+)["']/i);
      const ilvlM = inner.match(/<(?:\w+:)?ilvl\b[^>]*val=["'](\d+)["']/i);
      const indM = inner.match(/<(?:\w+:)?ind\b[^>]*(?:left|start)=["'](\d+)["']/i);
      const numId = numM && numM[1] !== '0' ? numM[1] : '';
      const ilvl = ilvlM ? parseInt(ilvlM[1], 10) || 0 : 0;
      const listFmt = numId && numbering ? numbering.getListFmt(numId, ilvl) : null;

      // Split on explicit line breaks (<w:br/> or <w:cr/>)
      const parts = inner.split(/<(?:\w+:)?(?:br|cr)\b[^>]*\/?>/i);
      for (const part of parts) {
        let lineText = '';
        const tRe = /<(?:\w+:)?t(?:\s[^>]*)?>([\s\S]*?)<\/(?:\w+:)?t>/gi;
        let tm;
        while ((tm = tRe.exec(part)) !== null) {
          lineText += decodeXmlEntities(tm[1]);
        }
        const cleaned = cleanLine(lineText);
        if (!cleaned) continue;
        out.push({
          type: 'line',
          text: cleaned,
          styleKind: (st && st.kind) || 'normal',
          fontSize,
          bold,
          italic,
          allCaps: cleaned.length >= 4 && cleaned === cleaned.toUpperCase() && /[A-Z]/.test(cleaned),
          centered,
          isList: Boolean(numId) || Boolean(st && st.kind === 'list'),
          numId,
          listFmt,
          ilvl,
          indentTwips: indM ? parseInt(indM[1], 10) || 0 : 0,
        });
      }
    }
    return out;
  }

  function extractBlocksFromHtmlString(htmlStr, parser) {
    const doc = parser.parseFromString(String(htmlStr || ''), 'text/html');
    const out = [];
    const root = doc.body || doc.documentElement;
    if (!root) return out;

    function walk(node, listDepth, listType) {
      for (let i = 0; i < node.childNodes.length; i++) {
        const ch = node.childNodes[i];
        if (ch.nodeType !== 1) continue;
        const tag = (ch.tagName || '').toLowerCase();
        if (tag === 'script' || tag === 'style' || tag === 'head') continue;
        if (tag === 'hr') {
          out.push({ type: 'break' });
        } else if (tag === 'ul' || tag === 'ol') {
          walk(ch, listDepth + 1, tag === 'ol' ? 'decimal' : 'bullet');
        } else if (/^h[1-6]$/.test(tag)) {
          const txt = cleanLine(ch.textContent);
          if (!txt) continue;
          const lvl = parseInt(tag[1], 10);
          out.push({
            type: 'line',
            text: txt,
            styleKind: lvl === 1 ? 'heading1' : lvl === 2 ? 'heading2' : 'heading3',
            fontSize: Math.max(13, 24 - lvl * 2),
            bold: true,
            italic: false,
            allCaps: txt.length >= 4 && txt === txt.toUpperCase() && /[A-Z]/.test(txt),
            centered: false,
            isList: false,
            numId: '',
            listFmt: null,
            ilvl: 0,
            indentTwips: 0,
          });
        } else if (tag === 'li') {
          // Extract direct text excluding nested lists, then recurse into nested lists
          let direct = '';
          for (let j = 0; j < ch.childNodes.length; j++) {
            const sub = ch.childNodes[j];
            if (sub.nodeType === 1 && /^(ul|ol)$/i.test(sub.tagName || '')) continue;
            direct += sub.textContent || '';
          }
          const txt = cleanLine(direct);
          if (txt) {
            out.push({
              type: 'line',
              text: txt,
              styleKind: 'list',
              fontSize: 11,
              bold: false,
              italic: false,
              allCaps: false,
              centered: false,
              isList: true,
              numId: listType === 'decimal' ? 'html-ol' : 'html-ul',
              listFmt: listType || 'bullet',
              ilvl: Math.max(0, listDepth - 1),
              indentTwips: Math.max(0, listDepth - 1) * 720,
            });
          }
          walk(ch, listDepth, listType);
        } else if (tag === 'p' || tag === 'blockquote' || tag === 'tr') {
          const txt = cleanLine(ch.textContent);
          if (txt) {
            const hasStrong = ch.querySelector && Boolean(ch.querySelector('b,strong'));
            const strongText = hasStrong ? cleanLine(Array.from(ch.querySelectorAll('b,strong')).map((e) => e.textContent).join(' ')) : '';
            const bold = hasStrong && strongText.length >= txt.length * 0.65;
            out.push({
              type: 'line',
              text: txt,
              styleKind: tag === 'blockquote' ? 'quote' : 'normal',
              fontSize: 11,
              bold,
              italic: tag === 'blockquote',
              allCaps: txt.length >= 4 && txt === txt.toUpperCase() && /[A-Z]/.test(txt),
              centered: false,
              isList: false,
              numId: '',
              listFmt: null,
              ilvl: 0,
              indentTwips: 0,
            });
          }
        } else {
          walk(ch, listDepth, listType);
        }
      }
    }

    walk(root, 0, null);
    return out;
  }

  function extractBlocksFromRtfString(rtfStr) {
    // Lightweight offline RTF -> structured lines decoder (for .rtf files saved/renamed as .docx)
    const stripped = String(rtfStr || '')
      .replace(/\{\\\*(?:[^{}]|\{[^{}]*\})*\}/g, ' ')
      .replace(/\{\\(?:fonttbl|colortbl|stylesheet|info|pict|header|footer)[^{}]*(?:\{[^{}]*\}[^{}]*)*\}/g, ' ')
      .replace(/\\par[d]?\b/g, '\n')
      .replace(/\\line\b/g, '\n')
      .replace(/\\page\b/g, '\n---\n')
      .replace(/\\tab\b/g, ' ')
      .replace(/\\'([0-9a-fA-F]{2})/g, (_, h) => String.fromCharCode(parseInt(h, 16)))
      .replace(/\\u(-?\d+)\??/g, (_, n) => {
        const code = parseInt(n, 10);
        return String.fromCharCode(code < 0 ? code + 65536 : code);
      })
      .replace(/\\[a-zA-Z]+-?\d* ?/g, '')
      .replace(/[{}]/g, '');

    return stripped
      .split(/\r?\n/)
      .map((l) => cleanLine(l))
      .filter(Boolean)
      .map((line) => {
        if (line === '---') return { type: 'break' };
        return {
          type: 'line',
          text: line,
          styleKind: 'normal',
          fontSize: 11,
          bold: false,
          italic: false,
          allCaps: line.length >= 4 && line === line.toUpperCase() && /[A-Z]/.test(line),
          centered: false,
          isList: BULLET_STRIP_RE.test(line),
          numId: '',
          listFmt: BULLET_STRIP_RE.test(line) ? 'bullet' : null,
          ilvl: 0,
          indentTwips: 0,
        };
      });
  }

  function extractBlocksFromOdtXml(xmlStr, parser) {
    const doc = parseXmlSafe(xmlStr, parser);
    const out = [];
    const nodes = doc.getElementsByTagName('*');
    for (let i = 0; i < nodes.length; i++) {
      const el = nodes[i];
      const ln = docxLocalName(el);
      if (ln === 'h') {
        const txt = cleanLine(el.textContent);
        if (!txt) continue;
        const lvl = parseInt(docxAttr(el, 'outline-level') || '1', 10) || 1;
        out.push({
          type: 'line',
          text: txt,
          styleKind: lvl === 1 ? 'heading1' : lvl === 2 ? 'heading2' : 'heading3',
          fontSize: Math.max(13, 22 - lvl * 2),
          bold: true,
          italic: false,
          allCaps: txt.length >= 4 && txt === txt.toUpperCase() && /[A-Z]/.test(txt),
          centered: false,
          isList: false,
          numId: '',
          listFmt: null,
          ilvl: 0,
          indentTwips: 0,
        });
      } else if (ln === 'p') {
        const txt = cleanLine(el.textContent);
        if (!txt) continue;
        const inList = Boolean(el.parentNode && docxLocalName(el.parentNode) === 'list-item');
        out.push({
          type: 'line',
          text: txt,
          styleKind: inList ? 'list' : 'normal',
          fontSize: 11,
          bold: false,
          italic: false,
          allCaps: txt.length >= 4 && txt === txt.toUpperCase() && /[A-Z]/.test(txt),
          centered: false,
          isList: inList,
          numId: '',
          listFmt: inList ? 'bullet' : null,
          ilvl: inList ? 1 : 0,
          indentTwips: 0,
        });
      }
    }
    return out;
  }

  function sortDocxBlocksIntoCampSlides(rawBlocks, fileName, opts = {}) {
    const skipAutoCover = Boolean(opts && opts.skipAutoCover);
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

    // Helper regexes for diverse church / camp document formats
    const SLIDE_MARKER_RE = /^(?:\[)?slide\s*#?\s*\d+(?:\s*[-–—:|]\s*(.*))?(?:\])?$/i;
    const COVER_TITLE_LABEL_RE = /^(?:message\s+title|sermon\s+title|talk\s+title|session\s+title|title|topic)\s*[:\-–—]\s*(.+)$/i;
    const COVER_KICKER_LABEL_RE = /^(?:event|camp|series|session|empowerment|track|workshop)\s*[:\-–—]\s*(.+)$/i;
    const COVER_SUB_LABEL_RE = /^(?:speaker|preacher|teacher|facilitator|host|theme|subtitle|date|venue)\s*[:\-–—]\s*(.+)$/i;
    const CALLOUT_LABEL_RE =
      /^(big\s+idea|main\s+idea|key\s+truth|core\s+truth|bottom\s+line|one\s+thing|remember|takeaway|declaration|closing\s+challenge|challenge|prayer|action\s+step|key\s+quote)\s*[:\-–—]\s*(.+)$/i;

    function extractMidParagraphScripture(text) {
      const t = cleanLine(text);
      const refM = t.match(BIBLE_REF_RE);
      if (!refM) return null;
      // Look for a quoted passage (>= 20 chars) inside the same paragraph
      const quoteM = t.match(/[“"]([^”"]{20,650})[”"]/);
      if (!quoteM) return null;
      const verseText = cleanLine(quoteM[1]);
      const verseRef = cleanLine(refM[0]);
      const startIdx = Math.min(refM.index || 0, quoteM.index || 0);
      const endIdx = Math.max((refM.index || 0) + refM[0].length, (quoteM.index || 0) + quoteM[0].length);
      const before = cleanLine(t.slice(0, startIdx)).replace(/[\s,:\-–—(]+$/, '');
      const after = cleanLine(t.slice(endIdx)).replace(/^[\s,.;:\-–—)]+/, '');
      // Only keep preceding text if it's a complete sentence (drop dangling lead-ins like "As Paul says in")
      const keepBefore = before.length >= 24 && /[.!?]["”’']?$/.test(before) ? before : '';
      const keepAfter = after.length >= 20 ? after : '';
      const commentary = cleanLine([keepBefore, keepAfter].filter(Boolean).join(' '));
      return {
        verseText: `“${verseText}”`,
        verseRef,
        commentary,
      };
    }

    // Check if document has explicit visual/structural hierarchy (headings, bold headers, lists, numbering, labels, Slide N markers)
    let hasExplicitStructure = false;
    for (const blk of rawBlocks) {
      if (blk.type !== 'line' || !blk.text) continue;
      const t = cleanLine(blk.text);
      if (
        blk.styleKind === 'title' ||
        blk.styleKind === 'heading1' ||
        blk.styleKind === 'heading2' ||
        blk.styleKind === 'heading3' ||
        blk.isList ||
        BULLET_STRIP_RE.test(t) ||
        SLIDE_MARKER_RE.test(t) ||
        MAIN_PREFIX_RE.test(t) ||
        MAIN_META_LABEL_WITH_BODY_RE.test(t) ||
        MAIN_META_LABEL_STANDALONE_RE.test(t) ||
        SUB_LABEL_WITH_BODY_RE.test(t) ||
        SUB_LABEL_STANDALONE_RE.test(t) ||
        SUB_DECIMAL_RE.test(t) ||
        SUB_ALPHA_RE.test(t) ||
        SCRIPTURE_LABEL_STANDALONE_RE.test(t) ||
        COVER_TITLE_LABEL_RE.test(t) ||
        COVER_TITLE_STANDALONE_RE.test(t) ||
        CALLOUT_LABEL_RE.test(t) ||
        CALLOUT_STANDALONE_RE.test(t) ||
        (blk.bold && t.length <= 105) ||
        (blk.fontSize || bodySize) >= bodySize * 1.18
      ) {
        hasExplicitStructure = true;
        break;
      }
    }

    // Track standalone label lines (e.g. "Main Point 1:" on line 1 -> promotes line 2!),
    // active numbered main-point context, and gap boundaries for plain-text short-heading lookahead
    let pendingLabel = null; // { kind: 'heading'|'bullet'|'scripture'|'title'|'subtitle'|'callout', numHint?, kicker? }
    let insideNumberedMain = false;
    let afterGap = true;

    // Helper: peek at the next non-empty line block before a break/gap to see if current short unformatted line is a topic heading
    function peekNextLineInSameChunk(fromIndex) {
      for (let k = fromIndex + 1; k < rawBlocks.length; k++) {
        const nb = rawBlocks[k];
        if (nb.type === 'break' || nb.type === 'gap') return null;
        if (nb.type === 'line' && cleanLine(nb.text)) return nb;
      }
      return null;
    }

    for (let bi = 0; bi < rawBlocks.length; bi++) {
      const blk = rawBlocks[bi];
      if (blk.type === 'break') {
        tokens.push({ kind: 'break' });
        justSawTitle = false;
        pendingLabel = null;
        insideNumberedMain = false;
        afterGap = true;
        continue;
      }
      if (blk.type === 'gap') {
        afterGap = true;
        // For completely unformatted plain-text documents with zero structure/numbering/labels, blank gaps separate slides
        if (!hasExplicitStructure) {
          tokens.push({ kind: 'break' });
          justSawTitle = false;
        }
        continue;
      }

      const rawText = cleanLine(blk.text);
      if (!rawText) continue;
      const wasAfterGap = afterGap;
      afterGap = false;

      // Explicit "Slide 1", "SLIDE 2: Scripture", "[Slide 3]" markers act as authoritative slide breaks!
      const slideM = rawText.match(SLIDE_MARKER_RE);
      if (slideM) {
        const hint = cleanLine(slideM[1] || '');
        tokens.push({ kind: 'break', hint });
        justSawTitle = false;
        pendingLabel = null;
        insideNumberedMain = false;
        continue;
      }

      if (isSlideNumberNoise(rawText)) continue;
      if (DOCX_DIVIDER_RE.test(rawText)) {
        tokens.push({ kind: 'break' });
        justSawTitle = false;
        pendingLabel = null;
        insideNumberedMain = false;
        continue;
      }

      const hadManualBullet = BULLET_STRIP_RE.test(rawText);
      let text = stripBullet(rawText);
      if (!text) continue;

      // 0) Consume pending standalone label from immediately preceding line (e.g. "Main Point 1:\nWalk in Faith")
      if (pendingLabel) {
        const pl = pendingLabel;
        pendingLabel = null;
        if (pl.kind === 'title') {
          tokens.push({ kind: 'title', text, raw: blk });
          seenFirstLine = true;
          justSawTitle = true;
          continue;
        }
        if (pl.kind === 'subtitle') {
          tokens.push({ kind: 'subtitle', text, raw: blk });
          seenFirstLine = true;
          continue;
        }
        if (pl.kind === 'callout') {
          tokens.push({ kind: 'callout', kicker: pl.kicker || 'KEY TRUTH', text, raw: blk });
          seenFirstLine = true;
          justSawTitle = false;
          continue;
        }
        if (pl.kind === 'heading') {
          const cleanH = pl.numHint && !/^\d{1,2}[\.\)]\s+/.test(text) ? `${pl.numHint}. ${text}` : text;
          tokens.push({ kind: 'heading', level: 2, text: cleanH, raw: blk });
          seenFirstLine = true;
          justSawTitle = false;
          insideNumberedMain = true;
          continue;
        }
        if (pl.kind === 'bullet') {
          tokens.push({ kind: 'bullet', text, raw: blk });
          seenFirstLine = true;
          justSawTitle = false;
          continue;
        }
        if (pl.kind === 'scripture') {
          const scNext = splitInlineScripture(text);
          if (scNext && !scNext.standalone && scNext.verseText.length >= 16) {
            tokens.push({
              kind: 'scripture',
              verseText: scNext.verseText,
              verseRef: scNext.verseRef,
              kicker: (pl.kicker || scNext.label || 'KEY SCRIPTURE').toUpperCase(),
            });
            seenFirstLine = true;
            justSawTitle = false;
            continue;
          }
          if ((scNext && scNext.standalone) || isLikelyBibleRef(text)) {
            tokens.push({
              kind: 'verse_ref',
              text: scNext && scNext.verseRef ? scNext.verseRef : text,
              label: pl.kicker || 'KEY SCRIPTURE',
            });
            seenFirstLine = true;
            justSawTitle = false;
            continue;
          }
          // Even if the next line is verse text without ref on that line, emit as quote so a trailing ref on the next line pairs cleanly!
          tokens.push({ kind: 'quote', text, raw: blk });
          seenFirstLine = true;
          justSawTitle = false;
          continue;
        }
      }

      // Check standalone label-only lines (nothing after the colon/label — classifies the very next line!)
      if (!hadManualBullet) {
        if (COVER_TITLE_STANDALONE_RE.test(text) && !seenFirstLine) {
          pendingLabel = { kind: 'title' };
          continue;
        }
        if (COVER_SUB_STANDALONE_RE.test(text) && (!seenFirstLine || justSawTitle)) {
          pendingLabel = { kind: 'subtitle' };
          continue;
        }
        if (SCRIPTURE_LABEL_STANDALONE_RE.test(text)) {
          const cleanK = text.replace(/[:\-–—]+$/, '').trim().toUpperCase();
          pendingLabel = { kind: 'scripture', kicker: cleanK || 'KEY SCRIPTURE' };
          continue;
        }
        const callStandM = text.match(CALLOUT_STANDALONE_RE);
        if (callStandM) {
          pendingLabel = { kind: 'callout', kicker: callStandM[1].toUpperCase() };
          continue;
        }
        if (SUB_LABEL_STANDALONE_RE.test(text)) {
          pendingLabel = { kind: 'bullet' };
          continue;
        }
        if (MAIN_META_LABEL_STANDALONE_RE.test(text)) {
          pendingLabel = { kind: 'heading', numHint: extractOrdinalOrNumber(text) };
          continue;
        }
      }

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

      // Explicit opening metadata labels (Title:, Speaker:, Session:, Theme:, etc.)
      if (!seenFirstLine || justSawTitle) {
        const titleLbl = text.match(COVER_TITLE_LABEL_RE);
        if (titleLbl && titleLbl[1].length <= 130) {
          tokens.push({ kind: 'title', text: cleanLine(titleLbl[1]), raw: blk });
          seenFirstLine = true;
          justSawTitle = true;
          continue;
        }
        const kickLbl = text.match(COVER_KICKER_LABEL_RE);
        if (kickLbl && kickLbl[1].length <= 90) {
          tokens.push({ kind: 'cover_kicker', text: cleanLine(kickLbl[1]), raw: blk });
          continue;
        }
        const subLbl = text.match(COVER_SUB_LABEL_RE);
        if (subLbl && subLbl[1].length <= 120) {
          tokens.push({ kind: 'subtitle', text: cleanLine(subLbl[1]), raw: blk });
          if (seenFirstLine) justSawTitle = true;
          continue;
        }
      }

      // Check inline, standalone, or mid-paragraph Bible scripture (including "Bible Verse: John 3:16 - For God so loved...")
      const sc = splitInlineScripture(text);
      if (sc && !sc.standalone && sc.verseText.length >= 18) {
        tokens.push({
          kind: 'scripture',
          verseText: sc.verseText,
          verseRef: sc.verseRef,
          kicker: sc.label ? sc.label.toUpperCase() : 'KEY SCRIPTURE',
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
      const midSc = extractMidParagraphScripture(text);
      if (midSc) {
        if (midSc.commentary) {
          tokens.push({ kind: hadManualBullet || isBulletFmt ? 'bullet' : 'prose', text: midSc.commentary, raw: blk });
        }
        tokens.push({
          kind: 'scripture',
          verseText: midSc.verseText,
          verseRef: midSc.verseRef,
          kicker: 'KEY SCRIPTURE',
        });
        seenFirstLine = true;
        justSawTitle = false;
        continue;
      }

      // Explicit Callout / Big Idea / Key Truth / Takeaway / Declaration labels
      const callM = text.match(CALLOUT_LABEL_RE);
      if (callM && !hadManualBullet && !isBulletFmt) {
        tokens.push({
          kind: 'callout',
          kicker: callM[1].toUpperCase(),
          text: cleanLine(callM[2]),
          raw: blk,
        });
        seenFirstLine = true;
        justSawTitle = false;
        continue;
      }

      // Explicit Sub-Point / Body / Supporting Detail / Explanation labels (works even with ZERO bold/italic/bullets!)
      const subLblM = text.match(SUB_LABEL_WITH_BODY_RE);
      if (subLblM) {
        tokens.push({ kind: 'bullet', text: cleanLine(subLblM[1]), raw: blk });
        seenFirstLine = true;
        justSawTitle = false;
        continue;
      }

      // Explicit Decimal Sub-Numbering ("1.1 ...", "1.2 ...", "2.1 ...") -> ALWAYS Sub-Point!
      const subDecM = text.match(SUB_DECIMAL_RE);
      if (subDecM) {
        tokens.push({ kind: 'bullet', text: cleanLine(subDecM[1]), raw: blk });
        seenFirstLine = true;
        justSawTitle = false;
        continue;
      }

      // Explicit Lowercase / Parenthesized Sub-Lettering ("a. ...", "b) ...", "(a) ...", "(1) ...") -> Sub-Point!
      const subAlphaM = text.match(SUB_ALPHA_RE);
      if (subAlphaM) {
        tokens.push({ kind: 'bullet', text: cleanLine(subAlphaM[1]), raw: blk });
        seenFirstLine = true;
        justSawTitle = false;
        continue;
      }

      // Uppercase outline sub-points ("A. ...", "B. ...") when already inside a numbered Main Point ("1.", "I.", "Main Point")
      if (insideNumberedMain && !isLarger && !blk.bold) {
        const upAlphaM = text.match(UPPER_ALPHA_RE);
        if (upAlphaM) {
          tokens.push({ kind: 'bullet', text: cleanLine(upAlphaM[2]), raw: blk });
          seenFirstLine = true;
          justSawTitle = false;
          continue;
        }
      }

      // Explicit Labeled Main Point ("Main Point 1: ...", "Main First Point: ...", "First Point: ...", "Heading: ...")
      const labeledMain = cleanLabeledMainHeading(text);
      if (labeledMain && !hadManualBullet && !isBulletFmt && labeledMain.text.length <= 150) {
        tokens.push({ kind: 'heading', level: 2, text: labeledMain.text, raw: blk });
        seenFirstLine = true;
        justSawTitle = false;
        insideNumberedMain = true;
        continue;
      }

      // Opening Title detection (do NOT swallow a numbered Main Point "1. ..." OR an unformatted heading followed directly by a body paragraph!)
      const nextChunkLine = !seenFirstLine ? peekNextLineInSameChunk(bi) : null;
      const directlyFollowedByBodyProse =
        nextChunkLine &&
        !blk.bold &&
        !isLarger &&
        !blk.centered &&
        blk.styleKind === 'normal' &&
        cleanLine(nextChunkLine.text).length >= 90 &&
        !COVER_SUB_LABEL_RE.test(cleanLine(nextChunkLine.text));

      if (
        !seenFirstLine &&
        !directlyFollowedByBodyProse &&
        !MAIN_PREFIX_RE.test(text) &&
        !DOCX_SECTION_LABEL_RE.test(text) &&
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
            (blk.centered || blk.italic || (!wasAfterGap && text.length <= 72))))
      ) {
        tokens.push({ kind: 'subtitle', text, raw: blk });
        continue;
      }

      seenFirstLine = true;
      justSawTitle = false;

      // Explicit Title / Heading styles
      if (blk.styleKind === 'title' || blk.styleKind === 'heading1') {
        tokens.push({ kind: 'heading', level: 1, text, raw: blk });
        insideNumberedMain = true;
        continue;
      }
      if (blk.styleKind === 'heading2' || blk.styleKind === 'heading3') {
        tokens.push({ kind: 'heading', level: blk.styleKind === 'heading2' ? 2 : 3, text, raw: blk });
        insideNumberedMain = true;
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
        insideNumberedMain = true;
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
        (MAIN_PREFIX_RE.test(text) && text.length <= 145) ||
        (DOCX_SECTION_LABEL_RE.test(text) && text.length <= 95) ||
        (isMuchLarger && text.length <= 130) ||
        (isLarger && blk.bold && text.length <= 130) ||
        (blk.bold && !endsLikeLongSentence && text.length <= 105) ||
        (blk.allCaps && text.length >= 4 && text.length <= 95)
      ) {
        tokens.push({ kind: 'heading', level: isMuchLarger ? 1 : 2, text, raw: blk });
        insideNumberedMain = MAIN_PREFIX_RE.test(text);
        continue;
      }

      // ULTRA-SMART PLAIN-TEXT HEURISTIC (Zero bold, zero italic, zero labels!):
      // If a short title-like line appears after a blank line gap and is immediately followed
      // by a longer explanation/body paragraph or bullet, promote it to a Main Point heading!
      if (wasAfterGap && text.length >= 4 && text.length <= 72 && !/[.,;]$/.test(text)) {
        const nextBlk = peekNextLineInSameChunk(bi);
        if (nextBlk) {
          const nextClean = cleanLine(nextBlk.text);
          const nextIsSubLike =
            BULLET_STRIP_RE.test(nextClean) ||
            SUB_LABEL_WITH_BODY_RE.test(nextClean) ||
            SUB_DECIMAL_RE.test(nextClean) ||
            SUB_ALPHA_RE.test(nextClean) ||
            nextClean.length >= Math.max(52, Math.round(text.length * 1.35));
          if (nextIsSubLike && !MAIN_PREFIX_RE.test(nextClean) && !isLikelyBibleRef(nextClean)) {
            tokens.push({ kind: 'heading', level: 2, text, raw: blk });
            insideNumberedMain = false;
            continue;
          }
        }
      }

      // Paragraph with a strong inline bold lead-in phrase (e.g. "**Walk by faith.** Trust God even when...")
      if (blk.leadBold && blk.leadRest && !hadManualBullet && !isBulletFmt) {
        tokens.push({ kind: 'heading', level: 2, text: blk.leadBold, raw: blk });
        tokens.push({ kind: 'bullet', text: blk.leadRest, raw: blk });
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
    // Consume any leading break / cover_kicker / title metadata to assemble a clean Cover Slide (Slide 1)
    let coverKicker = '';
    while (cursor < paired.length && (paired[cursor].kind === 'break' || paired[cursor].kind === 'cover_kicker')) {
      if (paired[cursor].kind === 'cover_kicker') coverKicker = paired[cursor].text.toUpperCase();
      cursor++;
    }

    if (cursor < paired.length && paired[cursor].kind === 'title') {
      const coverItems = [{ role: 'main', text: paired[cursor].text }];
      cursor++;
      let coverSubCount = 0;
      while (cursor < paired.length && coverSubCount < 4) {
        const tk = paired[cursor];
        if (tk.kind === 'cover_kicker') {
          if (!coverKicker) coverKicker = tk.text.toUpperCase();
          cursor++;
        } else if (tk.kind === 'subtitle') {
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
      pushSlide('cover', coverKicker, coverItems);
    } else if (!skipAutoCover && cursor < paired.length && paired[cursor].kind !== 'scripture' && paired[cursor].kind !== 'heading') {
      // Document didn't have an explicit cover title — create a clean Camp Cover Slide from filename
      pushSlide('cover', coverKicker || 'YOUTH IGNITE 2026', [{ role: 'main', text: cleanDocTitle || 'CAMP MESSAGE' }]);
    }

    // Track current open section while walking remaining tokens
    let activeHeading = null;
    let activeKicker = '';
    let activeSubs = [];
    let activeVerses = [];
    let pointCounter = 0;
    let looseProse = [];
    let pendingHintKicker = '';
    let parentSectionKicker = '';

    function flushLooseProse() {
      if (!looseProse.length) return;
      const useKicker = pendingHintKicker;
      pendingHintKicker = '';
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
          pushSlide('statement', useKicker, [{ role: 'main', text: head }]);
        } else {
          const items = [{ role: 'main', text: head }];
          for (const s of subs) items.push({ role: 'sub', text: s });
          pushSlide('points', useKicker, items);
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
            pushSlide('scripture', pendingHintKicker || 'KEY SCRIPTURE', [{ role: 'verse', text: vr }]);
          }
          activeVerses = [];
          pendingHintKicker = '';
        }
      }
    }

    for (let i = cursor; i < paired.length; i++) {
      const tk = paired[i];
      if (tk.kind === 'break') {
        flushSection();
        pendingHintKicker = tk.hint ? tk.hint.toUpperCase().slice(0, 42) : '';
        continue;
      }

      if (tk.kind === 'callout') {
        flushSection();
        const k = tk.kicker || pendingHintKicker || 'KEY TRUTH';
        pendingHintKicker = '';
        const chunks = chunkLongText(tk.text, 210);
        chunks.forEach((ch, ci) => {
          pushSlide(
            'statement',
            chunks.length > 1 ? `${k} (${ci + 1}/${chunks.length})` : k,
            [{ role: 'main', text: ch }]
          );
        });
        continue;
      }

      if (tk.kind === 'scripture') {
        const resumeHeading = activeHeading;
        const resumeKicker = activeKicker;
        const hadSubsBefore = activeSubs.length > 0;
        flushSection();
        pushScriptureSlides(tk.verseText, tk.verseRef, tk.kicker || pendingHintKicker || 'KEY SCRIPTURE');
        pendingHintKicker = '';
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
        // Multi-level hierarchy: if a level-1 section header is immediately followed by a level-2 sub-heading,
        // emit the level-1 header as a clean Section Divider slide and carry its context to child slides!
        const nextTk = paired[i + 1];
        if (tk.level === 1 && nextTk && nextTk.kind === 'heading' && nextTk.level >= 2) {
          const secKicker = deriveCampKicker(tk.text, 0) || pendingHintKicker || 'SECTION';
          pendingHintKicker = '';
          pushSlide('statement', secKicker, [{ role: 'main', text: tk.text }]);
          parentSectionKicker = tk.text.length <= 36 ? tk.text.toUpperCase() : secKicker;
          continue;
        }
        if (tk.level === 1) parentSectionKicker = '';
        if (!DOCX_SECTION_LABEL_RE.test(tk.text)) pointCounter++;
        activeHeading = tk.text;
        const derived = deriveCampKicker(tk.text, pointCounter);
        activeKicker =
          pendingHintKicker ||
          (tk.level >= 2 && parentSectionKicker
            ? `${parentSectionKicker}${derived ? ' · ' + derived : ''}`
            : derived);
        pendingHintKicker = '';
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
    report('Opening Word (.docx) document...');
    const buf = await file.arrayBuffer();
    const u8 = new Uint8Array(buf);
    const parser = new DOMParser();

    // 1. Handle non-ZIP documents saved/renamed with a .docx extension!
    const isZip = u8.byteLength >= 4 && u8[0] === 0x50 && u8[1] === 0x4b;
    if (!isZip) {
      // OLE2 Compound Document (legacy .doc OR password-protected encrypted .docx)
      if (u8.byteLength >= 4 && u8[0] === 0xd0 && u8[1] === 0xcf && u8[2] === 0x11 && u8[3] === 0xe0) {
        const asciiSample = new TextDecoder('latin1').decode(u8.subarray(0, Math.min(u8.byteLength, 32768)));
        if (asciiSample.includes('EncryptedPackage') || asciiSample.includes('E\x00n\x00c\x00r\x00y\x00p\x00t\x00e\x00d')) {
          throw new Error('This .docx file is password-protected/encrypted. Remove the password in Word and save again.');
        }
        throw new Error('This file is an older binary Word (.doc) file renamed to .docx. Open it in Word or Google Docs and Save As .docx.');
      }

      const rawStr = decodeXmlBytes(u8);
      const trimmed = rawStr.trimStart();
      let rawBlocks = [];
      if (/^\{\\rtf/i.test(trimmed)) {
        report('Detected RTF document inside .docx — converting to camp slides...');
        rawBlocks = extractBlocksFromRtfString(trimmed);
      } else if (/^(?:<!doctype\s+html|<html\b|<meta\b|<div\b|<p\b|<h[1-6]\b)/i.test(trimmed)) {
        report('Detected HTML Word document — converting to camp slides...');
        rawBlocks = extractBlocksFromHtmlString(trimmed, parser);
      } else if (/^(?:<\?xml|<pkg:package|<w:worddocument|<worddocument|<w:document)/i.test(trimmed)) {
        report('Detected Flat XML Word document — extracting hierarchy...');
        const xmlDoc = parseXmlSafe(trimmed, parser);
        const body = docxFindFirst(xmlDoc, 'body') || docxFindFirst(xmlDoc, 'document') || xmlDoc.documentElement;
        rawBlocks = body ? extractDocxBodyBlocks(body, new Map(), { getListFmt: () => null }, 11) : [];
        if (rawBlocks.filter((b) => b.type === 'line').length === 0) {
          rawBlocks = extractDocxBlocksFromRawXml(trimmed, new Map(), { getListFmt: () => null }, 11);
        }
      } else if (trimmed.length > 0) {
        // Plain text saved with .docx extension
        return parseTextOutline(trimmed, file.name);
      }

      if (rawBlocks.filter((b) => b.type === 'line').length > 0) {
        return {
          sourceName: file.name,
          sourceType: 'docx',
          slides: sortDocxBlocksIntoCampSlides(rawBlocks, file.name),
        };
      }
      throw new Error('Could not recognize this file as a valid Word (.docx) document.');
    }

    // 2. Standard ZIP-based Office archive
    const { entries, readEntry } = parseZipDirectory(buf);
    const entryNames = Array.from(entries.keys());

    // If someone renamed a .pptx to .docx, automatically parse it as PowerPoint!
    if (entries.has('ppt/presentation.xml') || entryNames.some((k) => /^ppt\/slides\/slide\d+\.xml$/i.test(k))) {
      report('Detected PowerPoint content — switching to PPTX restyler...');
      return await parsePptxFile(file, report);
    }

    // If someone renamed an OpenDocument (.odt) to .docx, parse content.xml!
    if (!entryNames.some((k) => /word\/document/i.test(k)) && entries.has('content.xml')) {
      const odtBytes = await readEntry('content.xml');
      if (odtBytes) {
        report('Detected OpenDocument text — sorting into camp slides...');
        const odtBlocks = extractBlocksFromOdtXml(decodeXmlBytes(odtBytes), parser);
        if (odtBlocks.filter((b) => b.type === 'line').length > 0) {
          return {
            sourceName: file.name,
            sourceType: 'docx',
            slides: sortDocxBlocksIntoCampSlides(odtBlocks, file.name),
          };
        }
      }
    }

    // Locate main document XML path flexibly
    let docPath = '';
    const rootRels = await readEntry('_rels/.rels');
    if (rootRels) {
      const relDoc = parseXmlSafe(decodeXmlBytes(rootRels), parser);
      const rels = docxFindAll(relDoc, 'Relationship');
      for (const r of rels) {
        const type = (docxAttr(r, 'Type') || '').toLowerCase();
        const target = (docxAttr(r, 'Target') || '').replace(/\\/g, '/').replace(/^\/+/, '');
        if (type.includes('officedocument') && target && /\.xml$/i.test(target)) {
          docPath = target;
          break;
        }
      }
    }

    let docBytes = docPath ? await readEntry(docPath) : null;
    if (!docBytes) {
      docPath = 'word/document.xml';
      docBytes = await readEntry(docPath);
    }
    if (!docBytes) {
      // Search any document*.xml entry inside the archive
      const candidate = entryNames.find((k) => /(?:^|\/)document\d*\.xml$/i.test(k));
      if (candidate) {
        docPath = candidate;
        docBytes = await readEntry(candidate);
      }
    }

    report('Reading Word styles & numbering...');
    const stylesBytes = await readEntry('word/styles.xml');
    const numberingBytes = await readEntry('word/numbering.xml');
    const { styles, docDefaultSize } = parseDocxStyles(stylesBytes, parser);
    const numbering = parseDocxNumbering(numberingBytes, parser);

    let rawBlocks = [];
    let xmlDoc = null;
    let docXmlStr = '';

    if (docBytes && docBytes.byteLength > 0) {
      report('Extracting paragraphs, headings & scriptures...');
      docXmlStr = decodeXmlBytes(docBytes);
      xmlDoc = parseXmlSafe(docXmlStr, parser);

      const body =
        docxFindFirst(xmlDoc, 'body') ||
        docxFindFirst(xmlDoc, 'document') ||
        xmlDoc.documentElement;

      if (body) {
        rawBlocks = extractDocxBodyBlocks(body, styles, numbering, docDefaultSize);
      }

      // Check for <w:altChunk> embedded HTML/text chunks inside the .docx
      const altChunks = docxFindAll(xmlDoc, 'altChunk');
      if (altChunks.length > 0) {
        const docRelsPath = docPath.replace(/([^/]+)$/, '_rels/$1.rels');
        const docRelsBytes = await readEntry(docRelsPath) || (await readEntry('word/_rels/document.xml.rels'));
        const relMap = new Map();
        if (docRelsBytes) {
          const dRelDoc = parseXmlSafe(decodeXmlBytes(docRelsBytes), parser);
          for (const r of docxFindAll(dRelDoc, 'Relationship')) {
            const id = docxAttr(r, 'Id');
            const tgt = (docxAttr(r, 'Target') || '').replace(/\\/g, '/').replace(/^\/+/, '');
            if (id && tgt) relMap.set(id, tgt.startsWith('word/') ? tgt : 'word/' + tgt);
          }
        }
        for (const ac of altChunks) {
          const rid = docxAttr(ac, 'id');
          const chunkPath = rid && relMap.get(rid);
          const chunkBytes = chunkPath ? await readEntry(chunkPath) : null;
          if (!chunkBytes) continue;
          const chunkStr = decodeXmlBytes(chunkBytes);
          if (/<\s*(?:html|body|p|div|h[1-6]|li)\b/i.test(chunkStr)) {
            rawBlocks.push(...extractBlocksFromHtmlString(chunkStr, parser));
          } else if (/^\{\\rtf/i.test(chunkStr.trimStart())) {
            rawBlocks.push(...extractBlocksFromRtfString(chunkStr));
          } else {
            chunkStr.split(/\r?\n/).forEach((l) => {
              const cl = cleanLine(l);
              if (cl) {
                rawBlocks.push({
                  type: 'line',
                  text: cl,
                  styleKind: 'normal',
                  fontSize: docDefaultSize,
                  bold: false,
                  italic: false,
                  allCaps: false,
                  centered: false,
                  isList: false,
                  numId: '',
                  listFmt: null,
                  ilvl: 0,
                  indentTwips: 0,
                });
              }
            });
          }
        }
      }

      // Fallback 1: If DOM extraction yielded no lines (e.g. heavily malformed XML), use direct raw-XML extractor!
      if (rawBlocks.filter((b) => b.type === 'line').length === 0) {
        rawBlocks = extractDocxBlocksFromRawXml(docXmlStr, styles, numbering, docDefaultSize);
      }
    }

    // Fallback 2: Scan any embedded HTML/RTF/XML parts inside word/ (e.g. afchunk, headers, footnotes, or alternate xml)
    if (rawBlocks.filter((b) => b.type === 'line').length === 0) {
      for (const k of entryNames) {
        if (/^word\/.*\.(?:html?|xhtml|mht)$/i.test(k)) {
          const b = await readEntry(k);
          if (b) rawBlocks.push(...extractBlocksFromHtmlString(decodeXmlBytes(b), parser));
        } else if (/^word\/.*\.xml$/i.test(k) && !/styles|numbering|settings|fontTable|theme|webSettings|rels/i.test(k)) {
          const b = await readEntry(k);
          if (b) rawBlocks.push(...extractDocxBlocksFromRawXml(decodeXmlBytes(b), styles, numbering, docDefaultSize));
        }
      }
    }

    if (rawBlocks.filter((b) => b.type === 'line').length === 0) {
      throw new Error(
        'No readable text was found inside this .docx file (it may contain only scanned images or be empty).'
      );
    }

    report('Sorting into camp-look multi-slide deck...');
    const slides = sortDocxBlocksIntoCampSlides(rawBlocks, file.name);
    const stats = { cover: 0, scripture: 0, points: 0, statement: 0 };
    for (const s of slides) {
      if (stats[s.layout] !== undefined) stats[s.layout]++;
    }

    return {
      sourceName: file.name,
      sourceType: 'docx',
      slides,
      stats,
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
