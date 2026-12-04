/* VehicleWordEngine v1.1 — 保留原 DOCX ZIP、表格與預填文字，只填入已辨識的照片格。 */
(function (global) {
  'use strict';

  const NS = Object.freeze({
    w: 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
    r: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
    rel: 'http://schemas.openxmlformats.org/package/2006/relationships',
    ct: 'http://schemas.openxmlformats.org/package/2006/content-types',
    wp: 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
    a: 'http://schemas.openxmlformats.org/drawingml/2006/main',
    pic: 'http://schemas.openxmlformats.org/drawingml/2006/picture',
    xmlns: 'http://www.w3.org/2000/xmlns/'
  });
  const STAGES = Object.freeze(['前', '中', '後']);
  // 使用者指定的 Word 圖片尺寸；張數與原圖比例不改變這兩組尺寸。
  const PHOTO_SIZES = Object.freeze({
    head: Object.freeze({widthCm:5.32, heightCm:4.00}),
    repair: Object.freeze({widthCm:5.50, heightCm:4.13})
  });
  const LIMITS = Object.freeze({
    maxTemplateBytes: 30 * 1024 * 1024,
    maxUncompressedBytes: 128 * 1024 * 1024,
    maxXmlBytes: 12 * 1024 * 1024,
    maxZipEntries: 2500,
    maxItems: 500,
    maxPhotos: 500,
    maxPhotoBytes: 20 * 1024 * 1024,
    maxTotalPhotoBytes: 200 * 1024 * 1024,
    maxImageDimension: 30000,
    maxContinuationRows: 1000,
    photosPerCell: 2,
    cellPaddingCm: 0.4
  });
  const DOC_PATH = 'word/document.xml';
  const REL_PATH = 'word/_rels/document.xml.rels';
  const CT_PATH = '[Content_Types].xml';
  const WORD_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

  class WordEngineError extends Error {
    constructor(code, message, details) {
      super(message);
      this.name = 'WordEngineError';
      this.code = code;
      this.details = details || null;
    }
  }
  function fail(code, message, details) { throw new WordEngineError(code, message, details); }
  function warn(list, value) { if (!list.includes(value)) list.push(value); }
  function bytesOf(input) {
    if (input instanceof ArrayBuffer) return new Uint8Array(input);
    if (ArrayBuffer.isView(input)) return new Uint8Array(input.buffer, input.byteOffset, input.byteLength);
    fail('INVALID_INPUT', '請提供 Word 檔案的 ArrayBuffer 或 Uint8Array。');
  }
  function elements(parent, ns, local) { return Array.from(parent.getElementsByTagNameNS(ns, local)); }
  function children(parent, local) {
    return Array.from(parent.childNodes).filter(n => n.nodeType === 1 && n.namespaceURI === NS.w && n.localName === local);
  }
  function first(parent, local) { return children(parent, local)[0] || null; }
  function wAttr(node, local) { return node ? node.getAttributeNS(NS.w, local) : ''; }
  function wSet(node, local, value) { node.setAttributeNS(NS.w, 'w:' + local, String(value)); }
  function integer(value, fallback) { const n = Number(value); return Number.isFinite(n) && n > 0 ? n : fallback; }
  function normalize(value) { return String(value || '').normalize('NFKC').replace(/\s+/g, '').trim(); }
  function cellText(cell) {
    return elements(cell, NS.w, 'p').filter(p => {
      let n = p.parentNode;
      while (n && n !== cell) { if (n.namespaceURI === NS.w && n.localName === 'tc') return false; n = n.parentNode; }
      return n === cell;
    }).map(p => elements(p, NS.w, 't').map(t => t.textContent).join('')).join('\n').trim();
  }
  function parseXml(text, label) {
    if (text.length > LIMITS.maxXmlBytes) fail('XML_TOO_LARGE', label + ' 超過 XML 大小上限。');
    if (/<!DOCTYPE/i.test(text)) fail('INVALID_XML', label + ' 含不支援的 DOCTYPE。');
    const doc = new global.DOMParser().parseFromString(text, 'application/xml');
    if (!doc.documentElement || doc.getElementsByTagName('parsererror').length || elements(doc, 'http://www.mozilla.org/newlayout/xml/parsererror.xml', 'parsererror').length) {
      fail('INVALID_XML', label + ' 的 XML 無法解析。');
    }
    return doc;
  }
  function serialize(doc) { return new global.XMLSerializer().serializeToString(doc); }
  function fingerprint(text) {
    let hash = 2166136261;
    for (let i = 0; i < text.length; i++) hash = Math.imul(hash ^ text.charCodeAt(i), 16777619);
    return 'v1-' + text.length + '-' + (hash >>> 0).toString(16);
  }
  // 在解壓縮之前依 ZIP central directory 檢查總大小，避免行動裝置無限制配置記憶體。
  function checkZip(bytes) {
    if (!bytes.length || bytes.length > LIMITS.maxTemplateBytes) fail('TEMPLATE_SIZE_LIMIT', 'Word 檔案必須小於 30 MB。');
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    let eocd = -1;
    for (let i = bytes.length - 22; i >= Math.max(0, bytes.length - 65557); i--) {
      if (view.getUint32(i, true) === 0x06054b50 && i + 22 + view.getUint16(i + 20, true) === bytes.length) { eocd = i; break; }
    }
    if (eocd < 0) fail('INVALID_DOCX', '不是完整的 DOCX ZIP 檔案。');
    const count = view.getUint16(eocd + 10, true);
    const offset = view.getUint32(eocd + 16, true);
    if (view.getUint16(eocd + 4, true) || view.getUint16(eocd + 6, true) || count === 65535 || offset === 0xffffffff) fail('UNSUPPORTED_ZIP', '不支援分卷或 ZIP64 Word 檔案。');
    if (count > LIMITS.maxZipEntries) fail('ZIP_ENTRY_LIMIT', 'Word 檔案的內部檔案數超過上限。');
    let pos = offset, total = 0;
    for (let i = 0; i < count; i++) {
      if (pos + 46 > eocd || view.getUint32(pos, true) !== 0x02014b50) fail('INVALID_DOCX', 'Word ZIP 目錄不完整。');
      if (view.getUint16(pos + 8, true) & 1) fail('ENCRYPTED_DOCX', '請使用未加密的 DOCX 檔案。');
      total += view.getUint32(pos + 24, true);
      if (total > LIMITS.maxUncompressedBytes) fail('ZIP_SIZE_LIMIT', 'Word 檔案解壓縮後超過 128 MB。');
      pos += 46 + view.getUint16(pos + 28, true) + view.getUint16(pos + 30, true) + view.getUint16(pos + 32, true);
    }
    if (pos > eocd) fail('INVALID_DOCX', 'Word ZIP 目錄超出檔案範圍。');
  }
  async function openTemplate(input) {
    if (!global.JSZip || !global.DOMParser || !global.XMLSerializer) fail('DEPENDENCY_MISSING', '請先載入 JSZip，並使用支援 DOMParser 的瀏覽器。');
    const bytes = bytesOf(input);
    checkZip(bytes);
    let zip;
    try { zip = await global.JSZip.loadAsync(bytes); } catch (e) { fail('INVALID_DOCX', '無法開啟 Word 檔案：' + e.message); }
    if (!zip.file(DOC_PATH) || !zip.file(CT_PATH)) fail('INVALID_DOCX', '找不到 DOCX 主文件或內容型別。');
    const sourceXml = await zip.file(DOC_PATH).async('string');
    const doc = parseXml(sourceXml, DOC_PATH);
    if (doc.documentElement.namespaceURI !== NS.w || doc.documentElement.localName !== 'document') fail('UNSUPPORTED_WORD_NAMESPACE', '目前支援標準 DOCX WordprocessingML，請以 Word 另存為一般 .docx。');
    return {zip, doc, sourceXml};
  }
  function rowLayout(row) {
    let cursor = integer(wAttr(first(first(row, 'trPr') || row, 'gridBefore'), 'val'), 0);
    return children(row, 'tc').map((cell, index) => {
      const span = integer(wAttr(first(first(cell, 'tcPr') || cell, 'gridSpan'), 'val'), 1);
      const entry = {cell, index, start: cursor, end: cursor + span, span};
      cursor += span;
      return entry;
    });
  }
  function headerOf(row) {
    const stages = {};
    rowLayout(row).forEach(entry => {
      const match = /^維修([前中後])(?:照片)?$/.exec(normalize(cellText(entry.cell)));
      if (match) stages[match[1]] = entry;
    });
    return STAGES.every(s => stages[s]) ? stages : null;
  }
  function mappedCells(row, header) {
    const layout = rowLayout(row), map = {};
    for (const stage of STAGES) {
      const exact = layout.find(e => e.start === header[stage].start && e.end === header[stage].end);
      if (!exact) return null;
      map[stage] = exact.index;
    }
    return map;
  }
  function normalizeCarText(text) {
    return String(text || '').normalize('NFKC').replace(/[\u2010-\u2015\u2212\uFE58\uFE63\uFF0D]/g, '-').trim().toUpperCase();
  }
  function carTokens(text) { return Array.from(normalizeCarText(text).matchAll(/(?:^|[^0-9])([0-9]{5})(?![0-9])/g), m => m[1]); }
  function filenameCar(filename) {
    const base = String(filename || '').split(/[\\/]/).pop();
    if (base && !/\.docx$/i.test(base)) fail('UNSUPPORTED_EXTENSION', '請匯入 .docx 檔案；舊版 .doc 請先另存為 .docx。');
    const stem = normalizeCarText(base.replace(/\.docx$/i, ''));
    if (!stem) fail('INVALID_INPUT', '請提供以車號命名的 Word 檔名，例如「60602.docx」。');
    const found = Array.from(new Set(carTokens(stem)));
    if (found.length > 1) fail('AMBIGUOUS_CAR_ID', '檔名包含多個五位車號，請改成「車號.docx」。');
    return found[0] || stem;
  }
  function inspectDocument(doc, sourceXml, filename) {
    const warnings = [], items = [], blankItemRows = [], headSlots = [], fields = [];
    const tables = elements(doc, NS.w, 'tbl');
    const documentCars = new Set();
    const fileCarId = filenameCar(filename);
    let stageHeaderCount = 0;
    tables.forEach((table, tableIndex) => {
      let activeHeader = null;
      children(table, 'tr').forEach((row, rowIndex) => {
        const cells = children(row, 'tc');
        const header = headerOf(row);
        if (header) { activeHeader = header; stageHeaderCount++; return; }
        let isHead = false;
        cells.forEach((cell, cellIndex) => {
          const label = normalize(cellText(cell));
          if (/^車頭(?:照片|相片)$/.test(label)) {
            isHead = true;
            if (cellIndex + 1 < cells.length) {
              for (let i = cellIndex + 1; i < cells.length; i++) headSlots.push({tableIndex, rowIndex, cellIndex: i});
            } else warn(warnings, '車頭照片標籤後找不到照片格，請檢查表格合併方式。');
          }
          if (!activeHeader && label && cellIndex + 1 < cells.length) {
            const value = cellText(cells[cellIndex + 1]);
            if (/軍機號碼|裝備序號|車號/.test(label)) {
              const inline = label.replace(/軍機號碼|裝備序號|車號/g, '').replace(/^[():：\s/、]+|[():：\s/、]+$/g, '');
              const found = Array.from(new Set([...carTokens(inline), ...carTokens(value)]));
              if (found.length > 1) fail('AMBIGUOUS_CAR_ID', 'Word 的車號欄包含多個五位車號。', {tableIndex, rowIndex, cellIndex});
              const fieldCarId = found[0] || normalizeCarText(value || inline);
              if (fieldCarId) documentCars.add(fieldCarId);
              fields.push({label: cellText(cell), value, tableIndex, rowIndex, cellIndex, valueCellIndex: cellIndex + 1});
            } else if (cellIndex % 2 === 0 && !isHead) fields.push({label: cellText(cell), value, tableIndex, rowIndex, cellIndex, valueCellIndex: cellIndex + 1});
          }
        });
        if (!activeHeader || isHead) return;
        const stageCells = mappedCells(row, activeHeader);
        if (!stageCells) {
          if (cells.some(c => cellText(c))) warn(warnings, '第 ' + (tableIndex + 1) + ' 表第 ' + (rowIndex + 1) + ' 列與維修照片欄不一致，未將其當成維修項目。');
          return;
        }
        const titleCellIndex = cells.findIndex((_, i) => !STAGES.some(s => stageCells[s] === i));
        if (titleCellIndex < 0) return;
        const title = cellText(cells[titleCellIndex]);
        const item = {id: 't' + tableIndex + '-r' + rowIndex, title, tableIndex, rowIndex, titleCellIndex, stageCells};
        (title ? items : blankItemRows).push(item);
      });
    });
    if (documentCars.size > 1) fail('CAR_ID_CONFLICT', 'Word 各表的車號不一致：' + Array.from(documentCars).join('、') + '。');
    const documentCarId = Array.from(documentCars)[0] || '';
    if (documentCarId && fileCarId !== documentCarId) fail('CAR_ID_CONFLICT', '檔名車號 ' + fileCarId + ' 與 Word 車號欄 ' + documentCarId + ' 不一致，請將檔名改成「' + documentCarId + '.docx」後再匯入。', {fileCarId, documentCarId});
    if (items.length + blankItemRows.length > LIMITS.maxItems) fail('ITEM_LIMIT', 'Word 維修項目列超過 500 列。');
    let existingPhotoCount = 0;
    const photoSlots = [...items, ...blankItemRows].flatMap(item => STAGES.map(stage => ({tableIndex:item.tableIndex,rowIndex:item.rowIndex,cellIndex:item.stageCells[stage]}))).concat(headSlots);
    const countedSlots = new Set();
    photoSlots.forEach(slot => {
      const key = slot.tableIndex + ':' + slot.rowIndex + ':' + slot.cellIndex;
      if (countedSlots.has(key)) return;
      countedSlots.add(key);
      const cell = children(children(tables[slot.tableIndex], 'tr')[slot.rowIndex], 'tc')[slot.cellIndex];
      existingPhotoCount += elements(cell, NS.w, 'drawing').length + elements(cell, NS.w, 'pict').length;
    });
    if (existingPhotoCount) warn(warnings, '照片格已有 ' + existingPhotoCount + ' 張照片，請改用照片格空白的 Word，以免覆蓋既有照片。');
    if (!stageHeaderCount) warn(warnings, '找不到同列的「維修前／維修中／維修後」欄位，請檢查 Word 表格。');
    if (!items.length) warn(warnings, 'Word 尚未填寫維修項目名稱；請補上名稱後再分配照片。');
    else if (blankItemRows.length) warn(warnings, '另有 ' + blankItemRows.length + ' 列空白維修項目，未自動命名。');
    if (!headSlots.length) warn(warnings, 'Word 未找到車頭照片格。');
    return {carId: fileCarId, items, headSlots, metadata: {
      sourceFilename: String(filename || ''), fileCarId, documentCarId, fields,
      tableCount: tables.length, stageHeaderCount, blankItemRows, existingPhotoCount,
      templateFingerprint: fingerprint(sourceXml)
    }, warnings};
  }
  async function inspectTemplate(arrayBuffer, filename) {
    const {doc, sourceXml} = await openTemplate(arrayBuffer);
    return inspectDocument(doc, sourceXml, filename);
  }
  function sameMapping(a, b) {
    return a.tableIndex === b.tableIndex && a.rowIndex === b.rowIndex && STAGES.every(s => a.stageCells && a.stageCells[s] === b.stageCells[s]);
  }
  function validatePhotos(photos, itemIds, headSlots) {
    if (!Array.isArray(photos)) fail('INVALID_PHOTOS', '照片清單必須是陣列。');
    if (photos.length > LIMITS.maxPhotos) fail('PHOTO_COUNT_LIMIT', '單次最多放入 500 張照片。');
    const seen = new Set();
    let total = 0;
    return photos.map((photo, i) => {
      if (!photo || photo.id === undefined || photo.id === null || String(photo.id) === '') fail('PHOTO_ID_REQUIRED', '每張照片需要唯一 id。');
      const id = String(photo.id);
      if (seen.has(id)) fail('DUPLICATE_PHOTO_ID', '照片 id 重複：' + id + '。');
      seen.add(id);
      if (![...STAGES, '車頭'].includes(photo.stage)) fail('INVALID_STAGE', '照片的階段必須是前、中、後或車頭。', {photoId: id});
      if (photo.stage === '車頭' ? !headSlots.length : !itemIds.has(photo.itemId)) fail(photo.stage === '車頭' ? 'HEAD_SLOT_MISSING' : 'UNKNOWN_ITEM', photo.stage === '車頭' ? '範本沒有可填入車頭照片的格子。' : '照片未對應到有效維修項目：' + photo.itemId + '。', {photoId: id});
      const data = bytesOf(photo.data);
      if (!data.length || data.length > LIMITS.maxPhotoBytes) fail('PHOTO_SIZE_LIMIT', '單張照片必須小於 20 MB。', {photoId: id});
      total += data.length;
      if (total > LIMITS.maxTotalPhotoBytes) fail('TOTAL_PHOTO_SIZE_LIMIT', '照片總大小超過 200 MB，請先縮圖。');
      const mime = photo.mime === 'image/jpg' ? 'image/jpeg' : photo.mime;
      const jpeg = data.length >= 4 && data[0] === 255 && data[1] === 216 && data[2] === 255;
      const png = data.length >= 24 && [137,80,78,71,13,10,26,10].every((v, n) => data[n] === v);
      if ((mime !== 'image/jpeg' && mime !== 'image/png') || (mime === 'image/jpeg' ? !jpeg : !png)) fail('UNSUPPORTED_IMAGE', '請使用有效的 JPEG 或 PNG 照片。', {photoId: id});
      const width = Number(photo.width), height = Number(photo.height);
      if (!Number.isFinite(width) || !Number.isFinite(height) || width <= 0 || height <= 0 || width > LIMITS.maxImageDimension || height > LIMITS.maxImageDimension) fail('INVALID_IMAGE_DIMENSIONS', '照片寬高必須介於 1 與 30000 像素。', {photoId: id});
      return {id, itemId: photo.itemId, stage: photo.stage, data, mime, width, height, name: String(photo.name || '照片 ' + (i + 1))};
    });
  }
  function create(doc, ns, name, attrs) {
    const node = doc.createElementNS(NS[ns], ns + ':' + name);
    if (attrs) Object.keys(attrs).forEach(k => node.setAttribute(k, String(attrs[k])));
    return node;
  }
  function clearCell(cell) {
    Array.from(cell.childNodes).forEach(n => { if (!(n.nodeType === 1 && n.namespaceURI === NS.w && n.localName === 'tcPr')) cell.removeChild(n); });
  }
  function textIntoCell(cell, text) {
    const doc = cell.ownerDocument;
    const sourceP = elements(cell, NS.w, 'p')[0];
    const sourcePPr = sourceP && first(sourceP, 'pPr');
    const sourceR = sourceP && elements(sourceP, NS.w, 'r')[0];
    const sourceRPr = sourceR && first(sourceR, 'rPr');
    const p = create(doc, 'w', 'p'), r = create(doc, 'w', 'r'), t = create(doc, 'w', 't');
    if (sourcePPr) p.appendChild(sourcePPr.cloneNode(true));
    if (sourceRPr) r.appendChild(sourceRPr.cloneNode(true));
    t.textContent = text; t.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve');
    r.appendChild(t); p.appendChild(r); clearCell(cell); cell.appendChild(p);
  }
  function expandRow(row) {
    const props = first(row, 'trPr');
    if (props) children(props, 'trHeight').forEach(height => { if (wAttr(height, 'hRule') === 'exact') wSet(height, 'hRule', 'atLeast'); });
  }
  function cellWidthCm(table, row, index, warnings) {
    const entry = rowLayout(row)[index];
    const grid = first(table, 'tblGrid');
    const widths = grid ? children(grid, 'gridCol').map(c => integer(wAttr(c, 'w'), 0)) : [];
    let twips = widths.slice(entry.start, entry.end).reduce((a,b) => a+b, 0);
    if (widths.length < entry.end || twips <= 0) {
      const widthNode = first(first(entry.cell, 'tcPr') || entry.cell, 'tcW');
      twips = wAttr(widthNode, 'type') === 'dxa' ? integer(wAttr(widthNode, 'w'), 0) : 0;
    }
    if (!twips) { warn(warnings, '部分照片格缺少固定欄寬，照片仍依指定尺寸放入，請確認 Word 版面。'); return null; }
    const cellMargins = first(first(entry.cell, 'tcPr') || entry.cell, 'tcMar');
    const tableMargins = first(first(table, 'tblPr') || table, 'tblCellMar');
    const marginCm = (physical, logical) => {
      for (const margins of [cellMargins, tableMargins]) {
        if (!margins) continue;
        const side = first(margins, logical) || first(margins, physical);
        if (!side) continue;
        if (wAttr(side, 'type') === 'nil') return 0;
        if (!wAttr(side, 'type') || wAttr(side, 'type') === 'dxa') return Math.max(0, integer(wAttr(side, 'w'), 0)) * 2.54 / 1440;
      }
      return LIMITS.cellPaddingCm / 2;
    };
    return twips * 2.54 / 1440 - marginCm('left','start') - marginCm('right','end');
  }
  function pictureParagraph(doc, photo, rid, drawingId) {
    const size = photo.stage === '車頭' ? PHOTO_SIZES.head : PHOTO_SIZES.repair;
    const cx = Math.round(size.widthCm * 360000), cy = Math.round(size.heightCm * 360000);
    const p = create(doc, 'w', 'p'), pPr = create(doc, 'w', 'pPr');
    const jc = create(doc, 'w', 'jc'); wSet(jc, 'val', 'left'); pPr.appendChild(jc);
    const spacing = create(doc, 'w', 'spacing'); wSet(spacing, 'before', 0); wSet(spacing, 'after', 0); wSet(spacing, 'line', 240); wSet(spacing, 'lineRule', 'auto'); pPr.appendChild(spacing); p.appendChild(pPr);
    const run = create(doc, 'w', 'r'), drawing = create(doc, 'w', 'drawing');
    const inline = create(doc, 'wp', 'inline', {distT: 0, distB: 0, distL: 0, distR: 0});
    inline.appendChild(create(doc, 'wp', 'extent', {cx, cy}));
    inline.appendChild(create(doc, 'wp', 'effectExtent', {l:0,t:0,r:0,b:0}));
    inline.appendChild(create(doc, 'wp', 'docPr', {id:drawingId, name:'相片 ' + drawingId, descr:photo.name}));
    const frame = create(doc, 'wp', 'cNvGraphicFramePr'); frame.appendChild(create(doc, 'a', 'graphicFrameLocks', {noChangeAspect:1})); inline.appendChild(frame);
    const graphic = create(doc, 'a', 'graphic'), data = create(doc, 'a', 'graphicData', {uri:NS.pic});
    const pic = create(doc, 'pic', 'pic'), nv = create(doc, 'pic', 'nvPicPr');
    nv.appendChild(create(doc, 'pic', 'cNvPr', {id:0, name:photo.name})); nv.appendChild(create(doc, 'pic', 'cNvPicPr')); pic.appendChild(nv);
    const fill = create(doc, 'pic', 'blipFill'), blip = create(doc, 'a', 'blip'); blip.setAttributeNS(NS.r, 'r:embed', rid); fill.appendChild(blip);
    const stretch = create(doc, 'a', 'stretch'); stretch.appendChild(create(doc, 'a', 'fillRect')); fill.appendChild(stretch); pic.appendChild(fill);
    const sp = create(doc, 'pic', 'spPr'), xfrm = create(doc, 'a', 'xfrm'); xfrm.appendChild(create(doc, 'a', 'off', {x:0,y:0})); xfrm.appendChild(create(doc, 'a', 'ext', {cx,cy})); sp.appendChild(xfrm);
    const geom = create(doc, 'a', 'prstGeom', {prst:'rect'}); geom.appendChild(create(doc, 'a', 'avLst')); sp.appendChild(geom); pic.appendChild(sp);
    data.appendChild(pic); graphic.appendChild(data); inline.appendChild(graphic); drawing.appendChild(inline); run.appendChild(drawing); p.appendChild(run);
    return p;
  }
  function blankParagraph(doc) { return create(doc, 'w', 'p'); }
  function addContentType(types, extension, mime) {
    const defaults = elements(types, NS.ct, 'Default');
    const existing = defaults.find(n => n.getAttribute('Extension').toLowerCase() === extension);
    if (existing) {
      if (existing.getAttribute('ContentType') !== mime) fail('CONTENT_TYPE_CONFLICT', '原 Word 的 ' + extension + ' 圖片型別設定不正確。');
      return;
    }
    const n = types.createElementNS(NS.ct, 'Default'); n.setAttribute('Extension', extension); n.setAttribute('ContentType', mime); types.documentElement.appendChild(n);
  }
  async function fillTemplate(arrayBuffer, inspection, photos, options) {
    options = options || {};
    const opened = await openTemplate(arrayBuffer);
    const {zip, doc, sourceXml} = opened;
    if (!inspection || !inspection.metadata || !Array.isArray(inspection.items) || inspection.metadata.templateFingerprint !== fingerprint(sourceXml)) fail('TEMPLATE_MISMATCH', '目前的項目清單不屬於這份 Word，請重新匯入。');
    const canonical = inspectDocument(doc, sourceXml, inspection.metadata.sourceFilename);
    if (canonical.metadata.existingPhotoCount) fail('EXISTING_PHOTOS', '原 Word 的照片格已有照片，請改用照片格空白的檔案。');
    if (inspection.carId !== canonical.carId) fail('CAR_ID_CONFLICT', '匯入後的車號被修改，請重新匯入對應車號的 Word。');
    const warnings = canonical.warnings.slice();
    const known = new Map([...canonical.items, ...canonical.metadata.blankItemRows].map(item => [item.id, item]));
    const used = new Set();
    const selectedItems = inspection.items.map(item => {
      const original = known.get(item.id);
      if (!original || !sameMapping(item, original) || used.has(item.id)) fail('INVALID_ITEM_MAPPING', '維修項目的列或照片格對應有誤，請重新匯入。');
      used.add(item.id);
      const title = String(item.title || '').trim();
      if (!title) fail('ITEM_TITLE_REQUIRED', '維修項目尚未命名，請先填寫名稱。', {itemId:item.id});
      if (original.title && title !== original.title) fail('ITEM_TITLE_CHANGED', 'Word 原有維修名稱不可在照片填入時變更，請先修改 Word 再匯入。', {itemId:item.id});
      return Object.assign({}, original, {title});
    });
    if (canonical.items.some(item => !used.has(item.id))) fail('ITEM_MAPPING_INCOMPLETE', 'Word 中已填寫的維修項目不可從匯入清單省略。');
    const checkedPhotos = validatePhotos(photos, used, canonical.headSlots);
    if (!checkedPhotos.length) fail('NO_PHOTOS', '請至少加入一張已分配項目與階段的照片。');
    if (options.maxHeightCm !== undefined) fail('INVALID_OPTIONS', '照片尺寸已固定，請移除 maxHeightCm 設定。');
    const tables = elements(doc, NS.w, 'tbl');
    const rowsByTable = tables.map(t => children(t, 'tr'));
    const relations = zip.file(REL_PATH) ? parseXml(await zip.file(REL_PATH).async('string'), REL_PATH) : parseXml('<Relationships xmlns="' + NS.rel + '"/>', REL_PATH);
    const types = parseXml(await zip.file(CT_PATH).async('string'), CT_PATH);
    if (relations.documentElement.namespaceURI !== NS.rel || types.documentElement.namespaceURI !== NS.ct) fail('INVALID_DOCX', 'Word 的 relationships 或 Content Types 格式無效。');
    const relationIds = new Set(elements(relations, NS.rel, 'Relationship').map(n => n.getAttribute('Id')));
    let nextRid = 1, nextMedia = 1, drawingId = elements(doc, NS.wp, 'docPr').reduce((max,n) => Math.max(max, Number(n.getAttribute('id')) || 0), 0) + 1;
    let photoCount = 0, continuationRows = 0;
    const ensureContinuation = () => { if (++continuationRows > LIMITS.maxContinuationRows) fail('CONTINUATION_LIMIT', '續列數超過 1000 列。'); };
    Object.keys(NS).filter(k => ['w','r','wp','a','pic'].includes(k)).forEach(k => doc.documentElement.setAttributeNS(NS.xmlns, 'xmlns:' + k, NS[k]));
    function putPhotos(cell, list, widthCm) {
      clearCell(cell);
      for (const photo of list) {
        const size = photo.stage === '車頭' ? PHOTO_SIZES.head : PHOTO_SIZES.repair;
        if (widthCm !== null && widthCm + 0.005 < size.widthCm) warn(warnings, (photo.stage === '車頭' ? '車頭' : '維修') + '照片格可用寬度小於 ' + size.widthCm + ' 公分；仍使用指定照片尺寸，請確認 Word 欄寬。');
        const ext = photo.mime === 'image/png' ? 'png' : 'jpg';
        let path; do { path = 'word/media/vpe_' + String(nextMedia++).padStart(6, '0') + '.' + ext; } while (zip.file(path));
        let rid; do { rid = 'rIdVPE' + nextRid++; } while (relationIds.has(rid)); relationIds.add(rid);
        zip.file(path, photo.data);
        const rel = relations.createElementNS(NS.rel, 'Relationship'); rel.setAttribute('Id', rid); rel.setAttribute('Type', NS.r + '/image'); rel.setAttribute('Target', path.slice(5)); relations.documentElement.appendChild(rel);
        addContentType(types, ext, photo.mime);
        cell.appendChild(pictureParagraph(doc, photo, rid, drawingId++));
        photoCount++;
      }
      if (!list.length) cell.appendChild(blankParagraph(doc));
    }
    // 保留原列 DOM 參照；插入續列後，後方原列的 rowIndex 不會位移到別項目。
    const itemWork = selectedItems.map(item => ({item, table:tables[item.tableIndex], row:rowsByTable[item.tableIndex][item.rowIndex]}));
    itemWork.forEach(({item, table, row}) => {
      const pristine = row.cloneNode(true), byStage = {};
      STAGES.forEach(stage => { byStage[stage] = checkedPhotos.filter(p => p.itemId === item.id && p.stage === stage); });
      const copies = Math.max(1, ...STAGES.map(s => Math.ceil(byStage[s].length / LIMITS.photosPerCell)));
      let previous = row;
      for (let part = 0; part < copies; part++) {
        const current = part ? pristine.cloneNode(true) : row;
        if (part) { ensureContinuation(); previous.parentNode.insertBefore(current, previous.nextSibling); }
        const cells = children(current, 'tc');
        if (part || !known.get(item.id).title) textIntoCell(cells[item.titleCellIndex], part ? item.title + '（續頁）' : item.title);
        STAGES.forEach(stage => putPhotos(cells[item.stageCells[stage]], byStage[stage].slice(part * 2, part * 2 + 2), cellWidthCm(table, current, item.stageCells[stage], warnings)));
        expandRow(current); previous = current;
      }
    });
    // 未命名且未使用的原始空白列仍保持原樣，不虛構名稱。
    const headPhotos = checkedPhotos.filter(p => p.stage === '車頭');
    let headOffset = 0;
    canonical.headSlots.forEach(slot => {
      const row = rowsByTable[slot.tableIndex][slot.rowIndex], table = tables[slot.tableIndex];
      const cell = children(row, 'tc')[slot.cellIndex];
      putPhotos(cell, headPhotos.slice(headOffset, headOffset + 2), cellWidthCm(table, row, slot.cellIndex, warnings));
      headOffset += 2; expandRow(row);
    });
    if (headOffset < headPhotos.length) {
      const slot = canonical.headSlots[canonical.headSlots.length - 1], table = tables[slot.tableIndex];
      let previous = rowsByTable[slot.tableIndex][slot.rowIndex];
      const pristine = previous.cloneNode(true);
      while (headOffset < headPhotos.length) {
        ensureContinuation(); const row = pristine.cloneNode(true), cells = children(row, 'tc');
        // 同列多個車頭照片格的續列要全部清空，避免複製先前照片。
        canonical.headSlots.filter(s => s.tableIndex === slot.tableIndex && s.rowIndex === slot.rowIndex).forEach(s => putPhotos(cells[s.cellIndex], [], cellWidthCm(table,row,s.cellIndex,warnings)));
        if (slot.cellIndex > 0) textIntoCell(cells[0], '車頭照片（續頁）');
        putPhotos(cells[slot.cellIndex], headPhotos.slice(headOffset, headOffset + 2), cellWidthCm(table,row,slot.cellIndex,warnings));
        headOffset += 2; expandRow(row); previous.parentNode.insertBefore(row, previous.nextSibling); previous = row;
      }
    }
    if (photoCount !== checkedPhotos.length) fail('PHOTO_COUNT_MISMATCH', '照片填入數量不一致，已取消匯出。');
    zip.file(DOC_PATH, serialize(doc)); zip.file(REL_PATH, serialize(relations)); zip.file(CT_PATH, serialize(types));
    let blob;
    try { blob = await zip.generateAsync({type:'blob', mimeType:WORD_MIME, compression:'DEFLATE', compressionOptions:{level:6}}); }
    catch(e) { fail('EXPORT_FAILED', 'Word 匯出失敗：' + e.message); }
    return {blob, warnings, photoCount};
  }

  global.VehicleWordEngine = Object.freeze({version:'1.1.0', inspectTemplate, fillTemplate, limits:LIMITS, photoSizes:PHOTO_SIZES, WordEngineError});
})(typeof window !== 'undefined' ? window : globalThis);
