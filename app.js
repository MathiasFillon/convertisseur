// Config pdf.js worker
pdfjsLib.GlobalWorkerOptions.workerSrc =
  'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';

const ODT_TYPE  = 'application/vnd.oasis.opendocument.text';
const DOCX_TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

// Conversions disponibles selon le type de fichier source
const CONVERSIONS = {
  'image/jpeg': ['PDF', 'PNG'],
  'image/png':  ['PDF', 'JPEG'],
  'application/pdf': ['JPEG', 'PNG', 'PPTX'],
  [ODT_TYPE]:  ['DOCX'],
  [DOCX_TYPE]: ['ODT'],
};

// Détecte le type MIME en s'appuyant sur l'extension si le navigateur renvoie un type générique
function detectMime(file) {
  const generic = ['application/zip', 'application/octet-stream', ''];
  if (file.type && !generic.includes(file.type)) return file.type;
  const ext = file.name.split('.').pop().toLowerCase();
  return { pdf: 'application/pdf', jpg: 'image/jpeg', jpeg: 'image/jpeg',
           png: 'image/png', odt: ODT_TYPE, docx: DOCX_TYPE }[ext] || file.type;
}

let selectedFile = null;
let selectedFormat = null;

const dropZone      = document.getElementById('drop-zone');
const fileInput     = document.getElementById('file-input');
const fileInfo      = document.getElementById('file-info');
const fileName      = document.getElementById('file-name');
const btnRemove     = document.getElementById('btn-remove');
const convPanel     = document.getElementById('conversion-panel');
const optionsDiv    = document.getElementById('options');
const btnConvert    = document.getElementById('btn-convert');
const progressWrap  = document.getElementById('progress-wrap');
const progressBar   = document.getElementById('progress-bar');
const progressLabel = document.getElementById('progress-label');
const resultDiv     = document.getElementById('result');
const downloadLink  = document.getElementById('download-link');
const btnReset      = document.getElementById('btn-reset');

// Drag & drop
dropZone.addEventListener('dragover', e => { e.preventDefault(); dropZone.classList.add('drag-over'); });
dropZone.addEventListener('dragleave', () => dropZone.classList.remove('drag-over'));
dropZone.addEventListener('drop', e => {
  e.preventDefault();
  dropZone.classList.remove('drag-over');
  handleFile(e.dataTransfer.files[0]);
});
dropZone.addEventListener('click', () => fileInput.click());
fileInput.addEventListener('change', () => handleFile(fileInput.files[0]));

btnRemove.addEventListener('click', resetAll);
btnReset.addEventListener('click', resetAll);
btnConvert.addEventListener('click', startConversion);

function handleFile(file) {
  if (!file) return;
  const allowed = Object.keys(CONVERSIONS);
  const type = detectMime(file);

  if (!allowed.includes(type)) {
    alert('Format non supporté. Utilisez JPEG, PNG, PDF, ODT ou DOCX.');
    return;
  }
  selectedFile = { raw: file, type };

  dropZone.classList.add('hidden');
  fileName.textContent = file.name;
  fileInfo.classList.remove('hidden');

  buildOptions(type);
  convPanel.classList.remove('hidden');
}

function buildOptions(type) {
  optionsDiv.innerHTML = '';
  selectedFormat = null;
  btnConvert.disabled = true;

  CONVERSIONS[type].forEach(fmt => {
    const btn = document.createElement('button');
    btn.className = 'option-btn';
    btn.textContent = fmt;
    btn.addEventListener('click', () => {
      document.querySelectorAll('.option-btn').forEach(b => b.classList.remove('active'));
      btn.classList.add('active');
      selectedFormat = fmt;
      btnConvert.disabled = false;
    });
    optionsDiv.appendChild(btn);
  });
}

function setProgress(pct, label) {
  progressBar.style.width = pct + '%';
  progressLabel.textContent = label;
}

async function startConversion() {
  convPanel.classList.add('hidden');
  fileInfo.classList.add('hidden');
  progressWrap.classList.remove('hidden');
  setProgress(10, 'Lecture du fichier…');

  try {
    let blob, outName;
    const baseName = selectedFile.raw.name.replace(/\.[^.]+$/, '');

    if (selectedFormat === 'PDF') {
      ({ blob, outName } = await imageToPdf(selectedFile.raw, baseName));
    } else if (selectedFormat === 'JPEG') {
      if (selectedFile.type === 'application/pdf') {
        ({ blob, outName } = await pdfToImages(selectedFile.raw, baseName, 'jpeg'));
      } else {
        ({ blob, outName } = await convertImage(selectedFile.raw, baseName, 'image/jpeg', 'jpg'));
      }
    } else if (selectedFormat === 'PNG') {
      if (selectedFile.type === 'application/pdf') {
        ({ blob, outName } = await pdfToImages(selectedFile.raw, baseName, 'png'));
      } else {
        ({ blob, outName } = await convertImage(selectedFile.raw, baseName, 'image/png', 'png'));
      }
    } else if (selectedFormat === 'PPTX') {
      ({ blob, outName } = await pdfToPptx(selectedFile.raw, baseName));
    } else if (selectedFormat === 'DOCX') {
      ({ blob, outName } = await odtToDocx(selectedFile.raw, baseName));
    } else if (selectedFormat === 'ODT') {
      ({ blob, outName } = await docxToOdt(selectedFile.raw, baseName));
    }

    setProgress(100, 'Terminé !');
    downloadLink.href = URL.createObjectURL(blob);
    downloadLink.download = outName;

    setTimeout(() => {
      progressWrap.classList.add('hidden');
      resultDiv.classList.remove('hidden');
    }, 400);

  } catch (err) {
    console.error(err);
    alert('Erreur lors de la conversion : ' + err.message);
    resetAll();
  }
}

// ── JPEG/PNG → PDF ──────────────────────────────────────────────
async function imageToPdf(file, baseName) {
  setProgress(30, 'Chargement de l\'image…');
  const dataUrl = await readAsDataURL(file);
  const img = await loadImage(dataUrl);

  setProgress(60, 'Génération du PDF…');
  const { jsPDF } = window.jspdf;
  const orientation = img.width > img.height ? 'l' : 'p';
  const pdf = new jsPDF({ orientation, unit: 'px', format: [img.width, img.height] });
  pdf.addImage(dataUrl, file.type === 'image/png' ? 'PNG' : 'JPEG', 0, 0, img.width, img.height);

  setProgress(90, 'Finalisation…');
  const blob = pdf.output('blob');
  return { blob, outName: baseName + '.pdf' };
}

// ── PNG ↔ JPEG ───────────────────────────────────────────────────
async function convertImage(file, baseName, mimeType, ext) {
  setProgress(40, 'Conversion de l\'image…');
  const dataUrl = await readAsDataURL(file);
  const img = await loadImage(dataUrl);

  const canvas = document.createElement('canvas');
  canvas.width = img.width;
  canvas.height = img.height;
  const ctx = canvas.getContext('2d');
  if (mimeType === 'image/jpeg') {
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, canvas.width, canvas.height);
  }
  ctx.drawImage(img, 0, 0);

  setProgress(80, 'Encodage…');
  const blob = await new Promise(res => canvas.toBlob(res, mimeType, 0.92));
  return { blob, outName: baseName + '.' + ext };
}

// ── PDF → JPEG / PNG ─────────────────────────────────────────────
async function pdfToImages(file, baseName, fmt) {
  setProgress(20, 'Chargement du PDF…');
  const arrayBuffer = await file.arrayBuffer();
  const pdf = await pdfjsLib.getDocument({ data: arrayBuffer }).promise;
  const totalPages = pdf.numPages;

  if (totalPages === 1) {
    const pageBlob = await renderPage(pdf, 1, fmt);
    setProgress(90, 'Finalisation…');
    return { blob: pageBlob, outName: `${baseName}.${fmt}` };
  }

  // Plusieurs pages → ZIP via JSZip (chargé à la volée)
  setProgress(30, 'Chargement de JSZip…');
  await loadScript('https://cdnjs.cloudflare.com/ajax/libs/jszip/3.10.1/jszip.min.js');
  const zip = new JSZip();

  for (let i = 1; i <= totalPages; i++) {
    setProgress(30 + Math.round((i / totalPages) * 60), `Page ${i}/${totalPages}…`);
    const pageBlob = await renderPage(pdf, i, fmt);
    zip.file(`${baseName}_page${i}.${fmt}`, pageBlob);
  }

  setProgress(95, 'Compression ZIP…');
  const blob = await zip.generateAsync({ type: 'blob' });
  return { blob, outName: `${baseName}_images.zip` };
}

async function renderPage(pdf, pageNum, fmt) {
  const page = await pdf.getPage(pageNum);
  const viewport = page.getViewport({ scale: 2 });
  const canvas = document.createElement('canvas');
  canvas.width = viewport.width;
  canvas.height = viewport.height;
  await page.render({ canvasContext: canvas.getContext('2d'), viewport }).promise;
  return new Promise(res => canvas.toBlob(res, fmt === 'jpeg' ? 'image/jpeg' : 'image/png', 0.92));
}

// ── PDF → PPTX ───────────────────────────────────────────────────
async function pdfToPptx(file, baseName) {
  setProgress(20, 'Chargement du PDF…');
  const arrayBuffer = await file.arrayBuffer();
  const pdf = await pdfjsLib.getDocument({ data: arrayBuffer }).promise;
  const totalPages = pdf.numPages;

  const pptx = new PptxGenJS();

  for (let i = 1; i <= totalPages; i++) {
    setProgress(20 + Math.round((i / totalPages) * 70), `Slide ${i}/${totalPages}…`);
    const page = await pdf.getPage(i);
    const viewport = page.getViewport({ scale: 2 });

    const canvas = document.createElement('canvas');
    canvas.width = viewport.width;
    canvas.height = viewport.height;
    await page.render({ canvasContext: canvas.getContext('2d'), viewport }).promise;

    const dataUrl = canvas.toDataURL('image/jpeg', 0.92);
    const ratio = viewport.width / viewport.height;
    const slideW = 10;
    const slideH = slideW / ratio;

    pptx.defineLayout({ name: `L${i}`, width: slideW, height: slideH });
    const slide = pptx.addSlide();
    slide.addImage({ data: dataUrl, x: 0, y: 0, w: slideW, h: slideH });
  }

  setProgress(95, 'Génération du fichier PPTX…');
  const blob = await pptx.write({ outputType: 'blob' });
  return { blob, outName: baseName + '.pptx' };
}

// ── Utilitaires ───────────────────────────────────────────────────
function readAsDataURL(file) {
  return new Promise((res, rej) => {
    const r = new FileReader();
    r.onload = () => res(r.result);
    r.onerror = rej;
    r.readAsDataURL(file);
  });
}

function loadImage(src) {
  return new Promise((res, rej) => {
    const img = new Image();
    img.onload = () => res(img);
    img.onerror = rej;
    img.src = src;
  });
}

function loadScript(src) {
  return new Promise((res, rej) => {
    if (document.querySelector(`script[src="${src}"]`)) { res(); return; }
    const s = document.createElement('script');
    s.src = src; s.onload = res; s.onerror = rej;
    document.head.appendChild(s);
  });
}

// ── ODT → DOCX ───────────────────────────────────────────────────
async function odtToDocx(file, baseName) {
  setProgress(15, 'Chargement JSZip…');
  await loadScript('https://cdnjs.cloudflare.com/ajax/libs/jszip/3.10.1/jszip.min.js');

  setProgress(25, 'Lecture du fichier ODT…');
  const zip = await JSZip.loadAsync(await file.arrayBuffer());
  if (!zip.file('content.xml')) throw new Error('Fichier ODT invalide (content.xml introuvable).');

  setProgress(40, 'Analyse du contenu…');
  const xmlDoc = new DOMParser().parseFromString(await zip.file('content.xml').async('string'), 'text/xml');
  const charStyles = odtParseCharStyles(xmlDoc);

  setProgress(60, 'Conversion…');
  const blocks = odtExtractBlocks(xmlDoc, charStyles);

  setProgress(80, 'Génération du DOCX…');
  const blob = await buildDocxBlob(blocks);
  setProgress(95, 'Finalisation…');
  return { blob, outName: baseName + '.docx' };
}

// ── DOCX → ODT ───────────────────────────────────────────────────
async function docxToOdt(file, baseName) {
  setProgress(15, 'Chargement JSZip…');
  await loadScript('https://cdnjs.cloudflare.com/ajax/libs/jszip/3.10.1/jszip.min.js');

  setProgress(25, 'Lecture du fichier DOCX…');
  const zip = await JSZip.loadAsync(await file.arrayBuffer());
  if (!zip.file('word/document.xml')) throw new Error('Fichier DOCX invalide.');

  setProgress(40, 'Analyse du contenu…');
  const xmlDoc = new DOMParser().parseFromString(await zip.file('word/document.xml').async('string'), 'text/xml');

  setProgress(60, 'Conversion…');
  const blocks = docxExtractBlocks(xmlDoc);

  setProgress(80, 'Génération du ODT…');
  const blob = await buildOdtBlob(blocks);
  setProgress(95, 'Finalisation…');
  return { blob, outName: baseName + '.odt' };
}

// ── Parseur ODT ───────────────────────────────────────────────────
function odtParseCharStyles(xmlDoc) {
  const result = {};
  for (const el of xmlDoc.getElementsByTagName('*')) {
    if (el.localName !== 'style') continue;
    if (el.getAttribute('style:family') !== 'text') continue;
    const name = el.getAttribute('style:name');
    if (!name) continue;
    for (const child of el.childNodes) {
      if (child.localName === 'text-properties') {
        result[name] = {
          bold:      child.getAttribute('fo:font-weight') === 'bold',
          italic:    child.getAttribute('fo:font-style') === 'italic',
          underline: child.getAttribute('style:text-underline-style') &&
                     child.getAttribute('style:text-underline-style') !== 'none',
          strike:    child.getAttribute('style:text-line-through-style') === 'solid',
        };
      }
    }
  }
  return result;
}

function odtExtractBlocks(xmlDoc, charStyles) {
  const blocks = [];
  let textEl = null;
  for (const el of xmlDoc.getElementsByTagName('*')) {
    if (el.localName === 'text' && (el.namespaceURI || '').includes('office')) { textEl = el; break; }
  }
  if (textEl) odtWalkChildren(textEl, blocks, charStyles);
  return blocks;
}

function odtWalkChildren(parent, blocks, charStyles) {
  for (const node of parent.childNodes) {
    const name = node.localName;
    if (!name) continue;
    if (name === 'h') {
      const level = Math.min(parseInt(node.getAttribute('text:outline-level') || '1', 10), 6);
      blocks.push({ type: 'heading', level, runs: odtCollectRuns(node, charStyles, {}) });
    } else if (name === 'p') {
      blocks.push({ type: 'paragraph', runs: odtCollectRuns(node, charStyles, {}) });
    } else if (name === 'list') {
      const items = [];
      for (const child of node.childNodes) {
        if (child.localName !== 'list-item') continue;
        const runs = [];
        for (const ic of child.childNodes) {
          if (ic.localName === 'p' || ic.localName === 'h') runs.push(...odtCollectRuns(ic, charStyles, {}));
        }
        items.push(runs);
      }
      if (items.length) blocks.push({ type: 'list', ordered: false, items });
    } else {
      odtWalkChildren(node, blocks, charStyles);
    }
  }
}

function odtCollectRuns(el, charStyles, inherited) {
  const runs = [];
  for (const node of el.childNodes) {
    if (node.nodeType === 3) {
      if (node.textContent) runs.push({ text: node.textContent, ...inherited });
    } else if (node.localName === 'span') {
      const fmt = mergeFormat(inherited, charStyles[node.getAttribute('text:style-name') || ''] || {});
      runs.push(...odtCollectRuns(node, charStyles, fmt));
    } else if (node.localName === 's') {
      runs.push({ text: ' '.repeat(parseInt(node.getAttribute('text:c') || '1', 10)), ...inherited });
    } else if (node.localName === 'tab') {
      runs.push({ text: '\t', ...inherited });
    } else if (node.localName === 'line-break') {
      runs.push({ text: '', lineBreak: true });
    } else if (node.localName === 'a') {
      runs.push(...odtCollectRuns(node, charStyles, inherited));
    }
  }
  return runs;
}

function mergeFormat(base, over) {
  return {
    bold:      over.bold      !== undefined ? over.bold      : (base.bold      || false),
    italic:    over.italic    !== undefined ? over.italic    : (base.italic    || false),
    underline: over.underline !== undefined ? over.underline : (base.underline || false),
    strike:    over.strike    !== undefined ? over.strike    : (base.strike    || false),
  };
}

// ── Parseur DOCX ─────────────────────────────────────────────────
function docxExtractBlocks(xmlDoc) {
  const blocks = [];
  let bodyEl = null;
  for (const el of xmlDoc.getElementsByTagName('*')) {
    if (el.localName === 'body') { bodyEl = el; break; }
  }
  if (!bodyEl) return blocks;

  for (const node of bodyEl.childNodes) {
    if (node.localName === 'p') {
      let headingLevel = 0;
      let isList = false;
      for (const child of node.childNodes) {
        if (child.localName !== 'pPr') continue;
        for (const pp of child.childNodes) {
          if (pp.localName === 'pStyle') {
            const m = (pp.getAttribute('w:val') || '').match(/^[Hh]eading(\d)/);
            if (m) headingLevel = parseInt(m[1], 10);
          }
          if (pp.localName === 'numPr') isList = true;
        }
      }
      const runs = docxCollectRuns(node);
      if (headingLevel > 0) {
        blocks.push({ type: 'heading', level: headingLevel, runs });
      } else if (isList) {
        const last = blocks[blocks.length - 1];
        if (last && last.type === 'list') last.items.push(runs);
        else blocks.push({ type: 'list', ordered: false, items: [runs] });
      } else {
        blocks.push({ type: 'paragraph', runs });
      }
    } else if (node.localName === 'tbl') {
      for (const row of node.childNodes) {
        if (row.localName !== 'tr') continue;
        for (const cell of row.childNodes) {
          if (cell.localName !== 'tc') continue;
          for (const cellP of cell.childNodes) {
            if (cellP.localName === 'p') {
              const runs = docxCollectRuns(cellP);
              if (runs.length) blocks.push({ type: 'paragraph', runs });
            }
          }
        }
      }
    }
  }
  return blocks;
}

function docxCollectRuns(pEl) {
  const runs = [];
  for (const node of pEl.childNodes) {
    if (node.localName === 'r') {
      let bold = false, italic = false, underline = false, strike = false, text = '';
      for (const child of node.childNodes) {
        if (child.localName === 'rPr') {
          for (const rp of child.childNodes) {
            if (rp.localName === 'b')                       bold = true;
            if (rp.localName === 'i')                       italic = true;
            if (rp.localName === 'u')                       underline = true;
            if (rp.localName === 'strike' || rp.localName === 'dstrike') strike = true;
          }
        } else if (child.localName === 't') {
          text += child.textContent || '';
        } else if (child.localName === 'br') {
          runs.push({ text: '', lineBreak: true });
        } else if (child.localName === 'tab') {
          text += '\t';
        }
      }
      if (text) runs.push({ text, bold, italic, underline, strike });
    } else if (node.localName === 'hyperlink') {
      runs.push(...docxCollectRuns(node));
    }
  }
  return runs;
}

// ── Constructeur DOCX ─────────────────────────────────────────────
async function buildDocxBlob(blocks) {
  await loadScript('https://cdnjs.cloudflare.com/ajax/libs/jszip/3.10.1/jszip.min.js');
  const bodyXml = blocks.map(blockToDocxXml).join('');

  const docXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>${bodyXml}<w:sectPr/></w:body>
</w:document>`;

  const contentTypes = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml"  ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml"   ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
</Types>`;

  const rels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`;

  const wordRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`;

  const zip = new JSZip();
  zip.file('[Content_Types].xml', contentTypes);
  zip.file('_rels/.rels', rels);
  zip.file('word/document.xml', docXml);
  zip.file('word/styles.xml', buildDocxStyles());
  zip.file('word/_rels/document.xml.rels', wordRels);
  return zip.generateAsync({ type: 'blob', mimeType: DOCX_TYPE });
}

function blockToDocxXml(block) {
  if (block.type === 'paragraph') {
    return `<w:p>${runsToDocxXml(block.runs)}</w:p>`;
  } else if (block.type === 'heading') {
    return `<w:p><w:pPr><w:pStyle w:val="Heading${block.level}"/></w:pPr>${runsToDocxXml(block.runs)}</w:p>`;
  } else if (block.type === 'list') {
    return block.items.map(runs =>
      `<w:p><w:pPr><w:pStyle w:val="ListParagraph"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>${runsToDocxXml(runs)}</w:p>`
    ).join('');
  }
  return '';
}

function runsToDocxXml(runs) {
  if (!runs || !runs.length) return '<w:r><w:t/></w:r>';
  return runs.map(run => {
    if (run.lineBreak) return '<w:r><w:br/></w:r>';
    const rPr = [run.bold && '<w:b/>', run.italic && '<w:i/>', run.underline && '<w:u w:val="single"/>',
                 run.strike && '<w:strike/>'].filter(Boolean).join('');
    const space = (run.text.startsWith(' ') || run.text.endsWith(' ')) ? ' xml:space="preserve"' : '';
    return `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t${space}>${escXml(run.text)}</w:t></w:r>`;
  }).join('');
}

function buildDocxStyles() {
  const sizes = [32, 26, 24, 22, 20, 18];
  const headings = [1,2,3,4,5,6].map(l =>
    `<w:style w:type="paragraph" w:styleId="Heading${l}"><w:name w:val="heading ${l}"/>` +
    `<w:pPr><w:outlineLvl w:val="${l-1}"/></w:pPr>` +
    `<w:rPr><w:b/><w:sz w:val="${sizes[l-1]}"/><w:szCs w:val="${sizes[l-1]}"/></w:rPr></w:style>`
  ).join('');
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/>
    <w:rPr><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr></w:style>
  <w:style w:type="paragraph" w:styleId="ListParagraph"><w:name w:val="List Paragraph"/>
    <w:pPr><w:ind w:left="720"/></w:pPr></w:style>
  ${headings}
</w:styles>`;
}

// ── Constructeur ODT ──────────────────────────────────────────────
async function buildOdtBlob(blocks) {
  await loadScript('https://cdnjs.cloudflare.com/ajax/libs/jszip/3.10.1/jszip.min.js');

  const charStyleDefs = [
    { name: 'cs_B',  bold: true },
    { name: 'cs_I',  italic: true },
    { name: 'cs_BI', bold: true, italic: true },
    { name: 'cs_U',  underline: true },
    { name: 'cs_S',  strike: true },
  ].map(c => {
    const p = [
      c.bold      ? 'fo:font-weight="bold"' : '',
      c.italic    ? 'fo:font-style="italic"' : '',
      c.underline ? 'style:text-underline-style="solid" style:text-underline-width="auto" style:text-underline-color="font-color"' : '',
      c.strike    ? 'style:text-line-through-style="solid"' : '',
    ].filter(Boolean).join(' ');
    return `<style:style style:name="${c.name}" style:family="text"><style:text-properties ${p}/></style:style>`;
  }).join('');

  const contentXml = `<?xml version="1.0" encoding="UTF-8"?>
<office:document-content
  xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
  xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
  xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0"
  xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"
  office:version="1.3">
  <office:automatic-styles>${charStyleDefs}</office:automatic-styles>
  <office:body><office:text>${blocks.map(blockToOdtXml).join('')}</office:text></office:body>
</office:document-content>`;

  const hdSizes = ['18pt','16pt','14pt','13pt','12pt','11pt'];
  const stylesXml = `<?xml version="1.0" encoding="UTF-8"?>
<office:document-styles
  xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
  xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0"
  xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
  xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"
  office:version="1.3">
  <office:styles>
    <style:style style:name="Standard" style:family="paragraph">
      <style:text-properties fo:font-size="12pt"/></style:style>
    ${[1,2,3,4,5,6].map(l =>
      `<style:style style:name="Heading_${l}" style:display-name="Heading ${l}" style:family="paragraph" style:parent-style-name="Standard" style:next-style-name="Standard">
        <style:paragraph-properties fo:margin-top="0.35cm" fo:margin-bottom="0.18cm"/>
        <style:text-properties fo:font-size="${hdSizes[l-1]}" fo:font-weight="bold"/></style:style>`
    ).join('')}
    <style:style style:name="List_20_Par" style:display-name="List Paragraph" style:family="paragraph" style:parent-style-name="Standard">
      <style:paragraph-properties fo:margin-left="1.27cm"/></style:style>
  </office:styles>
</office:document-styles>`;

  const manifestXml = `<?xml version="1.0" encoding="UTF-8"?>
<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3">
  <manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.text"/>
  <manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>
  <manifest:file-entry manifest:full-path="styles.xml"  manifest:media-type="text/xml"/>
</manifest:manifest>`;

  const zip = new JSZip();
  zip.file('mimetype', 'application/vnd.oasis.opendocument.text', { compression: 'STORE' });
  zip.file('META-INF/manifest.xml', manifestXml);
  zip.file('content.xml', contentXml);
  zip.file('styles.xml', stylesXml);
  return zip.generateAsync({ type: 'blob', mimeType: ODT_TYPE });
}

function blockToOdtXml(block) {
  if (block.type === 'paragraph') {
    return `<text:p text:style-name="Standard">${runsToOdtXml(block.runs)}</text:p>`;
  } else if (block.type === 'heading') {
    return `<text:h text:style-name="Heading_${block.level}" text:outline-level="${block.level}">${runsToOdtXml(block.runs)}</text:h>`;
  } else if (block.type === 'list') {
    const items = block.items.map(runs =>
      `<text:list-item><text:p text:style-name="List_20_Par">${runsToOdtXml(runs)}</text:p></text:list-item>`
    ).join('');
    return `<text:list>${items}</text:list>`;
  }
  return '';
}

function runsToOdtXml(runs) {
  if (!runs || !runs.length) return '';
  return runs.map(run => {
    if (run.lineBreak) return '<text:line-break/>';
    const txt = escXml(run.text).replace(/\t/g, '<text:tab/>');
    const sn = run.bold && run.italic ? 'cs_BI' : run.bold ? 'cs_B' : run.italic ? 'cs_I'
             : run.underline ? 'cs_U' : run.strike ? 'cs_S' : '';
    return sn ? `<text:span text:style-name="${sn}">${txt}</text:span>` : txt;
  }).join('');
}

function escXml(str) {
  return (str || '').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
}

function resetAll() {
  selectedFile = null;
  selectedFormat = null;
  fileInput.value = '';
  dropZone.classList.remove('hidden');
  fileInfo.classList.add('hidden');
  convPanel.classList.add('hidden');
  progressWrap.classList.add('hidden');
  resultDiv.classList.add('hidden');
  progressBar.style.width = '0%';
  if (downloadLink.href) URL.revokeObjectURL(downloadLink.href);
}
