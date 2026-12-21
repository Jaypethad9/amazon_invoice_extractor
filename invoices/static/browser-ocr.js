// Only load the engines when an image or an unreadable PDF page needs them.
const browserOCR = (() => {
  const cdn = 'https://cdn.jsdelivr.net/npm/';
  const pdfBase = cdn + 'pdfjs-dist@4.10.38/build/';
  let worker, loading, report, idle;
  const supported = window.Worker && window.WebAssembly && window.createImageBitmap;

  function release() {
    worker?.terminate();
    worker = loading = report = null;
  }

  async function engine() {
    const { default: Tesseract } = await import(cdn + 'tesseract.js@6.0.1/dist/tesseract.esm.min.js');
    const instance = await Tesseract.createWorker('eng', 1, {
      workerPath: cdn + 'tesseract.js@6.0.1/dist/worker.min.js',
      corePath: cdn + 'tesseract.js-core@6.0.0',
      langPath: cdn + '@tesseract.js-data/eng@1.0.0/4.0.0_best_int',
      cacheMethod: 'write', // Read and populate Tesseract's IndexedDB language cache.
      logger: event => report?.(event),
      errorHandler: () => {},
    });
    await instance.setParameters({tessedit_pageseg_mode: '3', user_defined_dpi: '220'});
    return instance;
  }

  // Reassemble the two address columns before parsing the full-width tax table.
  function layout({text, tsv}, width) {
    if (!tsv) return text;
    const words = [];
    for (const line of tsv.split('\n')) {
      const cells = line.split('\t');
      if (cells[0] !== '5' || !cells[11]?.trim()) continue;
      const [x,y,w,h] = cells.slice(6,10).map(Number);
      words.push({x: x+w/2, y: y+h/2, h, value: cells[11].trim()});
    }
    words.sort((a,b) => a.y-b.y);
    const order = words.find(w => w.x < width/2 && /^or?i?der$/i.test(w.value));
    if (!order) return text;
    function lines(group) {
      const rows = [];
      for (const word of group) {
        let row = rows.at(-1);
        if (!row || word.y-row[0].y > Math.max(3, word.h*0.6)) {
          row = [];
          rows.push(row);
        }
        row.push(word);
      }
      return rows.map(row => row.sort((a,b) => a.x-b.x).map(w => w.value).join(' ')).join('\n');
    }
    const top = words.filter(w => w.y < order.y-order.h);
    const body = words.filter(w => w.y >= order.y-order.h);
    let result = [lines(top.filter(w => w.x < width/2)),
      lines(top.filter(w => w.x >= width/2)), lines(body)].join('\n');
    // Read the first product separately when price cells interrupt its lines.
    const heading = body.find(w => /^description$/i.test(w.value));
    const unit = body.find(w => /^unit$/i.test(w.value) && w.x > width * .35);
    const hsn = body.find(w => /^hsn/i.test(w.value));
    if (heading && unit && hsn && hsn.y > heading.y) {
      const product = lines(body.filter(w => w.y > heading.y + heading.h &&
        w.y < hsn.y - hsn.h / 2 && w.x < unit.x - unit.h && w.x > width * .035))
        .replace(/^[\s1|]+/, '').split('|')[0].trim();
      if (product) result += '\nFirst product: ' + product.replace(/\s+/g, ' ');
    }
    return result.replace(/^\s*[|]+\s*/gm,'').replace(/\s*\|\s*(?=\d+[.,]\d{2}\b)/g,' ');
  }

  async function recognize(canvas, label, progress) {
    clearTimeout(idle);
    report = ({status, progress: fraction}) => progress(label, status, fraction);
    progress(label, 'Loading OCR');
    let timer;
    try {
      const work = async () => {
        const current = loading ??= engine();
        const instance = await current;
        if (current !== loading) { instance.terminate(); throw new Error('Expired worker'); }
        worker = instance;
        const result = await worker.recognize(canvas, {}, {text:true, tsv:true});
        return layout(result.data, canvas.width);
      };
      return await Promise.race([work(), new Promise((_, reject) => {
        timer = setTimeout(() => reject(new Error('OCR timed out')), 60000);
      })]);
    } catch (error) {
      release();
      throw error;
    } finally {
      clearTimeout(timer);
      report = null;
      idle = setTimeout(release, 45000);
      canvas.width = canvas.height = 0;
    }
  }

  async function image(file, progress) {
    const bitmap = await createImageBitmap(file);
    const canvas = document.createElement('canvas');
    try {
      if (bitmap.width * bitmap.height > 25000000) return;
      const scale = Math.min(2, 2200 / Math.max(bitmap.width,bitmap.height));
      canvas.width = Math.round(bitmap.width * scale);
      canvas.height = Math.round(bitmap.height * scale);
      const ctx = canvas.getContext('2d');
      ctx.fillStyle = 'white';
      ctx.fillRect(0,0,canvas.width,canvas.height);
      ctx.drawImage(bitmap,0,0,canvas.width,canvas.height);
    } finally {
      bitmap.close();
    }
    return recognize(canvas, file.name, progress);
  }

  async function pdf(file, pages, save, progress) {
    const pdfjs = await import(pdfBase + 'pdf.min.mjs');
    pdfjs.GlobalWorkerOptions.workerSrc = pdfBase + 'pdf.worker.min.mjs';
    const task = pdfjs.getDocument({data:await file.arrayBuffer(), isEvalSupported:false,
      maxImageSize:25000000, stopAtErrors:true});
    task.onPassword = () => task.destroy();
    try {
      const doc = await task.promise;
      for (const number of pages) {
        const page = await doc.getPage(number);
        try {
          const size = page.getViewport({scale:1});
          const viewport = page.getViewport({scale:2200/Math.max(size.width,size.height)});
          const canvas = document.createElement('canvas');
          canvas.width = Math.ceil(viewport.width);
          canvas.height = Math.ceil(viewport.height);
          await page.render({canvasContext:canvas.getContext('2d'),viewport}).promise;
          const label = file.name + ' · page ' + number + ' of ' + doc.numPages;
          save(number, await recognize(canvas, label, progress));
        } finally {
          page.cleanup();
        }
      }
    } finally {
      await task.destroy();
    }
  }

  async function prepare(data, progress, pending = null) {
    if (!supported) return;
    const files = data.getAll('files');
    const results = {};
    let remaining = 400000;
    for (const [index,file] of files.entries()) {
      if (file.size > 10485760 || remaining < 12000) continue;
      const save = (number, text) => {
        if (!text || text.length > 12000 || text.length > remaining) return;
        (results[index] ??= {})[number] = text;
        remaining -= text.length;
      };
      try {
        if (pending) await pdf(file,pending[index].ocrPages,save,progress);
        else if (!/\.pdf$/i.test(file.name)) save(1,await image(file,progress));
      } catch {
        // Missing pages use the existing server OCR path.
        progress(file.name,'Using server fallback');
      }
    }
    data.set('browser_ocr', pending ? 'complete' : 'detect');
    data.set('ocr_pages', JSON.stringify(results));
  }
  return {prepare};
})();
