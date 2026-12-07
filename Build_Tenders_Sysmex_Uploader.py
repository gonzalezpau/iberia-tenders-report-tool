from pathlib import Path
import re


base_path = Path(__file__).with_name("Tenders_OCTUBRE_2026_SYSMEX.html")
sheetjs_path = Path(__file__).with_name("xlsx.full.min.js")
output_path = Path(__file__).with_name("Tenders_Sysmex_Uploader.html")

static = base_path.read_text(encoding="utf-8")
sheetjs = sheetjs_path.read_text(encoding="utf-8")
style = re.search(r"<style>([\s\S]*?)</style>", static).group(1)
style += """
    .upload-panel { background: var(--surface); border: 1px solid var(--line); border-radius: 16px; box-shadow: var(--shadow); padding: 18px; margin: 18px 0; }
    .dropzone { border: 2px dashed #8bb6ca; border-radius: 14px; padding: 24px; text-align: center; background: var(--pale-blue); color: var(--navy); transition: .15s ease; }
    .dropzone.dragover { border-color: var(--cyan); background: #dff7f8; }
    .dropzone strong { display: block; font-size: 17px; margin-bottom: 5px; }
    .dropzone span { color: var(--muted); font-size: 13px; }
    .dropzone input { margin-top: 14px; }
    .file-status { margin-top: 10px; color: var(--muted); font-size: 13px; min-height: 18px; }
    .file-status.error { color: #c6284b; font-weight: 700; }
    .hidden { display: none !important; }
"""
body = re.search(r"<body>([\s\S]*?)</body>", static).group(1)
body = re.sub(r"<script>[\s\S]*?</script>", "", body)
body = body.replace("<p>Resumen comercial | OCTUBRE 2026 | Sysmex</p>", "<p>Sube el Excel mensual para generar el informe comercial</p>")
upload = """
    <section class="upload-panel">
      <div class="dropzone" id="dropzone">
        <strong>Sube el Excel mensual</strong>
        <span>Arrastra aquí el archivo o selecciónalo desde tu equipo. Se aceptan .xlsx, .xlsm y .xls.</span><br>
        <input id="excelInput" type="file" accept=".xlsx,.xlsm,.xls">
        <div class="file-status" id="fileStatus">Todavía no se ha cargado ningún archivo.</div>
      </div>
    </section>
"""
body = body.replace('    <section class="kpis" id="kpis"></section>', upload + '    <div id="report" class="hidden">\n    <section class="kpis" id="kpis"></section>')
body = body.replace('    <footer>Importe reportado:', '    </div>\n    <footer>Importe reportado:')
body = body.replace("<title>Actividad de tenders | OCTUBRE 2026</title>", "<title>Informe de tenders | Sysmex</title>")
app_script = re.search(r"<script>([\s\S]*?)</script>", static).group(1)
app_script = re.sub(r"const APP = [\s\S]*?;\s*const euro", "let APP = null;\n    const euro", app_script, count=1)
app_script = app_script.replace("const state = {sheet: APP.sheets[0]?.name || '', query: '', status: '', bs: '', sort: {key: '', direction: 1}};", "const state = {sheet: '', query: '', status: '', bs: '', sort: {key: '', direction: 1}};")
app_script = app_script.replace("renderKpis(); renderFilters(); renderSummaries(); renderTabs(); renderTable();", "setupUploader();")

dynamic_js = r'''
    const HEADER_ALIASES = {
      status: ['SITUACIÓN','SITUACION','STATUS','ESTADO'],
      expediente: ['Nº EXPTE','N° EXPTE','NO EXPTE','N EXPTE','EXPTE','Nº EXPEDIENTE','NUM EXPTE'],
      organo: ['ÓRGANO DE CONTRATACIÓN','ORGANO DE CONTRATACION','ÓRGANO CONTRATANTE','ORGANISMO'],
      objeto: ['OBJETO','DESCRIPCIÓN','DESCRIPCION'],
      bs: ['B.S.','BS','BUSINESS SEGMENT','ÁREA','AREA'],
      importe: ['IMPORTE','IMPORTE ESTIMADO','VALOR','VALOR ESTIMADO'],
      vigencia: ['VIGENCIA','VIGENCIA (MESES)','DURACIÓN','DURACION','PLAZO'],
      comentarios: ['COMENTARIOS','COMENTARIO','NOTAS','OBSERVACIONES'],
      jira: ['JIRA','TICKET','ENLACE','LINK']
    };
    const clean = value => value === null || value === undefined ? '' : String(value).replace(/\r/g, '').trim();
    const headerClean = value => clean(value).toUpperCase().replace(/\s+/g, ' ');
    const statusKeyLive = value => flat(value).toUpperCase();
    const rangeOf = ws => ws['!ref'] ? XLSX.utils.decode_range(ws['!ref']) : {s:{r:0,c:0},e:{r:-1,c:-1}};
    const cellRaw = (ws, row, col) => {
      const cell = ws[XLSX.utils.encode_cell({r: row, c: col})];
      if (cell && cell.v !== undefined && cell.v !== null) return cell.v;
      for (const merge of (ws['!merges'] || [])) {
        if (row >= merge.s.r && row <= merge.e.r && col >= merge.s.c && col <= merge.e.c) {
          const base = ws[XLSX.utils.encode_cell({r: merge.s.r, c: merge.s.c})];
          return base?.v ?? '';
        }
      }
      return '';
    };
    const findHeader = (ws, range) => {
      const limit = Math.min(range.e.r, range.s.r + 79);
      for (let row = range.s.r; row <= limit; row++) {
        const found = {};
        for (let col = range.s.c; col <= range.e.c; col++) {
          const key = headerClean(cellRaw(ws, row, col));
          if (key) found[key] = col;
        }
        const matches = (key, aliases) => aliases.find(alias => Object.prototype.hasOwnProperty.call(found, alias));
        if (!matches('status', HEADER_ALIASES.status) || !matches('expediente', HEADER_ALIASES.expediente)) continue;
        const mapping = {};
        for (const [field, aliases] of Object.entries(HEADER_ALIASES)) {
          const alias = matches(field, aliases);
          if (alias) mapping[field] = found[alias];
        }
        return {row, mapping};
      }
      return null;
    };
    const readRecords = (workbook) => {
      const all = [];
      for (const sheetName of workbook.SheetNames) {
        const ws = workbook.Sheets[sheetName];
        const range = rangeOf(ws);
        const found = findHeader(ws, range);
        if (!found) continue;
        let last = found.row;
        for (let row = found.row + 1; row <= range.e.r; row++) {
          let hasValue = false;
          for (let col = range.s.c; col <= range.e.c; col++) if (clean(cellRaw(ws, row, col))) { hasValue = true; break; }
          if (hasValue) last = row;
        }
        for (let row = found.row + 1; row <= last; row++) {
          const record = {source_sheet: sheetName, source_row: row};
          for (const field of Object.keys(HEADER_ALIASES)) record[field] = found.mapping[field] === undefined ? '' : cellRaw(ws, row, found.mapping[field]);
          if (!Object.values(record).some(value => clean(value)) || !['status','expediente','organo','objeto','bs','importe','vigencia','comentarios','jira'].some(field => clean(record[field]))) continue;
          record.sheet_group = sheetName.toUpperCase().includes('SES') ? 'SES' : sheetName.toUpperCase().includes('SPT') ? 'SPT' : sheetName;
          all.push(record);
        }
      }
      return all;
    };
    const readMonth = workbook => {
      for (const sheetName of workbook.SheetNames) {
        const ws = workbook.Sheets[sheetName];
        const range = rangeOf(ws);
        for (let row = range.s.r; row <= Math.min(range.e.r, range.s.r + 4); row++) {
          for (let col = range.s.c; col <= range.e.c; col++) {
            if (headerClean(cellRaw(ws, row, col)).replace(/:$/, '') === 'MES') {
              for (let next = col + 1; next <= range.e.c; next++) if (clean(cellRaw(ws, row, next))) return clean(cellRaw(ws, row, next));
            }
          }
        }
      }
      return 'Periodo no indicado';
    };
    const uniqueCount = rows => new Set(rows.map(row => clean(row.expediente)).filter(Boolean)).size;
    const amountTotal = rows => rows.reduce((sum, row) => sum + (typeof row.importe === 'number' && Number.isFinite(row.importe) ? row.importe : 0), 0);
    const prepareLiveApp = (month, records) => {
      const sheetGroups = new Map();
      records.forEach(row => { if (!sheetGroups.has(row.source_sheet)) sheetGroups.set(row.source_sheet, []); sheetGroups.get(row.source_sheet).push(row); });
      const statusGroups = new Map();
      records.forEach(row => { const key = statusKeyLive(row.status) || 'SIN SITUACIÓN'; if (!statusGroups.has(key)) statusGroups.set(key, []); statusGroups.get(key).push(row); });
      const bsGroups = new Map();
      records.forEach(row => {
        const values = clean(row.bs).split(/\n/).map(flat).filter(Boolean);
        (values.length ? values : ['SIN B.S.']).forEach(value => { if (!bsGroups.has(value)) bsGroups.set(value, []); bsGroups.get(value).push(row); });
      });
      const prepared = records.map(row => ({
        status: flat(row.status), status_key: statusKeyLive(row.status), expediente: flat(row.expediente), organo: flat(row.organo),
        objeto: row.objeto || '', bs: row.bs || '', bs_values: clean(row.bs).split(/\n/).map(flat).filter(Boolean), importe: row.importe,
        vigencia: row.vigencia ?? '', comentarios: row.comentarios || '', jira: row.jira || '', source_sheet: row.source_sheet
      }));
      return {
        month,
        kpis: {
          expedientes: uniqueCount(records), lineas: records.length, importe: amountTotal(records),
          adjudicado: uniqueCount(records.filter(row => /ADJUDICADO|CONTRATO/.test(statusKeyLive(row.status))))
        },
        sheets: [...sheetGroups.entries()].map(([name, rows]) => ({name, label: `Tenders ${rows[0].sheet_group}`, lineas: rows.length})),
        summaries: {
          status: [...statusGroups.entries()].map(([status, rows]) => ({status: flat(status), expedientes: uniqueCount(rows), lineas: rows.length, importe: amountTotal(rows)})),
          bs: [...bsGroups.entries()].map(([bs, rows]) => ({bs, expedientes: uniqueCount(rows), lineas: rows.length}))
        },
        records: prepared
      };
    };
    function setupUploader() {
      const input = document.getElementById('excelInput');
      const dropzone = document.getElementById('dropzone');
      const status = document.getElementById('fileStatus');
      const report = document.getElementById('report');
      const processFile = async file => {
        if (!file) return;
        if (!/\.(xlsx|xlsm|xls)$/i.test(file.name)) { status.textContent = 'Selecciona un archivo Excel (.xlsx, .xlsm o .xls).'; status.className = 'file-status error'; return; }
        status.className = 'file-status'; status.textContent = `Leyendo ${file.name}...`;
        try {
          const buffer = await file.arrayBuffer();
          const workbook = XLSX.read(buffer, {type: 'array', cellFormula: true, cellDates: true});
          const records = readRecords(workbook);
          if (!records.length) throw new Error('No se han encontrado tablas con encabezados de tenders reconocibles.');
          APP = prepareLiveApp(readMonth(workbook), records);
          state.sheet = APP.sheets[0]?.name || ''; state.query = ''; state.status = ''; state.bs = ''; state.sort = {key:'',direction:1};
          document.getElementById('search').value = ''; document.getElementById('statusFilter').value = ''; document.getElementById('bsFilter').value = '';
          renderKpis(); renderFilters(); renderSummaries(); renderTabs(); renderTable();
          report.classList.remove('hidden'); status.textContent = `${file.name} cargado: ${APP.kpis.expedientes} expedientes y ${APP.kpis.lineas} líneas.`;
        } catch (error) { status.className = 'file-status error'; status.textContent = error.message || 'No se pudo leer el Excel.'; }
      };
      input.addEventListener('change', event => processFile(event.target.files[0]));
      dropzone.addEventListener('dragover', event => { event.preventDefault(); dropzone.classList.add('dragover'); });
      dropzone.addEventListener('dragleave', () => dropzone.classList.remove('dragover'));
      dropzone.addEventListener('drop', event => { event.preventDefault(); dropzone.classList.remove('dragover'); processFile(event.dataTransfer.files[0]); });
    }
'''

html = '<!doctype html>\n<html lang="es">\n<head>\n  <meta charset="utf-8">\n  <meta name="viewport" content="width=device-width, initial-scale=1">\n  <title>Informe de tenders | Sysmex</title>\n  <style>\n' + style + '  </style>\n</head>\n<body>\n' + body + '\n  <script>\n' + sheetjs + '\n  </script>\n  <script>\n' + app_script.replace('    setupUploader();', dynamic_js + '\n    setupUploader();') + '\n  </script>\n</body>\n</html>\n'
output_path.write_text(html, encoding="utf-8")
print(output_path)
