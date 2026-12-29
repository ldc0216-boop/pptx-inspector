/* global inspectPptx */
(() => {
  const element = id => document.getElementById(id);
  const fileInput = element('file');
  const drop = element('drop');
  const status = element('status');
  const reportSection = element('report');
  const choose = element('choose');
  const filters = ['全部', '图片', '视频', '音频', '其他', '重复'];
  const pageSize = 25;
  let currentFile;
  let report;
  let selected = '全部';
  let page = 0;
  let busy = false;

  function sizeLabel(bytes) {
    if (bytes < 1024) return bytes + ' B';
    for (const [index, unit] of ['KiB', 'MiB', 'GiB'].entries()) {
      const value = bytes / 1024 ** (index + 1);
      if (value < 1024 || unit === 'GiB') return value.toFixed(value < 10 ? 2 : 1) + ' ' + unit;
    }
  }

  function node(tag, content, className) {
    const item = document.createElement(tag);
    item.textContent = content;
    if (className) item.className = className;
    return item;
  }

  function visibleFiles() {
    return selected === '全部' ? report.media : report.media.filter(item =>
      selected === '重复' ? item.group > 0 : item.kind === selected);
  }

  function renderRows() {
    const files = visibleFiles();
    const start = page * pageSize;
    const stop = Math.min(start + pageSize, files.length);
    const rows = files.slice(start, stop).map(item => {
      const row = document.createElement('tr');
      const allPages = item.pages.join('、');
      const listedPages = item.pages.slice(0, 12).join('、') + (item.pages.length > 12 ? '…' : '');
      const pageCell = node('td', listedPages || '—');
      if (allPages) pageCell.title = allPages;
      row.append(node('td', item.name), node('td', item.kind), node('td', sizeLabel(item.bytes)),
        pageCell, node('td', item.group ? String(item.group) : '—'));
      return row;
    });
    if (!rows.length) {
      const row = document.createElement('tr');
      const cell = node('td', '没有符合筛选条件的媒体。');
      cell.colSpan = 5;
      row.append(cell);
      rows.push(row);
    }
    element('rows').replaceChildren(...rows);
    element('result-count').textContent = files.length ? (start + 1) + '–' + stop + ' / ' + files.length : '0 项';
    element('prev').disabled = page === 0;
    element('next').disabled = stop === files.length;
    for (const button of element('filters').children) {
      button.setAttribute('aria-pressed', String(button.textContent === selected));
    }
  }

  function renderReport() {
    element('filename').textContent = currentFile.name + ' · ' + report.slides + ' 页';
    const metrics = [
      ['文件大小', sizeLabel(currentFile.size)],
      ['媒体占用', sizeLabel(report.mediaBytes)],
      ['媒体文件', String(report.media.length)],
      ['重复素材估算', sizeLabel(report.duplicateBytes)],
    ];
    element('metrics').replaceChildren(...metrics.map(([label, value]) => {
      const card = node('div', '', 'metric');
      card.append(node('span', label), node('strong', value));
      return card;
    }));
    renderRows();
    reportSection.hidden = false;
  }

  async function openFile(file) {
    if (!file || busy) return;
    busy = true;
    choose.disabled = true;
    reportSection.hidden = true;
    status.classList.remove('error');
    status.textContent = '正在读取文件…';
    try {
      if (!/\.pptx$/i.test(file.name)) throw new Error('请选择 .pptx 文件。');
      report = await inspectPptx(file, message => { status.textContent = message; });
      currentFile = file;
      selected = '全部';
      page = 0;
      renderReport();
      status.textContent = report.skipped
        ? '分析完成。有 ' + report.skipped + ' 个候选文件超出解压预算，未核对重复。' : '分析完成。';
    } catch (error) {
      status.classList.add('error');
      status.textContent = /[一-龥]/.test(error.message)
        ? error.message : '读取失败。请确认文件是可正常打开的 PPTX。';
    } finally {
      busy = false;
      choose.disabled = false;
      fileInput.value = '';
    }
  }

  function csvField(value) {
    let text = String(value);
    if (/^[\s\uFEFF]*[=+\-@]/.test(text) || /^[\t\r\n]/.test(text)) text = "'" + text;
    return '"' + text.replaceAll('"', '""') + '"';
  }

  function exportCsv() {
    const header = ['文件', '类型', '包内字节数', '直接引用页', '重复组'];
    const data = report.media.map(item => [item.name, item.kind, item.bytes, item.pages.join('、'), item.group || '']);
    const csv = [header, ...data].map(row => row.map(csvField).join(',')).join('\r\n');
    const url = URL.createObjectURL(new Blob(['\uFEFF', csv], { type: 'text/csv;charset=utf-8' }));
    const link = document.createElement('a');
    link.href = url;
    link.download = currentFile.name.replace(/\.pptx$/i, '') + '-体检.csv';
    document.body.append(link);
    link.click();
    link.remove();
    window.setTimeout(() => URL.revokeObjectURL(url), 1000);
  }

  choose.addEventListener('click', () => fileInput.click());
  fileInput.addEventListener('change', () => openFile(fileInput.files[0]));
  window.addEventListener('dragover', event => { if (event.dataTransfer.types.includes('Files')) event.preventDefault(); });
  window.addEventListener('drop', event => { if (event.dataTransfer.files.length) event.preventDefault(); });
  drop.addEventListener('dragover', event => {
    if (!event.dataTransfer.types.includes('Files')) return;
    event.preventDefault();
    if (!busy) drop.classList.add('dragging');
  });
  drop.addEventListener('dragleave', event => {
    if (!drop.contains(event.relatedTarget)) drop.classList.remove('dragging');
  });
  drop.addEventListener('drop', event => {
    event.preventDefault();
    drop.classList.remove('dragging');
    openFile(event.dataTransfer.files[0]);
  });
  for (const label of filters) {
    const button = node('button', label, 'filter');
    button.type = 'button';
    button.addEventListener('click', () => {
      selected = label;
      page = 0;
      renderRows();
    });
    element('filters').append(button);
  }
  element('prev').addEventListener('click', () => { page -= 1; renderRows(); });
  element('next').addEventListener('click', () => { page += 1; renderRows(); });
  element('export').addEventListener('click', exportCsv);
})();
