/* global zip, hashwasm */
(() => {
  const MiB = 1024 ** 2;
  const maxXml = 8 * MiB;
  const maxHashBytes = 1024 * MiB;
  const base = 'https://pptx.invalid/';
  const mediaPrefix = 'ppt/media/';
  const kinds = {
    图片: 'png jpg jpeg gif webp bmp tif tiff svg emf wmf heic avif ico',
    视频: 'mp4 mov avi wmv m4v mpg mpeg webm mkv',
    音频: 'mp3 m4a wav wma ogg aac flac aif aiff mid midi',
  };

  function mediaKind(name) {
    const extension = name.split('.').at(-1).toLowerCase();
    return Object.keys(kinds).find(kind => kinds[kind].split(' ').includes(extension)) || '其他';
  }

  async function readXml(entry) {
    if (!entry) return null;
    if (entry.uncompressedSize > maxXml) throw new Error('幻灯片索引超出解析上限。');
    let size = 0;
    const chunks = [];
    await entry.getData(new WritableStream({ write(chunk) {
      size += chunk.byteLength;
      if (size > maxXml) throw new Error('幻灯片索引超出解析上限。');
      chunks.push(chunk);
    } }), { useWebWorkers: false });
    const xml = new DOMParser().parseFromString(await new Blob(chunks).text(), 'application/xml');
    if (xml.querySelector('parsererror')) throw new Error('PPTX 内的幻灯片索引无法解析。');
    return xml;
  }

  async function relations(entries, part) {
    const split = part.lastIndexOf('/');
    const relPath = `${part.slice(0, split + 1)}_rels/${part.slice(split + 1)}.rels`;
    const xml = await readXml(entries.get(relPath));
    const map = new Map();
    if (!xml) return map;
    for (const rel of xml.getElementsByTagNameNS('*', 'Relationship')) {
      const target = rel.getAttribute('Target');
      if (!target || rel.getAttribute('TargetMode')?.toLowerCase() === 'external') continue;
      const url = new URL(target, base + part);
      if (url.origin === new URL(base).origin) {
        map.set(rel.getAttribute('Id'), decodeURIComponent(url.pathname.slice(1)));
      }
    }
    return map;
  }

  async function indexSlides(entries, media, onProgress) {
    const presentation = 'ppt/presentation.xml';
    const doc = await readXml(entries.get(presentation));
    if (!doc) throw new Error('未找到 PPTX 的演示文稿索引。');
    const slideIds = Array.from(doc.getElementsByTagNameNS('*', 'sldId'));
    const links = await relations(entries, presentation);
    const byPath = new Map(media.map(item => [item.path, item]));
    for (const [index, element] of slideIds.entries()) {
      if (index % 25 === 0) onProgress(`正在定位引用页码 ${index + 1} / ${slideIds.length}…`);
      const id = Array.from(element.attributes).find(attr => attr.localName === 'id' && attr.namespaceURI)?.value;
      const part = links.get(id);
      if (!part) continue;
      const slideLinks = await relations(entries, part);
      for (const target of new Set(slideLinks.values())) byPath.get(target)?.pages.push(index + 1);
    }
    return slideIds.length;
  }

  async function markDuplicates(media, entries, onProgress) {
    const candidates = new Map();
    for (const item of media) {
      const entry = entries.get(item.path);
      const key = `${entry.uncompressedSize}:${entry.signature}`;
      if (!candidates.has(key)) candidates.set(key, []);
      candidates.get(key).push(item);
    }
    const confirmed = new Map();
    let bytesLeft = maxHashBytes;
    let skipped = 0;
    let duplicateBytes = 0;
    const pending = Array.from(candidates.values()).filter(group => group.length > 1);
    if (!pending.length) return { groups: 0, duplicateBytes, skipped };
    const hasher = await hashwasm.createSHA256();
    for (const [index, group] of pending.entries()) {
      onProgress(`正在核对重复素材 ${index + 1} / ${pending.length}…`);
      if (group.some(item => entries.get(item.path).uncompressedSize > bytesLeft / group.length)) {
        skipped += group.length;
        continue;
      }
      for (const item of group) {
        hasher.init();
        await entries.get(item.path).getData(new WritableStream({ write(chunk) {
          bytesLeft -= chunk.byteLength;
          if (bytesLeft < 0) throw new Error('重复素材校验超出解压上限。');
          hasher.update(chunk);
        } }), { useWebWorkers: false });
        const digest = hasher.digest();
        if (!confirmed.has(digest)) confirmed.set(digest, []);
        confirmed.get(digest).push(item);
      }
    }
    let groups = 0;
    for (const group of confirmed.values()) {
      if (group.length < 2) continue;
      groups += 1;
      for (const item of group) item.group = groups;
      duplicateBytes += group.reduce((sum, item) => sum + item.bytes, 0) - Math.min(...group.map(item => item.bytes));
    }
    return { groups, duplicateBytes, skipped };
  }

  async function inspectPptx(file, onProgress = () => {}) {
    const reader = new zip.ZipReader(new zip.BlobReader(file), { useWebWorkers: false });
    try {
      const entries = new Map();
      for await (const entry of reader.getEntriesGenerator()) {
        if (!entry.directory) entries.set(entry.filename, entry);
        if (entries.size > 50000) throw new Error('包内文件超过 50,000 个，已停止分析。');
      }
      const media = Array.from(entries.values())
        .filter(entry => entry.filename.startsWith(mediaPrefix))
        .map(entry => ({ path: entry.filename, name: entry.filename.split('/').at(-1),
          kind: mediaKind(entry.filename), bytes: entry.compressedSize, pages: [], group: 0 }));
      media.sort((a, b) => b.bytes - a.bytes || a.name.localeCompare(b.name));
      const slides = await indexSlides(entries, media, onProgress);
      const duplicates = await markDuplicates(media, entries, onProgress);
      return { slides, media, mediaBytes: media.reduce((sum, item) => sum + item.bytes, 0), ...duplicates };
    } finally {
      await reader.close();
    }
  }

  window.inspectPptx = inspectPptx;
})();
