// Exporta en UN SOLO EXCEL los teléfonos del grupo de Avisos y de los grupos de la comunidad.
//   Hoja "Grupos":         1ª columna = Avisos, siguientes columnas = un grupo cada una
//   Hoja "Solo en Avisos": teléfonos que están en Avisos pero en ninguno de los grupos elegidos
//   Hoja "Resumen":        miembros por grupo, con y sin teléfono visible
// Uso: abre web.whatsapp.com, F12 > Consola, pega este código y pulsa Enter.

// ==XLSX-START==
function buildXlsx(sheets) {
  const enc = new TextEncoder();
  const esc = s => String(s)
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '')
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const col = n => { let s = ''; n++; while (n) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; };
  const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const RNS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';

  const sheetXml = sh => {
    const rows = sh.rows.map((r, ri) => `<row r="${ri + 1}">` + r.map((v, ci) => {
      if (v === '' || v === null || v === undefined) return '';
      const ref = col(ci) + (ri + 1);
      const st = ri === 0 ? ' s="1"' : '';
      if (typeof v === 'number') return `<c r="${ref}"${st}><v>${v}</v></c>`;
      return `<c r="${ref}" t="inlineStr"${st}><is><t xml:space="preserve">${esc(v)}</t></is></c>`;
    }).join('') + '</row>').join('');
    const cols = (sh.widths || []).length
      ? '<cols>' + sh.widths.map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`).join('') + '</cols>'
      : '';
    return `${head}<worksheet xmlns="${NS}"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>${cols}<sheetData>${rows}</sheetData></worksheet>`;
  };

  const styles = `${head}<styleSheet xmlns="${NS}"><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`;

  const files = [
    ['[Content_Types].xml', `${head}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>${sheets.map((s, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('')}</Types>`],
    ['_rels/.rels', `${head}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${RNS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`],
    ['xl/workbook.xml', `${head}<workbook xmlns="${NS}" xmlns:r="${RNS}"><sheets>${sheets.map((s, i) => `<sheet name="${esc(s.name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('')}</sheets></workbook>`],
    ['xl/_rels/workbook.xml.rels', `${head}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${sheets.map((s, i) => `<Relationship Id="rId${i + 1}" Type="${RNS}/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join('')}<Relationship Id="rId${sheets.length + 1}" Type="${RNS}/styles" Target="styles.xml"/></Relationships>`],
    ['xl/styles.xml', styles],
    ...sheets.map((s, i) => [`xl/worksheets/sheet${i + 1}.xml`, sheetXml(s)])
  ].map(([name, text]) => ({ name, data: enc.encode(text) }));

  // ZIP sin compresión
  const table = new Uint32Array(256);
  for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; table[n] = c >>> 0; }
  const crc32 = b => { let c = 0xFFFFFFFF; for (let i = 0; i < b.length; i++) c = table[(c ^ b[i]) & 0xFF] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; };

  const chunks = [], central = [];
  let offset = 0;
  for (const f of files) {
    const name = enc.encode(f.name), crc = crc32(f.data), size = f.data.length;
    const lh = new DataView(new ArrayBuffer(30));
    lh.setUint32(0, 0x04034b50, true); lh.setUint16(4, 20, true); lh.setUint16(6, 0, true); lh.setUint16(8, 0, true);
    lh.setUint16(10, 0, true); lh.setUint16(12, 0x21, true); lh.setUint32(14, crc, true);
    lh.setUint32(18, size, true); lh.setUint32(22, size, true); lh.setUint16(26, name.length, true); lh.setUint16(28, 0, true);
    chunks.push(new Uint8Array(lh.buffer), name, f.data);

    const ch = new DataView(new ArrayBuffer(46));
    ch.setUint32(0, 0x02014b50, true); ch.setUint16(4, 20, true); ch.setUint16(6, 20, true); ch.setUint16(8, 0, true);
    ch.setUint16(10, 0, true); ch.setUint16(12, 0, true); ch.setUint16(14, 0x21, true); ch.setUint32(16, crc, true);
    ch.setUint32(20, size, true); ch.setUint32(24, size, true); ch.setUint16(28, name.length, true);
    ch.setUint16(30, 0, true); ch.setUint16(32, 0, true); ch.setUint16(34, 0, true); ch.setUint16(36, 0, true);
    ch.setUint32(38, 0, true); ch.setUint32(42, offset, true);
    central.push(new Uint8Array(ch.buffer), name);
    offset += 30 + name.length + size;
  }
  const cdSize = central.reduce((s, b) => s + b.length, 0);
  const end = new DataView(new ArrayBuffer(22));
  end.setUint32(0, 0x06054b50, true); end.setUint16(8, files.length, true); end.setUint16(10, files.length, true);
  end.setUint32(12, cdSize, true); end.setUint32(16, offset, true);
  return new Blob([...chunks, ...central, new Uint8Array(end.buffer)],
    { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
}
// ==XLSX-END==

(async () => {
  const tryDo = (fn, fallback = undefined) => { try { return fn(); } catch (e) { return fallback; } };

  if (typeof window.require !== 'function') {
    console.warn('No puedo acceder a los datos internos de WhatsApp Web (require no disponible). Avisa a Claude.');
    return;
  }
  const Coll = tryDo(() => window.require('WAWebCollections'));
  if (!Coll || !Coll.Chat) {
    console.warn('No encuentro el módulo WAWebCollections. Avisa a Claude.');
    return;
  }
  const ContactApi = tryDo(() => window.require('WAWebApiContact'));

  // 1. Listar grupos (Avisos primero)
  const meta = c => tryDo(() => c.groupMetadata) || {};
  const isDefault = c => !!tryDo(() => meta(c).defaultSubgroup, false);
  const isParent = c => !!tryDo(() => meta(c).isParentGroup, false);
  const title = c => c.formattedTitle || c.name || meta(c).subject || c.id._serialized;
  const rank = c => (isDefault(c) ? 2 : isParent(c) ? 1 : 0);
  const groups = Coll.Chat.getModelsArray()
    .filter(c => c.id && c.id.server === 'g.us')
    .sort((a, b) => (rank(b) - rank(a)) || title(a).localeCompare(title(b)));
  if (!groups.length) { console.warn('No encuentro grupos.'); return; }

  console.table(groups.map((c, i) => ({ n: i + 1, grupo: title(c), avisos: rank(c) ? 'sí' : '' })));

  // 2. Elegir el grupo de Avisos
  const avisosPick = parseInt(prompt('Mira la tabla de la consola. Número del grupo de AVISOS:', '1'), 10);
  const avisos = groups[avisosPick - 1];
  if (!avisos) { console.warn('Cancelado.'); return; }

  // 3. Elegir los demás grupos (por defecto, los que pertenecen a la misma comunidad)
  const commId = tryDo(() => meta(avisos).parentGroup._serialized, '') || (isParent(avisos) ? avisos.id._serialized : '');
  const siblings = groups
    .map((c, i) => ({ c, n: i + 1 }))
    .filter(({ c }) => c !== avisos && commId && tryDo(() => meta(c).parentGroup._serialized, '') === commId && !isParent(c) && !isDefault(c))
    .map(({ n }) => n);
  const input = prompt('Números de los DEMÁS grupos (ej: 2,4,7-10).\nSi ya aparece una lista, son los grupos de esta comunidad:', siblings.join(','));
  if (input === null) { console.warn('Cancelado.'); return; }
  const picks = new Set();
  for (const part of input.split(',').map(s => s.trim()).filter(Boolean)) {
    const m = part.match(/^(\d+)\s*-\s*(\d+)$/);
    if (m) { for (let i = +m[1]; i <= +m[2]; i++) picks.add(i); }
    else if (/^\d+$/.test(part)) picks.add(+part);
  }
  const others = [...picks].filter(i => groups[i - 1] && groups[i - 1] !== avisos).sort((a, b) => a - b).map(i => groups[i - 1]);

  // 4. Sacar teléfonos de cada grupo
  const getPhones = async chat => {
    try { if (Coll.GroupMetadata && Coll.GroupMetadata.find) await Coll.GroupMetadata.find(chat.id); } catch (e) {}
    const m = chat.groupMetadata || tryDo(() => Coll.GroupMetadata.get(chat.id));
    const parts = tryDo(() => m.participants.getModelsArray(), []) || [];
    const phones = new Set();
    let sinNumero = 0;
    for (const p of parts) {
      const id = p.id;
      const contact = tryDo(() => Coll.Contact.get(id));
      const tel = (id.server === 'c.us' ? id.user : '')
        || tryDo(() => contact.phoneNumber.user, '')
        || tryDo(() => p.phoneNumber.user, '')
        || tryDo(() => ContactApi.getPhoneNumber(id).user, '')
        || '';
      if (tel) phones.add('+' + tel); else sinNumero++;
    }
    return { nombre: title(chat), miembros: parts.length, phones: [...phones].sort(), sinNumero };
  };

  console.log(`Leyendo ${others.length + 1} grupos...`);
  const avisosData = await getPhones(avisos);
  avisosData.nombre = 'Avisos - ' + avisosData.nombre;
  const othersData = [];
  for (const chat of others) othersData.push(await getPhones(chat));
  const all = [avisosData, ...othersData];

  // 5. Construir las hojas
  const maxLen = Math.max(...all.map(g => g.phones.length));
  const gruposRows = [all.map(g => g.nombre)];
  for (let i = 0; i < maxLen; i++) gruposRows.push(all.map(g => g.phones[i] || ''));

  const enAlgunGrupo = new Set(othersData.flatMap(g => g.phones));
  const soloAvisos = avisosData.phones.filter(t => !enAlgunGrupo.has(t));

  const resumenRows = [['Grupo', 'Miembros', 'Con teléfono', 'Sin teléfono visible'],
    ...all.map(g => [g.nombre, g.miembros, g.phones.length, g.sinNumero]),
    [],
    ['En Avisos pero en ningún grupo', soloAvisos.length]];

  const blob = buildXlsx([
    { name: 'Grupos', rows: gruposRows, widths: all.map(g => Math.min(45, Math.max(18, g.nombre.length + 2))) },
    { name: 'Solo en Avisos', rows: [['Teléfono'], ...soloAvisos.map(t => [t])], widths: [20] },
    { name: 'Resumen', rows: resumenRows, widths: [45, 12, 14, 20] }
  ]);

  const fileName = (title(avisos).replace(/[^\w\- ]/g, '_').trim() || 'comunidad') + '_miembros.xlsx';
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = fileName;
  a.click();

  console.table(all.map(g => ({ grupo: g.nombre, miembros: g.miembros, con_telefono: g.phones.length, sin_telefono: g.sinNumero })));
  console.log(`En Avisos pero en ningún grupo: ${soloAvisos.length}`);
  console.log(`Descargado: ${fileName}`);
})();
