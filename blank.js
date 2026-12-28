// 작성된 양식 3개에서 거래 내용을 모두 지운 빈 양식을 만든다: node blank.js <양식폴더> <출력폴더>
const { chromium } = require('playwright'); const fs = require('fs'), path = require('path');
(async () => {
  const [src, dst] = process.argv.slice(2);
  const b = await chromium.launch(), p = await b.newPage();
  await p.setContent('<meta charset=utf-8>');
  for (const n of ['jszip.min.js', 'core.js']) await p.addScriptTag({ content: fs.readFileSync(path.join(__dirname, n), 'utf-8') });
  fs.mkdirSync(dst, { recursive: true });
  for (const file of fs.readdirSync(src).filter(x => x.endsWith('.xlsx'))) {
    const out = await p.evaluate(async b64 => {
      const book = await openBook(Uint8Array.from(atob(b64), c => c.charCodeAt(0)));
      const ser = new XMLSerializer(), used = new Set(), docs = [];
      for (const sheet of book.sheets) {
        const doc = xml(await book.read(sheet.path));
        if (sheet.name === '입금내역') {
          const rows = await readRows(book, sheet);
          const hi = rows.findIndex(([, c]) => Object.values(c).some(v => /입금(액|일)/.test(String(v))));
          rows.forEach(([n], i) => { if (i !== hi) for (const c of els(getRow(doc, n), 'c')) { c.removeAttribute('t'); while (c.firstChild) c.removeChild(c.firstChild); } });
        } else if (sheet.name !== '목록') writeTab(doc, book.strings, []);
        for (const c of els(doc, 'c')) if (c.getAttribute('t') === 's') used.add(+els(c, 'v')[0].textContent);
        docs.push([sheet.path, doc]);
      }
      for (const [p, d] of docs) book.zip.file(p, ser.serializeToString(d));
      // 지워진 칸의 글자(이름 등)가 파일 안에 남지 않게 공용 문자열도 비운다
      const ss = xml(await book.read('xl/sharedStrings.xml'));
      els(ss, 'si').forEach((si, i) => { if (!used.has(i)) { while (si.firstChild) si.removeChild(si.firstChild); si.appendChild(ss.createElementNS(NS, 't')); } });
      book.zip.file('xl/sharedStrings.xml', ser.serializeToString(ss));
      if (book.zip.file('xl/calcChain.xml')) {
        book.zip.remove('xl/calcChain.xml');
        for (const p of ['[Content_Types].xml', 'xl/_rels/workbook.xml.rels'])
          book.zip.file(p, (await book.read(p)).replace(/<(Override|Relationship)\b[^>]*calcChain[^>]*\/>/g, ''));
      }
      return book.zip.generateAsync({ type: 'base64', compression: 'DEFLATE' });
    }, fs.readFileSync(path.join(src, file)).toString('base64'));
    const co = ['갓', '엠티', '피파'].find(c => file.includes(c));
    fs.writeFileSync(path.join(dst, co + '.xlsx'), Buffer.from(out, 'base64'));
  }
  await b.close();
})();
