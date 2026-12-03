/**
 * EndNote CWYW 引文：临时引文与域代码。
 *
 * 正式路径是「临时引文」：先在正文写 `{Author, Year #RecNum}`（EndNote 自己的未格式化
 * 引文语法），再跑 ENFormatBibliography，由 CWYW 自己建出带结果区的 EN.CITE 域。
 * 这样建出来的域可重复格式化（幂等）；手工用 Fields.Add 拼域代码不行——域没有结果区，
 * EndNote 只能把排版文本写在域外，第二次格式化就变成 `[1][1]`。
 */

export function xmlEscape(value) {
  return String(value ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

export function displayText(record) {
  const authors = record.authors ?? [];
  const first = (authors[0] ?? '').split(',')[0].trim();
  const label = authors.length > 2 ? `${first} et al.` : authors.map((a) => a.split(',')[0].trim()).join(', ');
  return `(${label} ${record.year ?? ''})`.replace(/\s+\)/, ')');
}

/**
 * EndNote 临时引文（未格式化引文）：`{作者, 年份 #记录号}`。
 * 记录号即库内 RecNum；作者/年份只是给人看的提示，EndNote 按 #记录号匹配。
 */
export function buildTempCitation(record) {
  const first = (record.authors?.[0] ?? '').split(',')[0].trim() || 'Anon';
  const year = record.year ?? '';
  return `{${first}, ${year} #${record.recId}}`;
}

export function buildCiteCode(record) {
  const rec = record.recId;
  const dbid = record.libraryId ?? '';
  const authors = (record.authors ?? []).map((a) => `<author>${xmlEscape(a)}</author>`).join('');
  const parts = [
    `<rec-number>${rec}</rec-number>`,
    `<foreign-keys><key app="EN" db-id="${xmlEscape(dbid)}" timestamp="${Math.floor(Date.now() / 1000)}">${rec}</key></foreign-keys>`,
    '<ref-type name="Journal Article">17</ref-type>',
    `<contributors><authors>${authors}</authors></contributors>`,
    `<titles><title>${xmlEscape(record.title)}</title>` +
      (record.journal ? `<secondary-title>${xmlEscape(record.journal)}</secondary-title>` : '') +
      '</titles>',
  ];
  if (record.volume) parts.push(`<volume>${xmlEscape(record.volume)}</volume>`);
  if (record.issue) parts.push(`<number>${xmlEscape(record.issue)}</number>`);
  if (record.pages) parts.push(`<pages>${xmlEscape(record.pages)}</pages>`);
  if (record.publisher) parts.push(`<publisher>${xmlEscape(record.publisher)}</publisher>`);
  if (record.place) parts.push(`<pub-location>${xmlEscape(record.place)}</pub-location>`);
  if (record.year) parts.push(`<dates><year>${xmlEscape(record.year)}</year></dates>`);
  if (record.url) parts.push(`<urls><related-urls><url>${xmlEscape(record.url)}</url></related-urls></urls>`);
  if (record.doi) parts.push(`<electronic-resource-num>${xmlEscape(record.doi)}</electronic-resource-num>`);
  if (record.isbn) parts.push(`<isbn>${xmlEscape(record.isbn)}</isbn>`);
  if (record.abstract) parts.push(`<abstract><abstract-text>${xmlEscape(record.abstract)}</abstract-text></abstract>`);
  if ((record.keywords ?? []).length) {
    parts.push(`<keywords>${record.keywords.map((k) => `<keyword>${xmlEscape(k)}</keyword>`).join('')}</keywords>`);
  }
  const first = (record.authors?.[0] ?? '').split(',')[0].trim();
  return (
    `ADDIN EN.CITE <EndNote><Cite><Author>${xmlEscape(first)}</Author><Year>${xmlEscape(record.year ?? '')}</Year>` +
    `<RecNum>${rec}</RecNum><DisplayText>${xmlEscape(displayText(record))}</DisplayText><record>${parts.join('')}</record></Cite></EndNote>`
  );
}
