const docsUrl = 'https://docs.google.com/document/d/e/2PACX-1vRYuEJAWCqb3TKXHiO24XBo3ip9PX4z1EiWissi8ccsM2WUBsueH-KuU3_BX3deaoEk3_XD1dxjX-Wn/pub?embedded=true';

const response = await fetch(`${docsUrl}&_cb=${Date.now()}`, { cache: 'no-store' });
if (!response.ok) throw new Error(`Google Docs respondió ${response.status}`);
const html = await response.text();

function plainText(value) {
  return value
    .replace(/<br\s*\/?>/gi, ' ')
    .replace(/<[^>]*>/g, ' ')
    .replace(/&nbsp;/gi, ' ')
    .replace(/&amp;/gi, '&')
    .replace(/&lt;/gi, '<')
    .replace(/&gt;/gi, '>')
    .replace(/&quot;/gi, '"')
    .replace(/&#39;|&apos;/gi, "'")
    .replace(/&#(\d+);/g, (_, n) => String.fromCodePoint(Number(n)))
    .replace(/&#x([\da-f]+);/gi, (_, n) => String.fromCodePoint(parseInt(n, 16)))
    .replace(/\s+/g, ' ')
    .trim();
}

function normalize(value) {
  return value.toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/\s+/g, ' ').trim();
}

// Celdas en MAYÚSCULAS = títulos de sección. Sin precio = null ("Consultar").
const isTitle = text => text === text.toUpperCase() && text !== text.toLowerCase();
const prices = {};
const list = [];
const seen = {};
for (const [, tableHtml] of html.matchAll(/<table\b[^>]*>([\s\S]*?)<\/table>/gi)) {
  const sections = {};
  for (const [, rowHtml] of tableHtml.matchAll(/<tr\b[^>]*>([\s\S]*?)<\/tr>/gi)) {
    const cells = [...rowHtml.matchAll(/<(?:td|th)\b[^>]*>([\s\S]*?)<\/(?:td|th)>/gi)].map(([, cell]) => plainText(cell));
    for (let i = 0; i < cells.length; i += 2) {
      const product = cells[i];
      if (!product) continue;
      if (isTitle(product)) {
        seen[product] = (seen[product] || 0) + 1;
        sections[i] = seen[product] > 1 ? `${product} (${seen[product]})` : product;
        continue;
      }
      const match = (cells[i + 1] || '').match(/^\s*\$\s*([\d.,]+)/);
      const price = match ? Number(match[1].replace(/\D/g, '')) : null;
      const value = Number.isFinite(price) ? price : null;
      if (value !== null) prices[normalize(product)] = value;
      list.push([product, value, sections[i] || '']);
    }
  }
}

if (!Object.keys(prices).length) throw new Error('No se encontraron precios en el documento publicado');
const fs = await import('node:fs/promises');
// "_actualizado" guarda cuándo cambió algún precio por última vez. Si no cambió
// nada se conserva la fecha anterior, así el archivo queda igual y no se commitea.
let previous = {};
try { previous = JSON.parse(await fs.readFile('precios.json', 'utf8')); } catch {}
const { _actualizado: previousDate, _lista: previousList, ...previousPrices } = previous;
const fingerprint = (priceMap, items) => JSON.stringify([Object.keys(priceMap).sort().map(k => [k, priceMap[k]]), (items || []).map(([n, p]) => [normalize(n), p]).sort()]);
const changed = fingerprint(prices, list) !== fingerprint(previousPrices, previousList);
const output = { _actualizado: changed || !previousDate ? new Date().toISOString() : previousDate, ...prices, _lista: list };
await fs.writeFile('precios.json', `${JSON.stringify(output, null, 2)}\n`);
console.log(`Se sincronizaron ${Object.keys(prices).length} precios.`);
