import { WorkSheet } from '../worksheet/types';

export interface ChartSeries {
    name: string;
    categories: string[];
    values: (number | null)[];
    categoryFormula?: string;
    valueFormula?: string;
    nameFormula?: string;
    color?: string;
}
export interface Chart {
    type: string;
    title: string;
    horizontal: boolean;
    grouping: string;
    legend: boolean;
    series: ChartSeries[];
}

// Match namespace URIs/local names rather than requiring a particular XML prefix.
const elements = (node: Element | Document, name: string): Element[] =>
    Array.from(node.getElementsByTagNameNS('*', name));
const first = (node: Element | Document, name: string) => elements(node, name)[0];
const text = (node: Element | Document, name: string) => first(node, name)?.textContent || '';
const points = (node: Element | undefined): string[] => {
    if (!node) return [];
    const count = Number(first(node, 'ptCount')?.getAttribute('val') || 0);
    const result: string[] = new Array(Number.isInteger(count) && count >= 0 && count <= 100000 ? count : 0);
    for (const pt of elements(node, 'pt')) {
        const idx = Number(pt.getAttribute('idx'));
        if (Number.isInteger(idx) && idx >= 0 && idx < 100000) result[idx] = text(pt, 'v');
    }
    return result;
};

export function parseChartXml(xml: string): Chart {
    const doc = new DOMParser().parseFromString(xml, 'text/xml');
    const plot = first(doc, 'plotArea');
    const plots = plot ? Array.from(plot.children).filter(e => /Chart$/.test(e.localName)) : [];
    const primary = plots[0];
    const chart: Chart = {
        type: plots.length === 1 ? primary.localName.replace(/Chart$/, '') : 'unsupported',
        title: elements(first(doc, 'title') || doc.createElement('title'), 't').map(e => e.textContent || '').join(''),
        horizontal: !!primary && first(primary, 'barDir')?.getAttribute('val') === 'bar',
        grouping: primary ? first(primary, 'grouping')?.getAttribute('val') || 'standard' : 'standard',
        legend: !!first(doc, 'legend'),
        series: [],
    };
    if (primary) for (const ser of elements(primary, 'ser')) {
        const cat = first(ser, 'cat') || first(ser, 'xVal');
        const val = first(ser, 'val') || first(ser, 'yVal');
        const tx = first(ser, 'tx');
        const color = first(ser, 'spPr');
        const rgb = color && first(color, 'srgbClr')?.getAttribute('val');
        chart.series.push({
            name: tx ? text(tx, 'v') || text(tx, 't') : '',
            categories: points(cat),
            values: Array.from(points(val), v => v !== undefined && v.trim() !== '' && Number.isFinite(Number(v)) ? Number(v) : null),
            categoryFormula: cat ? text(cat, 'f') : '',
            valueFormula: val ? text(val, 'f') : '',
            nameFormula: tx ? text(tx, 'f') : '',
            color: rgb && /^[a-f\d]{6}$/i.test(rgb) ? `#${rgb}` : undefined,
        });
    }
    return chart;
}

function referenceValues(formula: string | undefined, sheets: WorkSheet[]): (string | undefined)[] {
    if (!formula) return [];
    const match = /^(?:'((?:[^']|'')+)'|([^!]+))!\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?$/i.exec(formula);
    if (!match) return [];
    const sheet = sheets.find(s => s.name === (match[1]?.replace(/''/g, "'") || match[2]));
    if (!sheet) return [];
    const column = (s: string) => Array.from(s.toUpperCase()).reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0) - 1;
    const startCol = column(match[3]), endCol = column(match[5] || match[3]);
    const startRow = +match[4] - 1, endRow = +(match[6] || match[4]) - 1;
    if ((endRow - startRow + 1) * (endCol - startCol + 1) > 100000) return [];
    const result: (string | undefined)[] = [];
    for (let r = startRow; r <= endRow; r++) for (let c = startCol; c <= endCol; c++) result.push(sheet.data[r]?.[c]?.value);
    return result;
}

/** Resolve references when Excel did not write cached chart data. Cached data retains filtered points. */
export function resolveChartReferences(chart: Chart, sheets: WorkSheet[]): void {
    for (const series of chart.series) {
        if (!series.name) series.name = referenceValues(series.nameFormula, sheets)[0] || '';
        if (!series.categories.length) series.categories = referenceValues(series.categoryFormula, sheets).map(v => v || '');
        if (!series.values.length) series.values = referenceValues(series.valueFormula, sheets).map(v =>
            v !== undefined && v.trim() !== '' && Number.isFinite(Number(v)) ? Number(v) : null);
    }
}

const escape = (s: string) => s.replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]!));
const colors = ['#4472c4', '#ed7d31', '#a5a5a5', '#ffc000', '#5b9bd5', '#70ad47'];

/** Self-contained SVG: no scripts, remote assets, or runtime chart dependency. */
export function renderChart(chart: Chart): string {
    const title = escape(chart.title || 'Chart');
    const series = chart.series;
    const supported = ['bar', 'line', 'area', 'pie', 'doughnut', 'scatter'];
    const stacked = ['stacked', 'percentStacked'].includes(chart.grouping) && ['bar', 'line', 'area'].includes(chart.type);
    const unsupported = !supported.includes(chart.type);
    const valid = series.some(s => s.values.some(v => v !== null && Number.isFinite(v)));
    let svg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 640 400" width="100%" height="100%" role="img" aria-label="${title}" style="background:white;font:12px sans-serif"><title>${title}</title><text x="320" y="24" text-anchor="middle" font-size="18">${title}</text>`;
    if (unsupported || !valid) return svg + `<text x="320" y="190" text-anchor="middle">${unsupported ? 'Unsupported Excel chart type' : 'No chart data available'}</text></svg>`;
    const color = (i: number) => series[i]?.color || colors[i % colors.length];
    const label = (x: number, y: number, value: string, anchor = 'middle') => `<text x="${x}" y="${y}" text-anchor="${anchor}">${escape(value)}</text>`;
    const count = Math.max(...series.map(s => s.values.length));
    const x0 = 70, y0 = 50, w = 530, h = 270;
    if (chart.type === 'pie' || chart.type === 'doughnut') {
        const values = series[0].values.map(v => Math.abs(v || 0));
        const total = values.reduce((a, b) => a + b, 0);
        let angle = -Math.PI / 2;
        values.forEach((v, i) => {
            if (!v || !total) return;
            const end = angle + v / total * Math.PI * 2;
            const fill = colors[i % colors.length];
            if (v === total) svg += `<circle cx="260" cy="190" r="125" fill="${fill}"/>`;
            else svg += `<path d="M260 190 L${260 + 125 * Math.cos(angle)} ${190 + 125 * Math.sin(angle)} A125 125 0 ${end - angle > Math.PI ? 1 : 0} 1 ${260 + 125 * Math.cos(end)} ${190 + 125 * Math.sin(end)} Z" fill="${fill}"><title>${escape(series[0].categories[i] || String(i + 1))}: ${v}</title></path>`;
            if (chart.legend) svg += `<rect x="420" y="${60 + i * 20}" width="10" height="10" fill="${fill}"/>` + label(435, 70 + i * 20, series[0].categories[i] || String(i + 1), 'start');
            angle = end;
        });
        if (chart.type === 'doughnut') svg += '<circle cx="260" cy="190" r="65" fill="white"/>';
    } else {
        const positive = new Array(count).fill(0), negative = new Array(count).fill(0);
        const totals = Array.from({ length: count }, (_, i) => series.reduce((sum, s) => sum + Math.abs(s.values[i] || 0), 0));
        const starts: number[][] = [];
        const ends = series.map((s, si) => s.values.map((v, i) => {
            const value = v === null ? 0 : chart.grouping === 'percentStacked' ? v / (totals[i] || 1) : v;
            const accum = value >= 0 ? positive : negative;
            if (!starts[si]) starts[si] = [];
            starts[si][i] = stacked ? accum[i] : 0;
            if (stacked) accum[i] += value;
            return stacked ? accum[i] : value;
        }));
        const values = ends.flatMap(s => s.filter(Number.isFinite));
        let min = Math.min(0, ...values), max = Math.max(0, ...values);
        if (max === min) max = min + 1;
        const scale = (v: number) => (v - min) / (max - min);
        const horizontal = chart.type === 'bar' && chart.horizontal;
        const zero = horizontal ? x0 + scale(0) * w : y0 + h - scale(0) * h;
        for (let i = 0; i <= 5; i++) {
            const value = min + (max - min) * i / 5;
            const p = horizontal ? x0 + i / 5 * w : y0 + h - i / 5 * h;
            svg += horizontal ? `<path d="M${p} ${y0}v${h}" stroke="#ddd"/>` + label(p, y0 + h + 18, Number(value.toPrecision(4)).toString()) : `<path d="M${x0} ${p}h${w}" stroke="#ddd"/>` + label(x0 - 8, p + 4, Number(value.toPrecision(4)).toString(), 'end');
        }
        const scatterX = series.flatMap(s => s.values.map((v, i) => Number(s.categories[i])).filter(Number.isFinite));
        const xmin = Math.min(...scatterX), xmax = Math.max(...scatterX);
        if (chart.type === 'scatter' && Number.isFinite(xmin)) for (let i = 0; i <= 5; i++) {
            svg += label(x0 + i / 5 * w, y0 + h + 18, Number((xmin + (xmax - xmin) * i / 5).toPrecision(4)).toString());
        }
        series.forEach((s, si) => {
            let path = '';
            const flush = () => { if (path) svg += `<path d="${path}" fill="none" stroke="${color(si)}" stroke-width="2"/>`; path = ''; };
            s.values.forEach((raw, i) => {
                if (raw === null || !Number.isFinite(raw)) { flush(); return; }
                const v = ends[si][i];
                const base = horizontal ? x0 + scale(starts[si][i]) * w : y0 + h - scale(starts[si][i]) * h;
                const x = chart.type === 'scatter' ? x0 + (Number(s.categories[i]) - xmin) / (xmax - xmin || 1) * w : x0 + (i + .5) * w / count;
                const y = y0 + h - scale(v) * h;
                if (chart.type === 'bar') {
                    const band = (horizontal ? h : w) / count;
                    const thickness = band * .8 / (stacked ? 1 : series.length);
                    const p = (horizontal ? y0 : x0) + i * band + band * .1 + (stacked ? 0 : si * thickness);
                    svg += horizontal ? `<rect x="${Math.min(base, x0 + scale(v) * w)}" y="${p}" width="${Math.abs(scale(v) - scale(starts[si][i])) * w}" height="${thickness}" fill="${color(si)}"/>` : `<rect x="${p}" y="${Math.min(base, y)}" width="${thickness}" height="${Math.abs(y - base)}" fill="${color(si)}"/>`;
                } else if (Number.isFinite(x)) {
                    if (chart.type === 'area' && path) {
                        // Area segments retain the same baseline as bars, including negative values.
                        const previous = ends[si][i - 1];
                        const px = x0 + (i - .5) * w / count;
                        if (previous !== undefined) svg += `<path d="M${px} ${y0 + h - scale(starts[si][i - 1]) * h} L${px} ${y0 + h - scale(previous) * h} L${x} ${y} L${x} ${base} Z" fill="${color(si)}" fill-opacity=".35"/>`;
                    }
                    path += `${path ? ' L' : 'M'}${x} ${y}`;
                    svg += `<circle cx="${x}" cy="${y}" r="3" fill="${color(si)}"><title>${escape(s.name)}: ${v}</title></circle>`;
                }
            });
            if (chart.type !== 'scatter') flush();
        });
        for (let i = 0; i < count; i++) {
            if (i % Math.max(1, Math.ceil(count / 10))) continue;
            const category = series[0].categories[i] || String(i + 1);
            if (chart.type === 'scatter') continue;
            svg += horizontal ? label(x0 - 8, y0 + (i + .5) * h / count + 4, category.slice(0, 12), 'end') : label(x0 + (i + .5) * w / count, y0 + h + 18, category.slice(0, 16));
        }
        if (chart.legend) series.forEach((s, i) => { svg += `<rect x="${70 + i * 130}" y="365" width="10" height="10" fill="${color(i)}"/>` + label(85 + i * 130, 375, s.name || `Series ${i + 1}`, 'start'); });
    }
    return svg + '</svg>';
}
