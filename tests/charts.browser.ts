import JSZip from 'jszip';
import { XlsxParser } from '../src/xlsxParser';
import { parseChartXml, renderChart, resolveChartReferences } from '../src/core/drawing/chart';

let assertions = 0;
function assert(value: unknown, message: string) {
    assertions++;
    if (!value) throw new Error(message);
}
const chartXml = (type = 'bar', extra = '', cache = true) => `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:title><c:tx><c:rich><a:p><a:r><a:t>Sales &amp; revenue</a:t></a:r></a:p></c:rich></c:tx></c:title><c:plotArea><c:${type}Chart>${extra}<c:ser><c:tx><c:v>Revenue</c:v></c:tx><c:cat><c:strRef><c:f>'Data sheet'!$A$1:$A$3</c:f>${cache ? '<c:strCache><c:pt idx="0"><c:v>First</c:v></c:pt><c:pt idx="1"><c:v>Second</c:v></c:pt><c:pt idx="2"><c:v>Third</c:v></c:pt></c:strCache>' : ''}</c:strRef></c:cat><c:val><c:numRef><c:f>'Data sheet'!$B$1:$B$3</c:f>${cache ? '<c:numCache><c:ptCount val="3"/><c:pt idx="0"><c:v>10</c:v></c:pt><c:pt idx="2"><c:v>-5</c:v></c:pt></c:numCache>' : ''}</c:numRef></c:val></c:ser></c:${type}Chart></c:plotArea><c:legend/></c:chart></c:chartSpace>`;

async function run() {
    const parsed = parseChartXml(chartXml());
    assert(parsed.title === 'Sales & revenue', 'rich title');
    assert(JSON.stringify(parsed.series[0].values) === '[10,null,-5]', 'sparse cache preserves indices and missing values');
    const gallery: string[] = [];
    for (const type of ['bar', 'line', 'area', 'pie', 'doughnut', 'scatter']) {
        const chart = parseChartXml(chartXml(type));
        chart.series[0].values = [10, 4, -5];
        if (type === 'scatter') chart.series[0].categories = ['1', '3', '7'];
        const svg = renderChart(chart);
        assert(!/NaN|Infinity|undefined/.test(svg), `${type} finite coordinates`);
        assert(!svg.includes('Unsupported'), `${type} supported`);
        assert(new DOMParser().parseFromString(svg, 'image/svg+xml').getElementsByTagName('parsererror').length === 0, `${type} valid SVG`);
        gallery.push(`<div style="width:480px;height:300px;border:1px solid #ccc">${svg}</div>`);
    }
    for (const grouping of ['stacked', 'percentStacked']) {
        const chart = parseChartXml(chartXml('bar', `<c:grouping val="${grouping}"/><c:barDir val="bar"/>`));
        chart.series.push({ name: 'Costs', categories: [], values: [5, 0, -2] });
        assert(!/NaN|Infinity|Unsupported/.test(renderChart(chart)), grouping);
    }
    const malicious = { ...parsed, title: '<script>alert(1)</script>', series: [{ ...parsed.series[0], name: '<img src=x>' }] };
    assert(!renderChart(malicious).includes('<script>'), 'title escaped');
    assert(!renderChart(malicious).includes('<img src=x>'), 'legend escaped');
    assert(renderChart({ ...parsed, type: 'bubble' }).includes('Unsupported'), 'unsupported type explicit');
    assert(renderChart({ ...parsed, series: [] }).includes('No chart data'), 'empty chart explicit');

    const zip = new JSZip();
    zip.file('xl/workbook.xml', '<workbook><sheets><sheet name="Data sheet" sheetId="1"/></sheets></workbook>');
    zip.file('xl/worksheets/sheet1.xml', '<worksheet><dimension ref="A1:B3"/><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Alpha</t></is></c><c r="B1" s="1"><v>0.25</v></c></row><row r="2"><c r="A2" t="inlineStr"><is><t>Beta</t></is></c><c r="B2" s="2"><v>1234.5</v></c></row><row r="3"><c r="B3"><v>-2</v></c></row></sheetData></worksheet>');
    zip.file('xl/styles.xml', '<styleSheet><numFmts><numFmt numFmtId="164" formatCode="&quot;$&quot;#,##0.00"/></numFmts><cellXfs><xf numFmtId="0"/><xf numFmtId="10"/><xf numFmtId="164"/></cellXfs></styleSheet>');
    zip.file('xl/worksheets/_rels/sheet1.xml.rels', '<Relationships><Relationship Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/></Relationships>');
    zip.file('xl/drawings/drawing1.xml', '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><xdr:twoCellAnchor><xdr:from><xdr:col>3</xdr:col><xdr:row>1</xdr:row></xdr:from><xdr:to><xdr:col>11</xdr:col><xdr:row>16</xdr:row></xdr:to><xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="1" name="Chart 1"/></xdr:nvGraphicFramePr><c:chart r:id="rId1"/></xdr:graphicFrame></xdr:twoCellAnchor></xdr:wsDr>');
    zip.file('xl/drawings/_rels/drawing1.xml.rels', '<Relationships><Relationship Id="rId1" Target="../charts/chart1.xml"/></Relationships>');
    zip.file('xl/charts/chart1.xml', chartXml('bar', '', false));
    const bytes = await zip.generateAsync({ type: 'arraybuffer' });
    const parser = new XlsxParser();
    const workbook = await parser.readFile(bytes, { drawings: true, styles: true });
    const sheet = workbook.workSheets[0];
    assert(sheet.drawings[0].type === 'chart', 'graphicFrame recognized');
    assert(sheet.drawings[0].chart?.series[0].values[0] === .25, 'chart relationship and formula fallback');
    assert(sheet.data[0][1].value === '.25' || sheet.data[0][1].value === '0.25', 'raw percentage retained');
    assert(sheet.data[0][1].formattedValue === '25.00%', 'percentage formatted');
    assert(sheet.data[1][1].formattedValue === '$1,234.50', 'custom currency formatted');
    const html = parser.toHTML(workbook);
    assert(html.includes('xl-chart') && html.includes('<svg'), 'chart included in HTML');
    assert(html.includes('25.00%') && html.includes('$1,234.50'), 'HTML uses formatted values');
    assert(parser.toHTMLSheet(workbook, 0).includes('25.00%'), 'single sheet uses formatted values');
    const container = document.createElement('div'); container.innerHTML = html; document.body.append(container);
    const rect = container.querySelector('.xl-chart')!.getBoundingClientRect();
    assert(rect.width > 0 && rect.height > 0, 'chart has visible dimensions');
    assert(rect.left > container.getBoundingClientRect().left + 36, 'chart anchor applied');
    const originalDrawing = await zip.file('xl/drawings/drawing1.xml')!.async('string');
    for (const anchor of ['oneCell', 'absolute']) {
        zip.file('xl/drawings/drawing1.xml', originalDrawing.replace(/twoCellAnchor/g, `${anchor}Anchor`).replace(/<xdr:to>[\s\S]*?<\/xdr:to>/, '<xdr:ext cx="3810000" cy="2857500"/>' + (anchor === 'absolute' ? '<xdr:pos x="1905000" y="952500"/>' : '')));
        const anchored = await parser.readFile(await zip.generateAsync({ type: 'arraybuffer' }), { drawings: true });
        const markup = parser.toHTMLSheet(anchored, 0);
        assert(markup.includes('width:400px;height:300px'), `${anchor} anchor size`);
        assert(!markup.includes('NaN'), `${anchor} finite placement`);
    }
    zip.file('xl/drawings/drawing1.xml', originalDrawing);
    zip.file('xl/worksheets/sheet1.xml', '<worksheet><sheetData/></worksheet>');
    const empty = await parser.readFile(await zip.generateAsync({ type: 'arraybuffer' }), { drawings: true });
    assert(parser.toHTML(empty).includes('<svg'), 'chart renders on a sheet without cell data');
    const disabled = await parser.readFile(bytes, { drawings: false });
    assert(disabled.workSheets[0].drawings.length === 0, 'drawings opt-out');
    resolveChartReferences(parsed, workbook.workSheets);
    assert(parsed.series[0].values[0] === 10, 'cached chart data retained');
    document.body.innerHTML = `<pre id="result">PASS ${assertions} assertions</pre><div style="display:flex;flex-wrap:wrap">${gallery.join('')}</div>`;
}
run().catch(error => { document.body.innerHTML = ''; const pre = document.createElement('pre'); pre.id = 'result'; pre.textContent = 'FAIL ' + error.stack; document.body.append(pre); });
