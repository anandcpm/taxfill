const $ = (id) => document.getElementById(id),
  money = (n) => n.toLocaleString('en-US', { style: 'currency', currency: 'USD' }),
  inputs = ['sales', 't1', 't2', 't3'];
const row = (name, r, t) =>
  '<tr><td>' +
  name +
  '</td><td>' +
  money(r) +
  '</td><td>' +
  (t == null ? '—' : money(t)) +
  '</td></tr>';
function update() {
  const entries = inputs.map((x) => $(x).value),
    [s, a, b, c] = entries.map(Number);
  const ready = entries.every(
    (x, i) =>
      x !== '' && Number.isFinite(Number(x)) && Number(x) >= 0 && $(inputs[i]).validity.valid,
  );
  const g = a / 0.0725,
    f = b / 0.02,
    p = c / 0.01,
    valid = ready && g + f <= s + 0.01 && p <= g + 0.01;
  const date = $('period').value;
  $('context').textContent =
    $('entity').value +
    ' · ' +
    (date
      ? new Date(date + '-01T12:00:00').toLocaleDateString('en-US', {
          month: 'long',
          year: 'numeric',
        })
      : 'Select period');
  $('warn').style.display = valid && date ? 'none' : 'block';
  $('warn').textContent = !ready
    ? 'Enter four non-negative amounts.'
    : !date
      ? 'Choose a reporting period.'
      : 'Calculated taxable receipt categories exceed their expected totals. Review the inputs.';
  for (const [id, val] of [
    ['nc', a + b],
    ['nct', a + b],
    ['wake', c],
    ['wt', c],
    ['total', a + b + c],
  ])
    $(id).textContent = ready ? money(val) : '—';
  $('ncgross').innerHTML = ready
    ? [
        ['Gross receipts', s],
        ['Exempt from state tax', s - g],
      ]
        .map(([l, v]) => '<tr><td>' + l + '</td><td>' + money(v) + '</td></tr>')
        .join('')
    : '';
  $('ncrows').innerHTML = ready
    ? row('State · 4.75%', g, g * 0.0475) +
      row('Food · 2%', f, b) +
      row('County · 2%', g, g * 0.02) +
      row('Transit · 0.5%', g, g * 0.005)
    : '<tr><td colspan="3">Enter sales figures to calculate.</td></tr>';
  $('wrows').innerHTML = ready
    ? [
        ['Gross retail receipts', s],
        ['Less: non-prepared', s - p],
        ['Net prepared receipts', p],
      ]
        .map(([l, v]) => '<tr><td>' + l + '</td><td>' + money(v) + '</td></tr>')
        .join('')
    : '<tr><td>Enter sales figures to calculate.</td></tr>';
  $('download').disabled = $('print').disabled = !valid || !date;
}
const now = new Date();
$('period').value = now.getFullYear() + '-' + String(now.getMonth() + 1).padStart(2, '0');
for (const id of [...inputs, 'entity', 'period']) $(id).addEventListener('input', update);
$('reset').onclick = () => {
  ['30000.00', '450.00', '400.00', '10.00'].forEach((v, i) => ($(inputs[i]).value = v));
  update();
};
$('print').onclick = () => window.print(); // Package the styled workbook template locally as an XLSX (ZIP, stored entries).
const xlsxParts = {
  'xl/workbook.xml':
    '<?xml version="1.0" encoding="utf-8"?><x:workbook xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><x:sheets><x:sheet name="TaxFill" sheetId="1" r:id="Rb1f94675e0e1468f" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" /><\/x:sheets><x:calcPr calcMode="autoNoTable" iterate="1" iterateCount="100" iterateDelta="0.001" /><\/x:workbook>',
  'xl/styles.xml':
    '<?xml version="1.0" encoding="utf-8"?><x:styleSheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><x:numFmts count="1"><x:numFmt numFmtId="200" formatCode="&quot;$&quot;#,##0.00" /><\/x:numFmts><x:fonts count="8"><x:font><x:sz val="11" /><x:name val="Helvetica Neue" /><\/x:font><x:font><x:sz val="10" /><x:color rgb="FF24384A" /><x:name val="Helvetica Neue" /><\/x:font><x:font><x:b /><x:sz val="14" /><x:color rgb="FF163B63" /><x:name val="Helvetica Neue" /><\/x:font><x:font><x:b /><x:sz val="10" /><x:color rgb="FF24384A" /><x:name val="Helvetica Neue" /><\/x:font><x:font><x:b /><x:sz val="10" /><x:color rgb="FF163B63" /><x:name val="Helvetica Neue" /><\/x:font><x:font><x:sz val="10" /><x:color rgb="FF163B63" /><x:name val="Helvetica Neue" /><\/x:font><x:font><x:i /><x:sz val="10" /><x:color rgb="FF24384A" /><x:name val="Helvetica Neue" /><\/x:font><x:font><x:i /><x:sz val="10" /><x:color rgb="FF526B82" /><x:name val="Helvetica Neue" /><\/x:font><\/x:fonts><x:fills count="6"><x:fill><x:patternFill patternType="none" /><\/x:fill><x:fill><x:patternFill patternType="gray125" /><\/x:fill><x:fill><x:patternFill patternType="solid"><x:fgColor rgb="FFDDECF8" /><\/x:patternFill><\/x:fill><x:fill><x:patternFill patternType="solid"><x:fgColor rgb="FFF0F5F9" /><\/x:patternFill><\/x:fill><x:fill><x:patternFill patternType="solid"><x:fgColor rgb="FFE7F2FC" /><\/x:patternFill><\/x:fill><x:fill><x:patternFill patternType="solid"><x:fgColor rgb="FFFFF2D1" /><\/x:patternFill><\/x:fill><\/x:fills><x:borders count="3"><x:border><x:left /><x:right /><x:top /><x:bottom /><x:diagonal /><\/x:border><x:border><x:left /><x:right /><x:top /><x:bottom style="thin"><x:color rgb="FFB5CFE5" /><\/x:bottom><x:diagonal /><\/x:border><x:border><x:left /><x:right /><x:top style="thin"><x:color rgb="FFB5CFE5" /><\/x:top><x:bottom /><x:diagonal /><\/x:border><\/x:borders><x:cellStyleXfs count="1"><x:xf numFmtId="0" fontId="0" fillId="0" borderId="0" /><\/x:cellStyleXfs><x:cellXfs count="20"><x:xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" /><x:xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1" /><x:xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><x:alignment vertical="center" /><\/x:xf><x:xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><x:alignment vertical="center" /><\/x:xf><x:xf numFmtId="0" fontId="2" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><x:alignment vertical="center" /><\/x:xf><x:xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><x:alignment vertical="center" /><\/x:xf><x:xf numFmtId="0" fontId="3" fillId="2" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><x:alignment vertical="center" /><\/x:xf><x:xf numFmtId="0" fontId="4" fillId="2" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><x:alignment vertical="center" /><\/x:xf><x:xf numFmtId="0" fontId="1" fillId="3" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><x:alignment vertical="center" /><\/x:xf><x:xf numFmtId="0" fontId="3" fillId="3" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><x:alignment vertical="center" /><\/x:xf><x:xf numFmtId="0" fontId="1" fillId="4" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><x:alignment vertical="center" /><\/x:xf><x:xf numFmtId="0" fontId="3" fillId="4" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><x:alignment vertical="center" /><\/x:xf><x:xf numFmtId="0" fontId="3" fillId="4" borderId="2" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><x:alignment vertical="center" /><\/x:xf><x:xf numFmtId="0" fontId="1" fillId="5" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><x:alignment vertical="center" /><\/x:xf><x:xf numFmtId="0" fontId="5" fillId="5" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><x:alignment vertical="center" /><\/x:xf><x:xf numFmtId="200" fontId="5" fillId="5" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><x:alignment vertical="center" /><\/x:xf><x:xf numFmtId="200" fontId="1" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><x:alignment vertical="center" /><\/x:xf><x:xf numFmtId="200" fontId="3" fillId="4" borderId="2" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><x:alignment vertical="center" /><\/x:xf><x:xf numFmtId="0" fontId="6" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><x:alignment vertical="center" /><\/x:xf><x:xf numFmtId="0" fontId="7" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><x:alignment vertical="center" /><\/x:xf><\/x:cellXfs><x:cellStyles count="1"><x:cellStyle name="Normal" xfId="0" /><\/x:cellStyles><\/x:styleSheet>',
  'xl/theme/theme1.xml':
    '<?xml version="1.0" encoding="utf-8"?><a:theme name="ChatGPT" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:clrScheme name="ChatGPT"><a:dk1><a:sysClr val="windowText" lastClr="000000" /><\/a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF" /><\/a:lt1><a:dk2><a:srgbClr val="163B63" /><\/a:dk2><a:lt2><a:srgbClr val="E8E8E8" /><\/a:lt2><a:accent1><a:srgbClr val="2876B5" /><\/a:accent1><a:accent2><a:srgbClr val="F4CF68" /><\/a:accent2><a:accent3><a:srgbClr val="526B82" /><\/a:accent3><a:accent4><a:srgbClr val="83B7DF" /><\/a:accent4><a:accent5><a:srgbClr val="A02B93" /><\/a:accent5><a:accent6><a:srgbClr val="B5CFE5" /><\/a:accent6><a:hlink><a:srgbClr val="467886" /><\/a:hlink><a:folHlink><a:srgbClr val="96607D" /><\/a:folHlink><\/a:clrScheme><a:fontScheme name="Office"><a:majorFont><a:latin typeface="Helvetica Neue" /><a:ea typeface="Calibri Light" /><a:cs typeface="Calibri Light" /><\/a:majorFont><a:minorFont><a:latin typeface="Helvetica Neue" /><a:ea typeface="Calibri" /><a:cs typeface="Calibri" /><\/a:minorFont><\/a:fontScheme><a:fmtScheme name="ChatGPT"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr" /><\/a:solidFill><a:gradFill><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"><a:tint val="67000" /><a:lumMod val="110000" /><a:satMod val="105000" /><\/a:schemeClr><\/a:gs><a:gs pos="50000"><a:schemeClr val="phClr"><a:tint val="73000" /><a:lumMod val="105000" /><a:satMod val="103000" /><\/a:schemeClr><\/a:gs><a:gs pos="100000"><a:schemeClr val="phClr"><a:tint val="81000" /><a:lumMod val="105000" /><a:satMod val="109000" /><\/a:schemeClr><\/a:gs><\/a:gsLst><a:lin ang="5400000" scaled="0" /><\/a:gradFill><a:gradFill><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"><a:tint val="94000" /><a:lumMod val="102000" /><a:satMod val="103000" /><\/a:schemeClr><\/a:gs><a:gs pos="50000"><a:schemeClr val="phClr"><a:shade val="100000" /><a:lumMod val="100000" /><a:satMod val="110000" /><\/a:schemeClr><\/a:gs><a:gs pos="100000"><a:schemeClr val="phClr"><a:shade val="78000" /><a:lumMod val="99000" /><a:satMod val="120000" /><\/a:schemeClr><\/a:gs><\/a:gsLst><a:lin ang="5400000" scaled="0" /><\/a:gradFill><\/a:fillStyleLst><a:lnStyleLst><a:ln w="12700"><a:solidFill><a:schemeClr val="phClr" /><\/a:solidFill><a:prstDash val="solid" /><\/a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr" /><\/a:solidFill><a:prstDash val="solid" /><\/a:ln><a:ln w="25400"><a:solidFill><a:schemeClr val="phClr" /><\/a:solidFill><a:prstDash val="solid" /><\/a:ln><\/a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst /><\/a:effectStyle><a:effectStyle><a:effectLst /><\/a:effectStyle><a:effectStyle><a:effectLst><a:outerShdw blurRad="57150" dist="19050" dir="5400000"><a:srgbClr val="000000"><a:alpha val="63000" /><\/a:srgbClr><\/a:outerShdw><\/a:effectLst><\/a:effectStyle><\/a:effectStyleLst><a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr" /><\/a:solidFill><a:solidFill><a:schemeClr val="phClr"><a:tint val="95000" /><a:satMod val="170000" /><\/a:schemeClr><\/a:solidFill><a:gradFill><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"><a:tint val="93000" /><a:shade val="98000" /><a:lumMod val="102000" /><a:satMod val="150000" /><\/a:schemeClr><\/a:gs><a:gs pos="50000"><a:schemeClr val="phClr"><a:tint val="98000" /><a:shade val="90000" /><a:lumMod val="103000" /><a:satMod val="130000" /><\/a:schemeClr><\/a:gs><a:gs pos="100000"><a:schemeClr val="phClr"><a:shade val="63000" /><a:satMod val="120000" /><\/a:schemeClr><\/a:gs><\/a:gsLst><a:lin ang="5400000" scaled="0" /><\/a:gradFill><\/a:bgFillStyleLst><\/a:fmtScheme><\/a:themeElements><\/a:theme>',
  'xl/sharedStrings.xml':
    '<?xml version="1.0" encoding="utf-8"?><x:sst xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main" />',
  'xl/worksheets/sheet1.xml':
    '<?xml version="1.0" encoding="utf-8"?><x:worksheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><x:sheetViews><x:sheetView showGridLines="0" workbookViewId="0" /><\/x:sheetViews><x:sheetFormatPr defaultRowHeight="15" /><x:cols><x:col min="1" max="1" width="2.8299999237060547" hidden="0" customWidth="1" /><x:col min="2" max="2" width="43" hidden="0" customWidth="1" /><x:col min="3" max="3" width="22" hidden="0" customWidth="1" /><x:col min="4" max="4" width="34" hidden="0" customWidth="1" /><\/x:cols><x:sheetData><x:row r="2" ht="22" customHeight="1"><x:c r="B2" s="4" t="str"><x:v>TaxFill | Monthly tax return summary<\/x:v><\/x:c><x:c r="C2" s="4" /><x:c r="D2" s="4" /><\/x:row><x:row r="3" ht="15" customHeight="1"><x:c r="B3" s="2" t="str"><x:v>TaxFill<\/x:v><\/x:c><x:c r="C3" s="2" /><x:c r="D3" s="2" /><\/x:row><x:row r="4" ht="15" customHeight="1"><x:c r="B4" s="2" /><x:c r="C4" s="2" /><x:c r="D4" s="2" /><\/x:row><x:row r="5" ht="15" customHeight="1"><x:c r="B5" s="2" t="str"><x:v>Business<\/x:v><\/x:c><x:c r="C5" s="14" t="str"><x:v>ACME Inc<\/x:v><\/x:c><x:c r="D5" s="2" /><\/x:row><x:row r="6" ht="15" customHeight="1"><x:c r="B6" s="2" t="str"><x:v>Reporting period<\/x:v><\/x:c><x:c r="C6" s="14" t="str"><x:v>December 2026<\/x:v><\/x:c><x:c r="D6" s="2" /><\/x:row><x:row r="7" ht="15" customHeight="1"><x:c r="B7" s="2" /><x:c r="C7" s="2" /><x:c r="D7" s="2" /><\/x:row><x:row r="8" ht="19" customHeight="1"><x:c r="B8" s="7" t="str"><x:v>Monthly sales and taxes collected<\/x:v><\/x:c><x:c r="C8" s="7" /><x:c r="D8" s="7" /><\/x:row><x:row r="9" ht="15" customHeight="1"><x:c r="B9" s="2" t="str"><x:v>Net Sales<\/x:v><\/x:c><x:c r="C9" s="15" t="n"><x:v>30000<\/x:v><\/x:c><x:c r="D9" s="2" /><\/x:row><x:row r="10" ht="15" customHeight="1"><x:c r="B10" s="2" t="str"><x:v>NC General 7.25%<\/x:v><\/x:c><x:c r="C10" s="15" t="n"><x:v>450<\/x:v><\/x:c><x:c r="D10" s="2" t="str"><x:v>NC combined sales tax — 7.25%<\/x:v><\/x:c><\/x:row><x:row r="11" ht="15" customHeight="1"><x:c r="B11" s="2" t="str"><x:v>NC Food 2%<\/x:v><\/x:c><x:c r="C11" s="15" t="n"><x:v>400<\/x:v><\/x:c><x:c r="D11" s="2" t="str"><x:v>NC qualifying food — 2%<\/x:v><\/x:c><\/x:row><x:row r="12" ht="15" customHeight="1"><x:c r="B12" s="2" t="str"><x:v>Wake Food &amp; Bev 1%<\/x:v><\/x:c><x:c r="C12" s="15" t="n"><x:v>10<\/x:v><\/x:c><x:c r="D12" s="2" t="str"><x:v>Wake prepared food — 1%<\/x:v><\/x:c><\/x:row><x:row r="13" ht="15" customHeight="1"><x:c r="B13" s="2" /><x:c r="C13" s="2" /><x:c r="D13" s="2" /><\/x:row><x:row r="14" ht="19" customHeight="1"><x:c r="B14" s="7" t="str"><x:v>Tax summary<\/x:v><\/x:c><x:c r="C14" s="7" /><x:c r="D14" s="7" /><\/x:row><x:row r="15" ht="15" customHeight="1"><x:c r="B15" s="2" t="str"><x:v>NC Sales &amp; Use Tax<\/x:v><\/x:c><x:c r="C15" s="16" t="n"><x:f>D27<\/x:f><x:v>850<\/x:v><\/x:c><x:c r="D15" s="2" /><\/x:row><x:row r="16" ht="15" customHeight="1"><x:c r="B16" s="2" t="str"><x:v>Wake Food &amp; Beverage Tax<\/x:v><\/x:c><x:c r="C16" s="16" t="n"><x:f>D34<\/x:f><x:v>10<\/x:v><\/x:c><x:c r="D16" s="2" /><\/x:row><x:row r="17" ht="15" customHeight="1"><x:c r="B17" s="12" t="str"><x:v>Total collected tax<\/x:v><\/x:c><x:c r="C17" s="17" t="n"><x:f>SUM(C15:C16)<\/x:f><x:v>860<\/x:v><\/x:c><x:c r="D17" s="12" /><\/x:row><x:row r="18" ht="15" customHeight="1"><x:c r="B18" s="2" /><x:c r="C18" s="2" /><x:c r="D18" s="2" /><\/x:row><x:row r="19" ht="19" customHeight="1"><x:c r="B19" s="7" t="str"><x:v>NC Sales &amp; Use Tax (E-500)<\/x:v><\/x:c><x:c r="C19" s="7" /><x:c r="D19" s="7" /><\/x:row><x:row r="20" ht="15" customHeight="1"><x:c r="B20" s="2" t="str"><x:v>Gross receipts<\/x:v><\/x:c><x:c r="C20" s="16" t="n"><x:f>C9<\/x:f><x:v>30000<\/x:v><\/x:c><x:c r="D20" s="16" /><\/x:row><x:row r="21" ht="15" customHeight="1"><x:c r="B21" s="2" t="str"><x:v>Exempt from state tax<\/x:v><\/x:c><x:c r="C21" s="16" t="n"><x:f>C20-C23<\/x:f><x:v>23793.103448275862<\/x:v><\/x:c><x:c r="D21" s="16" /><\/x:row><x:row r="22" ht="15" customHeight="1"><x:c r="B22" s="9" t="str"><x:v>Tax category<\/x:v><\/x:c><x:c r="C22" s="9" t="str"><x:v>Receipts<\/x:v><\/x:c><x:c r="D22" s="9" t="str"><x:v>Tax<\/x:v><\/x:c><\/x:row><x:row r="23" ht="15" customHeight="1"><x:c r="B23" s="2" t="str"><x:v>State (4.75%)<\/x:v><\/x:c><x:c r="C23" s="16" t="n"><x:f>C10/7.25%<\/x:f><x:v>6206.896551724139<\/x:v><\/x:c><x:c r="D23" s="16" t="n"><x:f>C23*4.75%<\/x:f><x:v>294.82758620689657<\/x:v><\/x:c><\/x:row><x:row r="24" ht="15" customHeight="1"><x:c r="B24" s="2" t="str"><x:v>Food (2%)<\/x:v><\/x:c><x:c r="C24" s="16" t="n"><x:f>C11/2%<\/x:f><x:v>20000<\/x:v><\/x:c><x:c r="D24" s="16" t="n"><x:f>C24*2%<\/x:f><x:v>400<\/x:v><\/x:c><\/x:row><x:row r="25" ht="15" customHeight="1"><x:c r="B25" s="2" t="str"><x:v>County (2%)<\/x:v><\/x:c><x:c r="C25" s="16" t="n"><x:f>C23<\/x:f><x:v>6206.896551724139<\/x:v><\/x:c><x:c r="D25" s="16" t="n"><x:f>C25*2%<\/x:f><x:v>124.13793103448278<\/x:v><\/x:c><\/x:row><x:row r="26" ht="15" customHeight="1"><x:c r="B26" s="2" t="str"><x:v>Transit (0.5%)<\/x:v><\/x:c><x:c r="C26" s="16" t="n"><x:f>C23<\/x:f><x:v>6206.896551724139<\/x:v><\/x:c><x:c r="D26" s="16" t="n"><x:f>C26*0.5%<\/x:f><x:v>31.034482758620694<\/x:v><\/x:c><\/x:row><x:row r="27" ht="15" customHeight="1"><x:c r="B27" s="12" t="str"><x:v>NC tax total<\/x:v><\/x:c><x:c r="C27" s="17" /><x:c r="D27" s="17" t="n"><x:f>SUM(D23:D26)<\/x:f><x:v>850<\/x:v><\/x:c><\/x:row><x:row r="28" ht="15" customHeight="1"><x:c r="B28" s="2" /><x:c r="C28" s="2" /><x:c r="D28" s="2" /><\/x:row><x:row r="29" ht="19" customHeight="1"><x:c r="B29" s="7" t="str"><x:v>Wake County Food &amp; Beverage Tax<\/x:v><\/x:c><x:c r="C29" s="7" /><x:c r="D29" s="7" /><\/x:row><x:row r="30" ht="15" customHeight="1"><x:c r="B30" s="9" t="str"><x:v>Receipt category<\/x:v><\/x:c><x:c r="C30" s="9" t="str"><x:v>Receipts<\/x:v><\/x:c><x:c r="D30" s="9" t="str"><x:v>Tax<\/x:v><\/x:c><\/x:row><x:row r="31" ht="15" customHeight="1"><x:c r="B31" s="2" t="str"><x:v>Gross retail receipts<\/x:v><\/x:c><x:c r="C31" s="16" t="n"><x:f>C9<\/x:f><x:v>30000<\/x:v><\/x:c><x:c r="D31" s="16" /><\/x:row><x:row r="32" ht="15" customHeight="1"><x:c r="B32" s="2" t="str"><x:v>Less: non-prepared<\/x:v><\/x:c><x:c r="C32" s="16" t="n"><x:f>C31-C33<\/x:f><x:v>29000<\/x:v><\/x:c><x:c r="D32" s="16" /><\/x:row><x:row r="33" ht="15" customHeight="1"><x:c r="B33" s="2" t="str"><x:v>Net prepared receipts<\/x:v><\/x:c><x:c r="C33" s="16" t="n"><x:f>C12/1%<\/x:f><x:v>1000<\/x:v><\/x:c><x:c r="D33" s="16" t="n"><x:f>C33*1%<\/x:f><x:v>10<\/x:v><\/x:c><\/x:row><x:row r="34" ht="15" customHeight="1"><x:c r="B34" s="12" t="str"><x:v>Wake tax total<\/x:v><\/x:c><x:c r="C34" s="17" /><x:c r="D34" s="17" t="n"><x:f>D33<\/x:f><x:v>10<\/x:v><\/x:c><\/x:row><x:row r="35" ht="15" customHeight="1"><x:c r="B35" s="2" /><x:c r="C35" s="2" /><x:c r="D35" s="2" /><\/x:row><x:row r="36" ht="15" customHeight="1"><x:c r="B36" s="19" t="str"><x:v>Disclaimer: For illustrative and informational purposes only.<\/x:v><\/x:c><x:c r="C36" s="19" /><x:c r="D36" s="19" /><\/x:row><x:row r="37" ht="15" customHeight="1"><x:c r="B37" s="19" t="str"><x:v>Verify all details with a qualified tax preparer before filing.<\/x:v><\/x:c><x:c r="C37" s="19" /><x:c r="D37" s="19" /><\/x:row><x:row r="38" ht="15" customHeight="1"><x:c r="B38" s="19" t="str"><x:v>No return or payment has been submitted.<\/x:v><\/x:c><x:c r="C38" s="19" /><x:c r="D38" s="19" /><\/x:row><\/x:sheetData><x:mergeCells><x:mergeCell ref="B2:D2" /><x:mergeCell ref="B8:D8" /><x:mergeCell ref="B14:D14" /><x:mergeCell ref="B19:D19" /><x:mergeCell ref="B29:D29" /><x:mergeCell ref="B36:D36" /><x:mergeCell ref="B37:D37" /><x:mergeCell ref="B38:D38" /><\/x:mergeCells><\/x:worksheet>',
  '_rels/.rels':
    '﻿<?xml version="1.0" encoding="utf-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="/xl/workbook.xml" Id="Rbef492ed01bc4f6a" /><\/Relationships>',
  'xl/_rels/workbook.xml.rels':
    '﻿<?xml version="1.0" encoding="utf-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="/xl/styles.xml" Id="R2d5efca845d440d2" /><Relationship Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="/xl/theme/theme1.xml" Id="R782832720e5b4b24" /><Relationship Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="/xl/sharedStrings.xml" Id="Rb7d004f31f484a52" /><Relationship Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="/xl/worksheets/sheet1.xml" Id="Rb1f94675e0e1468f" /><\/Relationships>',
  '[Content_Types].xml':
    '﻿<?xml version="1.0" encoding="utf-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml" /><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml" /><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml" /><Override PartName="/xl/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml" /><Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml" /><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml" /><\/Types>',
};
const xmlText = (x) =>
  String(x)
    .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
function zipXlsx(parts) {
  const enc = new TextEncoder(),
    local = [],
    central = [];
  let offset = 0;
  const table = Uint32Array.from({ length: 256 }, (_, i) => {
    let c = i;
    for (let j = 0; j < 8; j++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    return c >>> 0;
  });
  function crc(b) {
    let c = 0xffffffff;
    for (const x of b) c = table[(c ^ x) & 255] ^ (c >>> 8);
    return (c ^ 0xffffffff) >>> 0;
  }
  function header(n) {
    const b = new Uint8Array(n),
      d = new DataView(b.buffer);
    return { b, u16: (i, v) => d.setUint16(i, v, true), u32: (i, v) => d.setUint32(i, v, true) };
  }
  for (const [name, content] of Object.entries(parts)) {
    const n = enc.encode(name),
      bytes = enc.encode(content),
      c = crc(bytes),
      h = header(30),
      k = header(46);
    h.u32(0, 0x04034b50);
    h.u16(4, 20);
    h.u16(6, 0x800);
    h.u16(12, 33);
    h.u32(14, c);
    h.u32(18, bytes.length);
    h.u32(22, bytes.length);
    h.u16(26, n.length);
    k.u32(0, 0x02014b50);
    k.u16(4, 20);
    k.u16(6, 20);
    k.u16(8, 0x800);
    k.u16(14, 33);
    k.u32(16, c);
    k.u32(20, bytes.length);
    k.u32(24, bytes.length);
    k.u16(28, n.length);
    k.u32(42, offset);
    local.push(h.b, n, bytes);
    central.push(k.b, n);
    offset += h.b.length + n.length + bytes.length;
  }
  const e = header(22),
    count = Object.keys(parts).length;
  e.u32(0, 0x06054b50);
  e.u16(8, count);
  e.u16(10, count);
  e.u32(
    12,
    central.reduce((sum, b) => sum + b.length, 0),
  );
  e.u32(16, offset);
  return new Blob([...local, ...central, e.b], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
}
function buildXlsx(business, period, s, a, b, c) {
  const g = a / 0.0725,
    f = b / 0.02,
    p = c / 0.01;
  const values = {
    C5: business,
    C6: period,
    C9: s,
    C10: a,
    C11: b,
    C12: c,
    C15: a + b,
    C16: c,
    C17: a + b + c,
    C20: s,
    C21: s - g,
    C23: g,
    D23: g * 0.0475,
    C24: f,
    D24: b,
    C25: g,
    D25: g * 0.02,
    C26: g,
    D26: g * 0.005,
    D27: a + b,
    C31: s,
    C32: s - p,
    C33: p,
    D33: c,
    D34: c,
  };
  const parts = { ...xlsxParts };
  let sheet = parts['xl/worksheets/sheet1.xml'];
  for (const [cell, value] of Object.entries(values)) {
    const expr = new RegExp(
      '(<x:c\\b[^>]*\\br="' + cell + '"[^>]*>[\\s\\S]*?<x:v>)[\\s\\S]*?(</x:v>[\\s\\S]*?</x:c>)',
    );
    if (!expr.test(sheet)) throw Error('Missing export cell ' + cell);
    sheet = sheet.replace(expr, (_, start, end) => start + xmlText(value) + end);
  }
  parts['xl/worksheets/sheet1.xml'] = sheet;
  return zipXlsx(parts);
}
function downloadXlsx() {
  if ($('download').disabled) return;
  const [s, a, b, c] = inputs.map((id) => Number($(id).value)),
    period = $('period').value,
    business = $('entity').value.trim() || 'Business';
  const month = new Date(period + '-01T12:00:00').toLocaleDateString('en-US', {
    month: 'long',
    year: 'numeric',
  });
  const blob = buildXlsx(business, month, s, a, b, c),
    url = URL.createObjectURL(blob),
    link = document.createElement('a');
  link.href = url;
  link.download =
    'TaxFill - ' + business.replace(/[\\/:*?"<>|\x00-\x1f]/g, '-') + ' - ' + period + '.xlsx';
  document.body.append(link);
  link.click();
  link.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

$('download').onclick = downloadXlsx;
update();
