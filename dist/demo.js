(function () {
  'use strict';
  const escape = text => String(text).replace(/[&<>"']/g, value => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&apos;'}[value]));
  function cell(text, width, span = 1) {
    return '<w:tc><w:tcPr><w:tcW w:w="' + width + '" w:type="dxa"/>' + (span > 1 ? '<w:gridSpan w:val="' + span + '"/>' : '') + '</w:tcPr><w:p><w:r><w:rPr><w:rFonts w:ascii="Arial" w:eastAsia="標楷體"/><w:sz w:val="24"/></w:rPr><w:t xml:space="preserve">' + escape(text) + '</w:t></w:r></w:p></w:tc>';
  }
  async function makeDemoTemplate() {
    const zip = new JSZip();
    zip.file('[Content_Types].xml', '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>');
    zip.file('_rels/.rels', '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
    zip.file('word/_rels/document.xml.rels', '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>');
    const top = '<w:tr>' + cell('適用單位', 1200) + cell('示範單位', 1900) + cell('裝備名稱', 1200) + cell('示範車輛', 1900) + cell('申請單編號', 1200) + cell('DEMO-001', 1900) + '</w:tr>';
    const second = '<w:tr>' + cell('裝備序號(車牌)', 1200) + cell('00001', 1900) + cell('裝備駐地', 1200) + cell('示範駐地', 1900) + cell('類別', 1200) + cell('維修', 1900) + '</w:tr>';
    const head = '<w:tr>' + cell('車頭照片', 1200) + cell('', 8100, 5) + '</w:tr>';
    const labels = '<w:tr>' + cell('維修零件項目', 1800) + cell('維修前', 2500) + cell('維修中', 2500) + cell('維修後', 2500) + '</w:tr>';
    const item = title => '<w:tr>' + cell(title, 1800) + cell('', 2500) + cell('', 2500) + cell('', 2500) + '</w:tr>';
    const borders = '<w:tblBorders>' + ['top','left','bottom','right','insideH','insideV'].map(edge => '<w:' + edge + ' w:val="single" w:sz="4" w:color="555555"/>').join('') + '</w:tblBorders>';
    const doc = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body><w:tbl><w:tblPr><w:tblW w:w="9300" w:type="dxa"/>' + borders + '</w:tblPr><w:tblGrid>' + Array.from({length: 6}, () => '<w:gridCol w:w="1550"/>').join('') + '</w:tblGrid>' + top + second + head + labels + item('更換濾芯（示範）') + item('檢查管線（示範）') + '</w:tbl><w:p/><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="500" w:right="500" w:bottom="500" w:left="500"/></w:sectPr></w:body></w:document>';
    zip.file('word/document.xml', doc);
    return zip.generateAsync({type: 'arraybuffer', compression: 'DEFLATE'});
  }
  window.VehiclePhotoDemo = {makeDemoTemplate};
})();
