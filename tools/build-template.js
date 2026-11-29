// Обновляет js/template-xlsx.js из template/putevoy-list-template.xlsx
const fs = require('fs'), path = require('path');
const root = path.join(__dirname, '..');
const b64 = fs.readFileSync(path.join(root, 'template/putevoy-list-template.xlsx')).toString('base64');
fs.writeFileSync(path.join(root, 'js/template-xlsx.js'),
  '// Шаблон путевого листа (копия образца «Путевой лист» в формате .xlsx), base64.\n' +
  '// Пересоздать после изменения template/putevoy-list-template.xlsx: node tools/build-template.js\n' +
  'window.TEMPLATE_XLSX = "' + b64 + '";\n');
console.log('ok', b64.length);
