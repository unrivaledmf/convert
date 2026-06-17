const fs = require('fs');
let code = fs.readFileSync('src/utils/docxGenerator.ts', 'utf8');
code = code.replace(/globalThis\.Math\.round/g, 'Math.round');
fs.writeFileSync('src/utils/docxGenerator.ts', code);
