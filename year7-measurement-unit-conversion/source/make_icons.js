const React = require('react');
const ReactDOMServer = require('react-dom/server');
const sharp = require('sharp');
const fs = require('fs');
const path = require('path');
const fa = require('react-icons/fa');

const outDir = path.join(__dirname, 'assets');
if (!fs.existsSync(outDir)) fs.mkdirSync(outDir, { recursive: true });

// icon key -> [ComponentName, color]
const jobs = [
  ['target', 'FaBullseye', 'FFFFFF'],
  ['lightbulb', 'FaLightbulb', 'FFFFFF'],
  ['ruler', 'FaRulerCombined', 'FFFFFF'],
  ['weight', 'FaWeightHanging', 'FFFFFF'],
  ['tint', 'FaTint', 'FFFFFF'],
  ['square', 'FaVectorSquare', 'FFFFFF'],
  ['cube', 'FaCube', 'FFFFFF'],
  ['alert', 'FaExclamationTriangle', 'FFFFFF'],
  ['clipboard', 'FaClipboardCheck', 'FFFFFF'],
  ['question', 'FaQuestionCircle', 'FFFFFF'],
  ['flag', 'FaFlagCheckered', 'FFFFFF'],
  ['check', 'FaCheckCircle', '1C7293'],
  ['times', 'FaTimesCircle', 'B85042'],
  ['book', 'FaBookOpen', 'FFFFFF'],
  ['grid', 'FaThLarge', 'FFFFFF'],
  ['expand', 'FaExpandArrowsAlt', 'FFFFFF'],
  ['table', 'FaTable', 'FFFFFF'],
  ['trophy', 'FaTrophy', 'FFFFFF'],
];

async function run() {
  for (const [key, comp, color] of jobs) {
    const Icon = fa[comp];
    if (!Icon) { console.error('missing', comp); continue; }
    const svg = ReactDOMServer.renderToStaticMarkup(
      React.createElement(Icon, { color: `#${color}`, style: { display: 'block' } })
    );
    const fullSvg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 512 512">${svg.replace(/<svg[^>]*>|<\/svg>/g, '')}</svg>`;
    const outPath = path.join(outDir, `${key}.png`);
    await sharp(Buffer.from(fullSvg)).resize(512, 512).png().toFile(outPath);
    console.log('wrote', outPath);
  }
}

run();
