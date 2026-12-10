const fs = require('node:fs');
const path = require('node:path');
const sharp = require('sharp');

const ordersMediaRoot = path.join(__dirname, '..', 'data', 'orders_media');
if (!fs.existsSync(ordersMediaRoot)) {
  fs.mkdirSync(ordersMediaRoot, { recursive: true });
}

/**
 * Compresses uploaded 2K/4K screenshots down to max 1280px on the longest side in JPEG (82% quality),
 * assigns clean IDs (img_1.jpg, img_2.jpg...), and persists them in a dedicated folder for future report revisions.
 *
 * @param {Array<{path:string, originalname?:string}>} rawFiles
 * @param {string} mediaSessionId
 * @param {Array<string>} comments
 * @returns {Promise<{mediaDir:string, items:Array<{fileId:string, filePath:string, width:number, height:number, comment:string}>}>}
 */
async function preprocessScreenshots(rawFiles = [], mediaSessionId, comments = []) {
  const sessionDir = path.join(ordersMediaRoot, String(mediaSessionId));
  if (!fs.existsSync(sessionDir)) {
    fs.mkdirSync(sessionDir, { recursive: true });
  }

  const items = [];
  for (let i = 0; i < rawFiles.length; i++) {
    const raw = rawFiles[i];
    if (!raw || !raw.path || !fs.existsSync(raw.path)) continue;

    const fileId = `img_${i + 1}.jpg`;
    const outPath = path.join(sessionDir, fileId);

    const info = await sharp(raw.path)
      .rotate() // respect EXIF orientation from phone cameras
      .flatten({ background: '#ffffff' })
      .resize({
        width: 1280,
        height: 1280,
        fit: 'inside',
        withoutEnlargement: true,
      })
      .jpeg({ quality: 82, mozjpeg: true })
      .toFile(outPath);

    items.push({
      fileId,
      filePath: outPath,
      width: info.width || 800,
      height: info.height || 500,
      comment: String(comments[i] || '').trim(),
    });
  }

  return {
    mediaDir: sessionDir,
    items,
  };
}

module.exports = {
  ordersMediaRoot,
  preprocessScreenshots,
};
