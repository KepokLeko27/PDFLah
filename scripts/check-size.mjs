// Lists the largest files of a build and fails if any is over the limit (Vercel Hobby: 100 MB per file).
// Usage: node scripts/check-size.mjs [dir] [limitMB]
import fs from 'node:fs';
import path from 'node:path';

const dir = path.resolve(process.argv[2] || 'dist');
const limitMB = Number(process.argv[3] || 100);

function walk(d) {
  return fs.readdirSync(d, { withFileTypes: true }).flatMap((e) => {
    const p = path.join(d, e.name);
    return e.isDirectory() ? walk(p) : [{ p, size: fs.statSync(p).size }];
  });
}

if (!fs.existsSync(dir)) {
  console.error(`${dir} does not exist: build first`);
  process.exit(1);
}
const files = walk(dir).sort((a, b) => b.size - a.size);
const mb = (n) => (n / 1024 / 1024).toFixed(2).padStart(8) + ' MB';
const total = files.reduce((s, f) => s + f.size, 0);

console.log(`\nLargest files in ${path.relative(process.cwd(), dir) || '.'} (${files.length} files, ${mb(total).trim()} total):`);
for (const f of files.slice(0, 10)) console.log(`${mb(f.size)}  ${path.relative(dir, f.p).replaceAll('\\', '/')}`);

const tooBig = files.filter((f) => f.size > limitMB * 1024 * 1024);
if (tooBig.length) {
  console.error(`\n✗ ${tooBig.length} file(s) over ${limitMB} MB: this build can't be deployed to Vercel Hobby.`);
  process.exit(1);
}
console.log(`\n✓ No file is over ${limitMB} MB.`);
