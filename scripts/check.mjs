// Local CI: everything that must pass before a commit or release. Run with `npm run check`.
// Works offline once dependencies are installed; add --fast to skip the slower Rust steps.
import { spawnSync } from 'node:child_process';
import { readFileSync } from 'node:fs';

const fast = process.argv.includes('--fast');
const results = [];

function step(name, fn) {
  const started = Date.now();
  let error = null;
  try { fn(); } catch (err) { error = err; }
  const secs = ((Date.now() - started) / 1000).toFixed(1);
  results.push({ name, ok: !error });
  console.log(`${error ? 'FAIL' : ' ok '}  ${name} (${secs}s)`);
  if (error) console.log(String(error.message).split('\n').map((l) => `      ${l}`).join('\n'));
}

function sh(command, cwd = '.') {
  const run = spawnSync(command, { cwd, shell: true, encoding: 'utf8' });
  if (run.status !== 0) throw new Error(`${command}\n${(run.stdout + run.stderr).trim().split('\n').slice(-25).join('\n')}`);
}

step('versions match (package.json, tauri.conf.json, Cargo.toml)', () => {
  const pkg = JSON.parse(readFileSync('package.json', 'utf8')).version;
  const tauri = JSON.parse(readFileSync('src-tauri/tauri.conf.json', 'utf8')).version;
  const cargo = /^version\s*=\s*"([^"]+)"/m.exec(readFileSync('src-tauri/Cargo.toml', 'utf8'))?.[1];
  if (pkg !== tauri || pkg !== cargo) throw new Error(`package.json ${pkg}, tauri.conf.json ${tauri}, Cargo.toml ${cargo}`);
});

step('content security policy is still strict', () => {
  const csp = JSON.parse(readFileSync('src-tauri/tauri.conf.json', 'utf8')).app.security.csp;
  for (const need of ["object-src 'none'", "base-uri 'none'", "form-action 'none'", "frame-src 'none'", 'connect-src ipc: http://ipc.localhost;']) {
    if (!csp.includes(need)) throw new Error(`missing ${need}`);
  }
  if (/script-src[^;]*'unsafe-(inline|eval)'/.test(csp)) throw new Error('script-src allows unsafe-inline or unsafe-eval');
});

step('frontend unit tests', () => sh('node --test tests/*.test.mjs'));
step('frontend builds', () => sh('npm run build'));
if (!fast) {
  step('Rust unit tests (cargo test)', () => sh('cargo test --lib', 'src-tauri'));
  step('Rust lint (cargo clippy, warnings are errors)', () => sh('cargo clippy --all-targets -- -D warnings', 'src-tauri'));
}

const failed = results.filter((r) => !r.ok);
console.log(failed.length ? `\n${failed.length} of ${results.length} checks failed.` : `\nAll ${results.length} checks passed.`);
process.exit(failed.length ? 1 : 0);
