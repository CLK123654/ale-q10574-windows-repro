import crypto from 'node:crypto';
import fs from 'node:fs';
import fsp from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import process from 'node:process';
import { spawn } from 'node:child_process';
import { inflateRawSync } from 'node:zlib';

const repo = path.resolve(import.meta.dirname, '..');
const artifacts = path.join(repo, 'artifacts');
const evidence = path.join(repo, 'verification', 'evidence');
const names = ['输入数据包.zip', 'reference.zip', '关键标准答案.xlsx', '任务规格转化.xlsx'];
const expectedSha = {
  '输入数据包.zip': '408757f73c81013c0fec87addcd205feed3b83f305c1470b5bda4c7804a92337',
  'reference.zip': '20f3a8afe0af41ecd39ae7155cbcad99594d690bb48bd0accb7587be57e02b15',
  '关键标准答案.xlsx': '7563bf43e9820933294b30c0fae4d02f34e55cdbc9ee54e21c71bfeebe730737',
  '任务规格转化.xlsx': '435523dd4e3042613ea1dc61ec47cc671b16f48abca849d22adf4f1b43386bf0',
};
const inputMembers = [
  'input_data/README.md',
  'input_data/data/range_policy.json',
  'input_data/data/segment_catalog.csv',
  'input_data/origin_segments/fra_01_s0.log.gz',
  'input_data/origin_segments/fra_01_s1.log.gz',
  'input_data/origin_segments/lax_00_s0.log.gz',
  'input_data/origin_segments/lax_00_s1.log.gz',
  'input_data/origin_segments/sin_00_s0.log.gz',
  'input_data/package.json',
  'input_data/starter/rebuild_origin_index.mjs',
  'input_data/tools/run-task.mjs',
].sort();
const delivery = [
  'output/missing_segments.csv',
  'output/range_manifest.csv',
  'output/rebuild_origin_index.mjs',
  'output/reconstructed/origin_replay_2026-07-29.ndjson',
  'output/reconstruction_report.json',
  'output/segment_index.json',
].sort();
const assert = (value, message) => { if (!value) throw new Error(message); };
const sha = (value) => crypto.createHash('sha256').update(value).digest('hex');
const shaFile = (file) => sha(fs.readFileSync(file));

function zip(file) {
  const data = fs.readFileSync(file);
  let end = -1;
  for (let index = data.length - 22; index >= Math.max(0, data.length - 65557); index -= 1) {
    if (data.readUInt32LE(index) === 0x06054b50) { end = index; break; }
  }
  assert(end >= 0, 'ZIP目录缺失');
  const count = data.readUInt16LE(end + 10);
  let offset = data.readUInt32LE(end + 16);
  const output = new Map();
  for (let index = 0; index < count; index += 1) {
    assert(data.readUInt32LE(offset) === 0x02014b50, 'ZIP目录损坏');
    const method = data.readUInt16LE(offset + 10);
    const size = data.readUInt32LE(offset + 20);
    const plain = data.readUInt32LE(offset + 24);
    const nameLength = data.readUInt16LE(offset + 28);
    const extraLength = data.readUInt16LE(offset + 30);
    const commentLength = data.readUInt16LE(offset + 32);
    const local = data.readUInt32LE(offset + 42);
    const name = data.subarray(offset + 46, offset + 46 + nameLength).toString('utf8').replaceAll('\\', '/');
    const localNameLength = data.readUInt16LE(local + 26);
    const localExtraLength = data.readUInt16LE(local + 28);
    const start = local + 30 + localNameLength + localExtraLength;
    if (!name.endsWith('/')) {
      const raw = data.subarray(start, start + size);
      const body = method === 0 ? raw : method === 8 ? inflateRawSync(raw) : null;
      assert(body && body.length === plain, `ZIP成员损坏${name}`);
      output.set(name, body);
    }
    offset += 46 + nameLength + extraLength + commentLength;
  }
  return output;
}

async function extract(file, destination) {
  for (const [name, bytes] of zip(file)) {
    const target = path.resolve(destination, ...name.split('/'));
    assert(target.startsWith(path.resolve(destination) + path.sep), 'ZIP路径越界');
    await fsp.mkdir(path.dirname(target), { recursive: true });
    await fsp.writeFile(target, bytes);
  }
}

function sheets(file) {
  const xml = zip(file).get('xl/workbook.xml')?.toString('utf8') ?? '';
  return [...xml.matchAll(/<(?:[A-Za-z]+:)?sheet[^>]+name="([^"]+)"/gu)].map((match) => match[1]);
}

async function run(command, args, cwd) {
  const start = Date.now();
  return new Promise((resolve) => {
    const child = spawn(command, args, { cwd, env: process.env, windowsHide: true });
    let stdout = '';
    let stderr = '';
    let done = false;
    child.stdout.on('data', (value) => stdout += value);
    child.stderr.on('data', (value) => stderr += value);
    child.on('error', (error) => { if (!done) { done = true; resolve({ code: 1, stdout, stderr: stderr + error.message, elapsed_ms: Date.now() - start }); } });
    child.on('exit', (code) => { if (!done) { done = true; resolve({ code: code ?? 1, stdout, stderr, elapsed_ms: Date.now() - start }); } });
  });
}

function tree(root) {
  const lines = [];
  function walk(directory, prefix = '') {
    for (const entry of fs.readdirSync(directory, { withFileTypes: true }).toSorted((left, right) => left.name.localeCompare(right.name))) {
      const relative = prefix ? `${prefix}/${entry.name}` : entry.name;
      const full = path.join(directory, entry.name);
      if (entry.isDirectory()) walk(full, relative);
      else lines.push(`${relative}\0${shaFile(full)}`);
    }
  }
  walk(root);
  return sha(Buffer.from(lines.join('\n')));
}

function listed(root) {
  const output = [];
  function walk(directory, prefix = 'output') {
    for (const entry of fs.readdirSync(directory, { withFileTypes: true })) {
      const relative = `${prefix}/${entry.name}`;
      const full = path.join(directory, entry.name);
      if (entry.isDirectory()) walk(full, relative);
      else output.push(relative.replaceAll('\\', '/'));
    }
  }
  walk(root);
  return output.sort();
}

function normalized(name, bytes) {
  if (name.endsWith('.json')) return JSON.stringify(JSON.parse(bytes.toString('utf8')));
  return bytes.toString('utf8').replaceAll('\r\n', '\n').trimEnd();
}

function compare(output, standard, strict = true) {
  assert(JSON.stringify(listed(output)) === JSON.stringify(delivery), '交付成员错误');
  const digest = crypto.createHash('sha256');
  for (const name of delivery) {
    const actual = normalized(name, fs.readFileSync(path.join(output, name.slice(7))));
    const expected = normalized(name, standard.get(name));
    if (strict) assert(actual === expected, `交付内容不一致${name}`);
    digest.update(actual);
  }
  return digest.digest('hex');
}

await fsp.rm(evidence, { recursive: true, force: true });
await fsp.mkdir(evidence, { recursive: true });
assert(process.platform === 'win32' && process.env.GITHUB_ACTIONS === 'true', '需要GitHub托管Windows');
const attachmentSha = Object.fromEntries(names.map((name) => [name, shaFile(path.join(artifacts, name))]));
assert(JSON.stringify(attachmentSha) === JSON.stringify(expectedSha), '附件哈希错误');
const input = zip(path.join(artifacts, '输入数据包.zip'));
const standard = zip(path.join(artifacts, 'reference.zip'));
assert(JSON.stringify([...input.keys()].sort()) === JSON.stringify(inputMembers), '输入成员错误');
assert(JSON.stringify([...standard.keys()].sort()) === JSON.stringify(delivery), 'Reference成员错误');
const platform = [...input].filter(([name, bytes]) => (bytes[0] === 0x7f && bytes.subarray(1, 4).toString() === 'ELF') || /\.(?:sh|bash|so)$/iu.test(name));
assert(platform.length === 0, '输入含平台专用成员');
assert(JSON.stringify(sheets(path.join(artifacts, '关键标准答案.xlsx'))) === JSON.stringify(['交付物答案清单', '固定字段答案', '固定集合答案', '固定数值答案', '允许变体答案']), '标答Sheet错误');
assert(JSON.stringify(sheets(path.join(artifacts, '任务规格转化.xlsx'))) === JSON.stringify(['任务规格转化']), '规格Sheet错误');

async function prepare(label, mutate) {
  const root = path.join(os.tmpdir(), label);
  await fsp.rm(root, { recursive: true, force: true });
  await fsp.mkdir(root, { recursive: true });
  await extract(path.join(artifacts, '输入数据包.zip'), root);
  const inputRoot = path.join(root, 'input_data');
  const output = path.join(root, 'output');
  await fsp.mkdir(output, { recursive: true });
  await fsp.writeFile(path.join(output, 'rebuild_origin_index.mjs'), standard.get('output/rebuild_origin_index.mjs'));
  if (mutate) await mutate(inputRoot, root);
  return { root, inputRoot, output };
}
const execute = (inputRoot) => run('node', ['tools/run-task.mjs'], inputRoot);

const clean = [];
for (const label of ['Q10574 第一 中文 空目录', 'Q10574 第二 中文 空格目录']) {
  const prepared = await prepare(label);
  const before = tree(prepared.inputRoot);
  const result = await execute(prepared.inputRoot);
  assert(result.code === 0, `正式运行失败${result.stdout}${result.stderr}`);
  const after = tree(prepared.inputRoot);
  assert(before === after, '输入被修改');
  const digest = compare(prepared.output, standard);
  clean.push({ directory_label: label, exit_code: result.code, input_digest_before: before, input_digest_after: after, semantic_digest: digest, elapsed_ms: result.elapsed_ms });
}
assert(clean[0].semantic_digest === clean[1].semantic_digest, '双目录结果不同');

const crlf = await prepare('Q10574 CRLF 目录', async (inputRoot) => {
  const file = path.join(inputRoot, 'data', 'segment_catalog.csv');
  const text = await fsp.readFile(file, 'utf8');
  await fsp.writeFile(file, text.replace(/\r?\n/gu, '\r\n'));
});
let result = await execute(crlf.inputRoot);
assert(result.code === 0, `CRLF运行失败${result.stderr}`);
assert(compare(crlf.output, standard) === clean[0].semantic_digest, 'CRLF改变结果');

const changed = await prepare('Q10574 缺片原因变化', async (inputRoot) => {
  const file = path.join(inputRoot, 'data', 'range_policy.json');
  const policy = JSON.parse(await fsp.readFile(file, 'utf8'));
  policy.missing_reason = 'archive_gap';
  await fsp.writeFile(file, `${JSON.stringify(policy, null, 2)}\n`);
});
result = await execute(changed.inputRoot);
assert(result.code === 0, `策略变化运行失败${result.stderr}`);
compare(changed.output, standard, false);
const changedMissing = await fsp.readFile(path.join(changed.output, 'missing_segments.csv'), 'utf8');
assert(changedMissing.includes(',archive_gap'), '缺片原因变化未联动清单');

const invalid = await prepare('Q10574 重复目录键', async (inputRoot) => {
  const file = path.join(inputRoot, 'data', 'segment_catalog.csv');
  const text = await fsp.readFile(file, 'utf8');
  await fsp.writeFile(file, text.replace('lax-00-s1,lax,', 'lax-00-s0,lax,'));
});
result = await execute(invalid.inputRoot);
assert(result.code !== 0, '重复segment_id被接受');
assert(!fs.existsSync(path.join(invalid.output, 'segment_index.json')) && !fs.existsSync(path.join(invalid.output, 'reconstruction_report.json')), '无效目录仍生成业务交付');

const proof = {
  schema_version: 1,
  task_asset_id: 'node_origin_log_range_rebuild',
  result: 'PASS',
  generated_at_utc: new Date().toISOString(),
  git_commit_sha: process.env.GITHUB_SHA,
  workflow_run_id: process.env.GITHUB_RUN_ID,
  runner: { os: process.env.RUNNER_OS, arch: process.env.RUNNER_ARCH, image_os: process.env.ImageOS, image_version: process.env.ImageVersion, node: process.version, actual_windows_run: true },
  software: { main: 'Node.js', version: process.version, gzip_library: 'node:zlib', executed: true },
  attachment_sha256: attachmentSha,
  input_members: inputMembers,
  reference_members: delivery,
  workbook_checks: { answer_sheet_names: sheets(path.join(artifacts, '关键标准答案.xlsx')), specification_sheet_names: ['任务规格转化'] },
  platform_audit: { platform_specific_members: platform.map((item) => item[0]), no_wsl_required: true, no_linux_container_required: true },
  clean_runs: clean,
  crlf_input: { exit_code: 0, reference_match: true },
  positive_mutation: { changed_rule: 'missing_reason', new_value: 'archive_gap', missing_report_changed: true },
  invalid_input: { changed_rule: 'duplicate segment_id', exit_code: result.code, business_delivery_absent: true },
  network: { formal_run: 'offline' },
};
await fsp.writeFile(path.join(evidence, 'windows-verification.json'), `${JSON.stringify(proof, null, 2)}\n`);
console.log(JSON.stringify(proof, null, 2));
