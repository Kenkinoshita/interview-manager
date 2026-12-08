import {spawnSync} from 'node:child_process';
import {readFileSync, mkdirSync, writeFileSync} from 'node:fs';
import {fileURLToPath} from 'node:url';
import path from 'node:path';

const root = fileURLToPath(new URL('../', import.meta.url));
process.chdir(root);
const clasp = path.join(root, 'node_modules/@google/clasp/build/src/index.js');
const auth = path.join(root, '.clasprc.json');
const scriptId = '1Zt1Atm-qy3rn9LLB-o3_5n-sjCRSBDZk9uKtTiZfU1sq6DTaU0CJyszr';
const deploymentId = 'AKfycbzgMFGperHC8DkTDXMgREGQuhx1DEeqGdEgkkTuWci2GeCJiYrI_0y5HF87cuvH7aIg';
function execute(command, args, {capture = false, cwd = root} = {}) {
  const result = spawnSync(command, args, {cwd, encoding: 'utf8', stdio: capture ? 'pipe' : 'inherit'});
  if (result.error) throw result.error;
  if (result.status !== 0) throw new Error(capture ? result.stderr || result.stdout : '処理に失敗しました。公開更新は中断しました。');
  return result.stdout;
}
function run(args, options) { return execute(process.execPath, args, options); }
function git(args, options = {}) { return (execute('git', args, {capture: true, ...options}) || '').trim(); }
function gas(args, options) { return run([clasp, '--auth', auth, ...args], options); }
function requireCleanMain() {
  if (git(['branch', '--show-current']) !== 'main') throw new Error('mainブランチからデプロイしてください。');
  if (git(['status', '--porcelain', '--untracked-files=all'])) throw new Error('未コミットの変更があります。すべての変更をコミットしてからデプロイしてください。');
}
try {
  const checkOnly = process.argv[2] === '--check';
  if (!checkOnly) requireCleanMain();
  if (JSON.parse(readFileSync('.clasp.json', 'utf8')).scriptId !== scriptId) throw new Error('GASプロジェクトIDが想定と異なります。');
  const manifest = JSON.parse(readFileSync('appsscript.json', 'utf8'));
  if (manifest.webapp.executeAs !== 'USER_DEPLOYING' || manifest.webapp.access !== 'DOMAIN') throw new Error('組織内限定の公開設定を確認してください。');
  run(['--test', 'test.mjs']);
  const user = JSON.parse(gas(['--json', 'show-authorized-user'], {capture: true}));
  if (user.email !== 'ken.kinoshita@is-tech.co.jp') throw new Error('npm run gas:login で所有者アカウントにログインしてください。');
  const deployments = gas(['list-deployments'], {capture: true});
  console.log(deployments);
  if (!deployments.includes(deploymentId)) throw new Error('対象の既存デプロイが見つかりません。');
  const backup = path.join(root, '.gas-backups', new Date().toISOString().replace(/[:.]/g, '-'));
  mkdirSync(backup, {recursive: true});
  writeFileSync(path.join(backup, '.clasp.json'), JSON.stringify({scriptId, rootDir: '.'}));
  gas(['--project', path.join(backup, '.clasp.json'), 'pull'], {cwd: backup});
  console.log('更新前のGASコードを保存しました:', backup);
  if (checkOnly) {
    console.log('接続・バックアップ確認が完了しました。コード転送・公開更新は行っていません。');
    process.exit(0);
  }
  requireCleanMain();
  const commit = git(['rev-parse', 'HEAD']);
  git(['push', 'origin', 'main'], {capture: false});
  const remoteCommit = git(['ls-remote', '--exit-code', 'origin', 'refs/heads/main']).split(/\s+/)[0];
  if (remoteCommit !== commit) throw new Error('GitHubのmainが公開対象のコミットと一致しません。');
  requireCleanMain();
  if (git(['rev-parse', 'HEAD']) !== commit) throw new Error('処理中にコミットが変わりました。再実行してください。');
  console.log('GitHubへの反映を確認しました:', commit);
  gas(['push', '--force']);
  const description = `${commit.slice(0, 12)} ${process.argv[2] || 'interview-manager'}`;
  gas(['create-deployment', '--deploymentId', deploymentId, '--description', description]);
  gas(['list-deployments']);
} catch (error) {
  console.error(error.message);
  process.exitCode = 1;
}
