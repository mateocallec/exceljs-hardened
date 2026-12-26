'use strict';

// Refuses to publish unless what goes to npm can be rebuilt from the public repository (issue #8):
// the working tree is clean, HEAD is tagged v<package.json version>, that tag and HEAD are on
// the repository's master branch, and no file git ignores would be packed from lib/.
const {execFileSync} = require('child_process');
const {version, repository} = require('../package.json');

const git = (...args) =>
  execFileSync('git', args, {encoding: 'utf8', stdio: ['ignore', 'pipe', 'pipe']}).trim();
const errors = [];
const head = git('rev-parse', 'HEAD');
const tag = `v${version}`;

if (git('status', '--porcelain')) {
  errors.push('working tree is not clean (commit or stash your changes)');
}
if (/^!!/m.test(git('status', '--porcelain', '--ignored', '--', 'lib'))) {
  errors.push('lib/ holds files that git ignores, and npm would publish them');
}

let tagged = '';
try {
  tagged = git('rev-list', '-n', '1', tag);
} catch (e) {
  errors.push(`tag ${tag} does not exist`);
}
if (tagged && tagged !== head) {
  errors.push(`tag ${tag} does not point at HEAD`);
}

try {
  const url = repository.url.replace(/^git\+/, '');
  // "<sha>\t<ref>" lines; an annotated tag also has a "^{}" line with the commit it points at
  const remote = new Map(
    git('ls-remote', url, 'refs/heads/master', `refs/tags/${tag}`, `refs/tags/${tag}^{}`)
      .split('\n')
      .map(line => line.split('\t').reverse())
  );
  if (remote.get('refs/heads/master') !== head) {
    errors.push(`HEAD is not the tip of master on ${url} (push or pull first)`);
  }
  if ((remote.get(`refs/tags/${tag}^{}`) || remote.get(`refs/tags/${tag}`)) !== head) {
    errors.push(`tag ${tag} on ${url} is missing or does not point at HEAD (push it)`);
  }
} catch (e) {
  errors.push(`cannot read the remote repository: ${e.message}`);
}

if (errors.length) {
  process.stderr.write(`Release check failed:\n - ${errors.join('\n - ')}\n`);
  process.exitCode = 1;
} else {
  process.stdout.write(`Release check OK: ${tag} @ ${head.slice(0, 7)}\n`);
}
