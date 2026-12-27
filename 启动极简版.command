#!/bin/zsh
cd "${0:A:h}" || exit 1
export PATH="$HOME/.local/bin:/opt/homebrew/bin:/usr/local/bin:$PATH"
if ! command -v node >/dev/null; then
  echo '请先安装 Node.js 22.18 或更高版本。'
  read -k 1 '?按任意键退出。'
  exit 1
fi
port="$(node -e "if(require('node:fs').existsSync('.env'))process.loadEnvFile('.env');console.log(Number(process.env.PORT||4320))")"
url="http://127.0.0.1:$port/"
if [[ "$(/usr/bin/curl --max-time 1 --silent --fail "$url")" == *"共研 AI · 主记录员工作台"* ]]; then
  /usr/bin/open "$url"
  exit 0
fi
if [[ ! -d node_modules ]]; then
  npm ci --no-audit --no-fund || exit 1
fi
npm run build || exit 1
echo '请在使用期间保留本窗口。按 Control + C 可停止极简版服务。'
node server.mjs --open
