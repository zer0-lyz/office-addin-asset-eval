#!/usr/bin/env bash
set -euo pipefail

ROOT_DIR="$(cd "$(dirname "$0")/.." && pwd)"
cd "$ROOT_DIR"

STAMP="$(date +%Y%m%d%H%M%S)"
MANIFESTS=("manifest.xml" "manifest.local.xml")

echo "[1/4] 刷新 manifest 资源版本戳: v=${STAMP}"
for mf in "${MANIFESTS[@]}"; do
  perl -i -pe "s/v=[0-9]{8}b[0-9]+/v=${STAMP}/g; s/v=[0-9]{12,14}/v=${STAMP}/g" "$mf"
done

echo "[2/4] 自增 manifest Version 最后一个段"
for mf in "${MANIFESTS[@]}"; do
  perl -0777 -i -pe 's{<Version>(\d+)\.(\d+)\.(\d+)\.(\d+)</Version>}{"<Version>$1.$2.$3.".($4+1)."</Version>"}e' "$mf"
done

echo "[3/4] 构建校验"
npm run build

echo "[4/4] 清单校验"
npm run validate:manifest
npx office-addin-manifest validate manifest.local.xml

echo
echo "重载包已准备完成。"
echo "下一步（手动）："
echo "  1) 彻底退出 Excel（Cmd+Q）"
echo "  2) 删除旧侧载项并重新侧载: ${ROOT_DIR}/manifest.local.xml"
echo "  3) 验证顶栏是否是 4 个独立按钮（健康检查/资料扫描/执行摘要/写入结果）"
