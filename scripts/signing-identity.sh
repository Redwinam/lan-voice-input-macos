#!/bin/bash
# 只选择已有且有效的身份；证书或私钥不可用时停止，不回退到 ad-hoc。
set -euo pipefail
REQUESTED_IDENTITY="${CODE_SIGN_IDENTITY:-Apple Development: redwinam@icloud.com (ACBABC9P4Q)}"
if ! IDENTITY="$(security find-identity -v -p codesigning | awk -v requested="$REQUESTED_IDENTITY" '
    index($0, "\"" requested "\"") || $2 == requested { identity = $2; count++ }
    END { if (count != 1) exit 1; print identity }
')"; then
    echo "找不到唯一有效的签名身份：$REQUESTED_IDENTITY。请检查钥匙串中的证书与私钥，或设置 CODE_SIGN_IDENTITY；不会使用临时签名。" >&2
    exit 1
fi
printf '%s\n' "$IDENTITY"
