#!/bin/bash
set -euo pipefail
identity='ReportToWeChat Local Signing'
keychain="$HOME/Library/Keychains/login.keychain-db"

identity_ready() {
    while IFS= read -r entry; do
        if [[ "$entry" =~ ^[[:space:]]*[0-9]+\)[[:space:]]+([[:xdigit:]]{40})[[:space:]]+\"ReportToWeChat\ Local\ Signing\"[[:space:]]*$ ]]; then
            return 0
        fi
    done < <(security find-identity -v -p codesigning "$keychain" 2>/dev/null || true)
    return 1
}

create_identity() {
    echo "将生成自签代码签名证书：$identity"
    echo "将把证书及私钥导入登录钥匙串：$keychain"
    echo '将为此证书添加当前用户的代码签名信任，以便 PowerPoint 自动化授权在更新后继续保留。不会修改系统钥匙串。'
    read -r -p '输入 YES 确认，其他输入取消：' reply
    [[ "$reply" == YES ]] || exit 1
    umask 077
    temporary="$(mktemp -d "${TMPDIR:-/tmp}/r2wx-signing.XXXXXX")"
    trap 'rm -rf "$temporary"' EXIT
    cat > "$temporary/extensions.cnf" <<'CONFIG'
[req]
distinguished_name=dn
x509_extensions=extensions
prompt=no
[dn]
CN=ReportToWeChat Local Signing
[extensions]
basicConstraints=critical,CA:false
keyUsage=critical,digitalSignature
extendedKeyUsage=critical,codeSigning
CONFIG
    /usr/bin/openssl req -new -newkey rsa:3072 -nodes -x509 -sha256 -days 3650 \
        -config "$temporary/extensions.cnf" \
        -keyout "$temporary/key.pem" -out "$temporary/certificate.pem"
    /usr/bin/openssl rand -hex 24 > "$temporary/password"
    /usr/bin/openssl pkcs12 -export -name "$identity" \
        -inkey "$temporary/key.pem" -in "$temporary/certificate.pem" \
        -out "$temporary/identity.p12" -passout "file:$temporary/password"
    security import "$temporary/identity.p12" -k "$keychain" \
        -P "$(cat "$temporary/password")" -T /usr/bin/codesign
    security add-trusted-cert -r trustRoot -p codeSign -k "$keychain" "$temporary/certificate.pem"
}

if ! identity_ready; then
    if security find-certificate -c "$identity" "$keychain" >/dev/null 2>&1; then
        echo '登录钥匙串中已有同名证书，但没有可用的代码签名身份。请检查证书有效期、私钥和信任设置；未删除、创建或导入证书。' >&2
        exit 1
    fi
    create_identity
fi
echo '输入一次 Mac 登录密码，之后 codesign 使用此私钥不再弹窗；其他程序仍不能使用它。'
security set-key-partition-list -S apple-tool:,apple:,codesign: -s -t private -l "$identity" "$keychain" >/dev/null
echo '证书已就绪。运行 bash packaging/macos/build_mac.sh 即可使用此证书签名打包。'
