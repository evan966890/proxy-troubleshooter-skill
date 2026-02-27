# Proxy Troubleshooter

Diagnose and fix proxy-related connectivity issues for developer tools (CLI apps, desktop apps, AI coding assistants) on Windows. Covers v2rayN, Clash, and other common proxy tools.

Use this skill when:
- A developer tool can't connect to an API endpoint
- Requests hang or timeout through a proxy
- Internal/corporate network services are unreachable
- Need to bypass proxy for specific apps while keeping proxy for others

## Diagnostic Workflow

Follow these steps in order. Each step narrows down the root cause.

### Step 1: Identify the Symptom

Ask the user which symptom they're seeing:
- **Hanging/stuck**: Request sent but no response (likely DNS or routing issue)
- **Connection refused**: Target not listening or proxy not running
- **503 Service Unavailable**: Proxy can't reach the target
- **403 Forbidden**: Server rejecting proxied requests (Host header issue)
- **Timeout**: Network path blocked or wrong routing

### Step 2: Check Proxy Environment Variables

```bash
# Check what proxy env vars are set
echo "http_proxy=$http_proxy"
echo "https_proxy=$https_proxy"
echo "no_proxy=$no_proxy"

# On Windows, also check user-level persistent env vars
powershell.exe -NoProfile -Command "[Environment]::GetEnvironmentVariable('http_proxy', 'User')"
powershell.exe -NoProfile -Command "[Environment]::GetEnvironmentVariable('no_proxy', 'User')"
```

Common findings:
- `http_proxy` set globally → ALL HTTP traffic goes through proxy
- `no_proxy` missing or incomplete → internal domains go through proxy
- Desktop apps inherit env vars from when they launched, NOT from current shell

### Step 3: Test Direct Connectivity (Bypass Proxy)

```bash
# Test if the target is reachable WITHOUT proxy
curl -sv --noproxy "*" --connect-timeout 5 "TARGET_URL" 2>&1

# If this works but proxied requests don't → problem is the proxy, not the target
```

### Step 4: Test Through Proxy

```bash
# Test through HTTP proxy
curl -sv --proxy "http://127.0.0.1:PROXY_PORT" --connect-timeout 10 "TARGET_URL" 2>&1

# Test through SOCKS5 proxy
curl -sv --socks5-hostname "127.0.0.1:PROXY_PORT" --connect-timeout 10 "TARGET_URL" 2>&1
```

Compare results:
- Direct works, proxy returns 503 → **Proxy routing or DNS issue**
- Direct works, proxy returns 403 → **Host header being modified by proxy**
- Direct works, proxy hangs → **Proxy DNS can't resolve target domain**
- Both fail → **Network/firewall issue, not proxy-related**

### Step 5: Diagnose Proxy DNS (v2rayN/xray specific)

This is the **most common hidden issue**: xray only configures public DNS servers (Cloudflare, AliDNS) which can't resolve internal/corporate domains.

```bash
# Check xray's generated config for DNS settings
python -c "
import json
with open('PATH_TO_V2RAYN/binConfigs/config.json') as f:
    d = json.load(f)
dns = d.get('dns', {})
print('Hosts:', list(dns.get('hosts', {}).keys()))
print('DNS Servers:')
for s in dns.get('servers', []):
    if isinstance(s, dict):
        print(f'  {s.get(\"address\")} -> {s.get(\"domains\", \"all\")}')
    else:
        print(f'  {s} (fallback)')
"
```

If the target domain is internal and NOT in the DNS hosts → xray can't resolve it → requests hang.

### Step 6: Check Proxy Routing Rules

```bash
# Check if routing rule exists for the target domain
python -c "
import json
with open('PATH_TO_V2RAYN/binConfigs/config.json') as f:
    d = json.load(f)
for r in d.get('routing', {}).get('rules', []):
    print(f'{r.get(\"outboundTag\"):8s} domain={r.get(\"domain\", \"-\"):50s} ip={r.get(\"ip\", \"-\")}')
"
```

Check if the target domain matches any `direct` rule. Note: with `domainStrategy: "AsIs"`, IP-based rules (like `geoip:private`) won't match domain names even if they resolve to private IPs.

## Solutions

### Solution A: App-Level Proxy Bypass (Recommended for Desktop Apps)

Create a VBS wrapper that clears proxy env vars before launching the app:

```vbs
' Save as AppName-NoProxy.vbs next to the app executable
Set shell = CreateObject("WScript.Shell")
Set env = shell.Environment("Process")
env.Remove "http_proxy"
env.Remove "https_proxy"
env.Remove "HTTP_PROXY"
env.Remove "HTTPS_PROXY"
shell.Run """C:\Path\To\App.exe""", 1, False
```

Then update the app's shortcut to point to this VBS file:

```powershell
$shell = New-Object -ComObject WScript.Shell
$lnk = $shell.CreateShortcut("$env:USERPROFILE\Desktop\AppName.lnk")
$lnk.TargetPath = "wscript.exe"
$lnk.Arguments = """C:\Path\To\AppName-NoProxy.vbs"""
$lnk.WorkingDirectory = "C:\Path\To"
$lnk.IconLocation = "C:\Path\To\App.exe,0"
$lnk.Save()
```

**Pros**: Clean, transparent, doesn't affect other apps or CLI proxy.
**Cons**: Need to redo if app updates overwrite the shortcut.

### Solution B: Add Proxy Routing Rule + DNS Host

For v2rayN, add both a routing rule AND DNS host entry:

```python
import sqlite3, json, random

db_path = 'PATH_TO_V2RAYN/guiConfigs/guiNDB.db'
db = sqlite3.connect(db_path)
cursor = db.cursor()

# 1. Add routing rule to active routing profile
cursor.execute('SELECT Id, RuleSet, RuleNum FROM RoutingItem WHERE IsActive = 1')
row = cursor.fetchone()
rules = json.loads(row[1])

new_rule = {
    'Id': str(random.randint(4000000000000000000, 5999999999999999999)),
    'OutboundTag': 'direct',
    'Domain': ['domain:YOUR_INTERNAL_DOMAIN'],
    'Enabled': True,
    'Remarks': 'Internal service direct'
}
rules.insert(0, new_rule)
cursor.execute('UPDATE RoutingItem SET RuleSet = ?, RuleNum = ? WHERE Id = ?',
               (json.dumps(rules), len(rules), row[0]))

db.commit()
db.close()
```

Then add DNS host entry to Windows hosts file:

```
# In C:\Windows\System32\drivers\etc\hosts
10.x.x.x    your.internal.domain
```

**Note**: v2rayN's `SimpleDNSItem.Hosts` field and `DNSItem.NormalDNS` in the database may NOT work reliably across versions. The Windows hosts file + routing rule combination is more dependable, but requires xray's freedom outbound to use system DNS (which doesn't always happen).

### Solution C: Remove Global http_proxy

Remove `http_proxy` from user environment variables entirely. Use v2rayN's system proxy mode for browser traffic. Set proxy manually in terminals when needed.

```powershell
# Remove
[Environment]::SetEnvironmentVariable('http_proxy', '', 'User')
[Environment]::SetEnvironmentVariable('https_proxy', '', 'User')

# When you need proxy in terminal, set temporarily:
# bash: export http_proxy=http://127.0.0.1:10809
# powershell: $env:http_proxy="http://127.0.0.1:10809"
```

**Pros**: Simple, no wrappers needed.
**Cons**: CLI tools lose automatic proxy; need manual `export` each time.

## Key Gotchas

1. **`no_proxy` is unreliable in Node.js**: Many Node.js HTTP libraries (used by Electron/desktop apps) don't respect `no_proxy` wildcards. Don't rely on it.

2. **v2rayN regenerates `binConfigs/config.json`** on every restart. Never edit it directly — changes get overwritten. Modify `guiNConfig.json` or the SQLite database instead.

3. **`domainStrategy: "AsIs"`** means xray doesn't resolve domains to IPs for routing. So `geoip:private` won't match internal domains even if they resolve to `10.x.x.x`.

4. **xray DNS ≠ system DNS**: When xray has a `dns` config section, it uses its own DNS resolver (public DNS by default). Internal/corporate domains fail silently.

5. **Desktop apps inherit env vars at launch time**: Changing `http_proxy` after an app starts has no effect. Must restart the app (and on Windows, may need to broadcast `WM_SETTINGCHANGE`).

6. **IP-based bypass gets 403**: Some servers check the `Host` header. Using IP directly instead of domain may cause `403 Forbidden` from nginx/openresty.

7. **Windows env var precedence**: Windows `curl.exe` may read registry env vars directly, ignoring shell `export`. Test with `powershell.exe` spawning a fresh process to verify env var changes took effect.
