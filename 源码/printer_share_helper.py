# -*- coding: utf-8 -*-
"""打印机共享助手 v1.5
一台电脑一键开启共享；另一台电脑扫描到共享打印机后选中连接。
v1.5：客户端报错详情不再显示 PowerShell 原始 CLIXML（改为可读原因 + HRESULT 错误码），
      错误码匹配兼容 0x8007xxxx；识别「本机共享的打印机」并提示无需连接；
      业务逻辑沿用 v1.2，继续兼容 Windows 7（32/64 位）。
"""
import os
import re
import sys
import json
import time
import math
import html
import queue
import zlib
import base64
import socket
import struct
import ctypes
import subprocess
import threading
import ipaddress
from concurrent.futures import ThreadPoolExecutor, as_completed

import tkinter as tk
from tkinter import ttk, messagebox

try:
    import winreg
except Exception:
    winreg = None

APP_NAME = "打印机共享助手"
APP_VER = "v1.5"
CREATE_NO_WINDOW = 0x08000000


def _cfg_path():
    base = os.environ.get("APPDATA") or os.path.expanduser("~")
    d = os.path.join(base, "PrinterShareHelper")
    try:
        os.makedirs(d, exist_ok=True)
    except Exception:
        pass
    return os.path.join(d, "config.json")


def load_cfg():
    try:
        with open(_cfg_path(), "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


def save_cfg(cfg):
    try:
        with open(_cfg_path(), "w", encoding="utf-8") as f:
            json.dump(cfg, f, ensure_ascii=False)
    except Exception:
        pass


# ---------------------------------------------------------------- 通用工具

def _win_pair():
    try:
        v = sys.getwindowsversion()
        return (int(v.major), int(v.minor))
    except Exception:
        return (10, 0)


def legacy_mode():
    """Win7 / Server 2008 R2 及更早系统；另有调试参数 --legacy。"""
    if "--legacy" in sys.argv or os.environ.get("PSH_FORCE_LEGACY") == "1":
        return True
    return _win_pair() < (6, 2)


def _sys32(name):
    root = os.environ.get("SystemRoot", r"C:\Windows")
    p = os.path.join(root, "System32", name)
    return p if os.path.exists(p) else name


def is_admin():
    try:
        return bool(ctypes.windll.shell32.IsUserAnAdmin())
    except Exception:
        return False


def elevate():
    try:
        params = subprocess.list2cmdline(sys.argv[1:])
        rc = ctypes.windll.shell32.ShellExecuteW(None, "runas", sys.executable, params, None, 1)
        return rc > 32
    except Exception:
        return False


def psq(s):
    return "'" + str(s).replace("'", "''") + "'"


def _decode(b):
    """兼容 UTF-8 / 中文 GBK（Win7 的 PowerShell 与 net 命令输出编码不同）。"""
    if not b:
        return ""
    if isinstance(b, str):
        return b
    for enc in ("utf-8", "gbk", "mbcs"):
        try:
            return b.decode(enc)
        except Exception:
            continue
    return b.decode("utf-8", "ignore")


def _clean_stderr(err):
    """把 PowerShell 的错误输出转成一行可读文字。

    PowerShell 在重定向 stderr 时会写成 CLIXML（<# CLIXML <Objs>…<S S="Error">…</S>…），
    里面换行是 _x000D__x000A_ 转义、尖括号是 XML 实体；这里解开后只留错误正文，
    并把 FullyQualifiedErrorId 里的 HRESULT 错误码附在末尾（用于匹配 HINTS）。
    """
    if not err:
        return ""
    raw = err
    if "CLIXML" in raw or "<Objs" in raw:
        try:
            src = re.sub(r"_x([0-9A-Fa-f]{4})_",
                         lambda m: chr(int(m.group(1), 16)), raw)
            blocks = re.findall(r'<S\s+S="Error">(.*?)</S>', src, flags=re.S)
            if blocks:
                src = "\n".join(html.unescape(b) for b in blocks)
            else:
                src = html.unescape(re.sub(r"<[^>]+>", " ", src))
            raw = src
        except Exception:
            pass
    fqid = ""
    m = re.search(r"FullyQualifiedErrorId\s*:\s*([^\r\n]+)", raw)
    if m:
        fqid = m.group(1).strip()
        raw = raw.replace(m.group(0), "")
    keep = []
    for line in raw.replace("\r", "\n").splitlines():
        s = line.strip()
        if not s:
            continue
        if s.startswith(("+", "~", "At line:", "CategoryInfo", "FullyQualifiedErrorId",
                         "所在位置", "在位置", "#<", "<#", "CLIXML")):
            continue
        if set(s) <= set("~+- "):
            continue
        keep.append(s)
    text = " ".join(keep).strip()
    if fqid and fqid not in text:
        text = (text + " (" + fqid + ")").strip()
    if not text:
        text = err.strip()
    return text[:500]


def run_ps(script, timeout=90):
    ps = os.path.join(os.environ.get("SystemRoot", r"C:\Windows"),
                      r"System32\WindowsPowerShell\v1.0\powershell.exe")
    if not os.path.exists(ps):
        ps = "powershell"
    prefix = ("$ErrorActionPreference='Stop';$ProgressPreference='SilentlyContinue';"
              "try{[Console]::OutputEncoding=[Text.Encoding]::UTF8}catch{};")
    # 脚本包一层 try/catch：失败时把错误写成明文标记行，避免 PowerShell 在 stderr 里
    # 输出 CLIXML 序列化格式（原始 XML 既看不懂，还会把 HRESULT 截断）。
    wrap = ("\ntry {\n" + script + "\n} catch {\n"
            "$m=[string]$_.Exception.Message;"
            "$id=[string]$_.FullyQualifiedErrorId;"
            "$h='';try{$h=('0x{0:x8}' -f $_.Exception.HResult)}catch{};"
            "Write-Output ('__PSERR__' + ($m -replace '[\\r\\n]+', ' '));"
            "if($id){Write-Output ('__PSID__' + $id)};"
            "if($h){Write-Output ('__PSHR__' + $h)};"
            "exit 1\n}\n")
    enc = base64.b64encode((prefix + wrap).encode("utf-16-le")).decode("ascii")
    # -EncodedCommand：PowerShell 2.0 也支持，不受引号/中文编码影响
    cmd = [ps, "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-EncodedCommand", enc]
    try:
        p = subprocess.run(cmd, capture_output=True, timeout=timeout, creationflags=CREATE_NO_WINDOW)
    except Exception as e:
        return 1, "", str(e)
    out = _decode(p.stdout).strip()
    err = _clean_stderr(_decode(p.stderr))
    if "__PSERR__" in out or "__PSID__" in out:
        keep, msg, pid, hr = [], "", "", ""
        for line in out.splitlines():
            if line.startswith("__PSERR__"):
                msg = line[len("__PSERR__"):].strip()
            elif line.startswith("__PSID__"):
                pid = line[len("__PSID__"):].strip()
            elif line.startswith("__PSHR__"):
                hr = line[len("__PSHR__"):].strip()
            else:
                keep.append(line)
        out = "\n".join(keep).strip()
        code = ""
        m = re.search(r"0x[0-9A-Fa-f]{8}", pid or "")
        if m:
            code = m.group(0)
        elif hr and hr.lower() not in ("0x00000000", "0x80131501"):
            code = hr
        clean = msg
        if code:
            clean = (clean + " (HRESULT " + code + ")").strip()
        err = clean or err or (pid or hr)
    return p.returncode, out, err


def _run_quiet(args, timeout=30):
    try:
        return subprocess.run(args, capture_output=True, timeout=timeout, creationflags=CREATE_NO_WINDOW)
    except Exception:
        return None


def _b64_line(line):
    try:
        return base64.b64decode(line.strip()).decode("utf-8")
    except Exception:
        return None


def _set_dword(path, name, value):
    flags = winreg.KEY_SET_VALUE
    arch = os.environ.get("PROCESSOR_ARCHITEW6432") or os.environ.get("PROCESSOR_ARCHITECTURE", "")
    if arch.upper() in ("AMD64", "ARM64"):
        flags |= winreg.KEY_WOW64_64KEY
    k = winreg.CreateKeyEx(winreg.HKEY_LOCAL_MACHINE, path, 0, flags)
    try:
        winreg.SetValueEx(k, name, 0, winreg.REG_DWORD, int(value))
    finally:
        winreg.CloseKey(k)


# ---------------------------------------------------------------- 读取本机信息

VIRTUAL_HINTS = ("onenote", "pdf", "xps", "fax", "wps", "发送到", "导出为")

# 输出每台打印机一行 base64(名称 \t 是否共享 \t 共享名 \t 端口 \t 驱动)
# Win8+ 用 Get-Printer；Win7（PowerShell 2.0 没有 PrintManagement 模块）自动退回 WMI。
PRINTERS_PS = r"""
function B([string]$s){ [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($s)) }
if (Get-Command Get-Printer -ErrorAction SilentlyContinue) {
  Get-Printer | ForEach-Object {
    B (([string]$_.Name) + "`t" + [int][bool]$_.Shared + "`t" + [string]$_.ShareName + "`t" + [string]$_.PortName + "`t" + [string]$_.DriverName)
  }
} else {
  Get-WmiObject -Class Win32_Printer | ForEach-Object {
    B (([string]$_.Name) + "`t" + [int][bool]$_.Shared + "`t" + [string]$_.ShareName + "`t" + [string]$_.PortName + "`t" + [string]$_.DriverName)
  }
}
"""


def get_printers():
    rc, out, _ = run_ps(PRINTERS_PS)
    if rc != 0 or not out:
        return []
    res = []
    for line in out.splitlines():
        s = _b64_line(line)
        if not s:
            continue
        parts = s.split("\t")
        if len(parts) < 5:
            continue
        res.append({
            "Name": parts[0].strip(),
            "Shared": parts[1].strip() == "1",
            "ShareName": parts[2].strip(),
            "PortName": parts[3].strip(),
            "DriverName": parts[4].strip(),
        })
    return res


def physical_printers(items):
    res = []
    for it in items:
        name = (it.get("Name") or "").strip()
        port = it.get("PortName") or ""
        if not name:
            continue
        if any(h in name.lower() for h in VIRTUAL_HINTS):
            continue
        if re.match(r"^(nul:|portprompt|wpsprinter)", port, re.I):
            continue
        res.append(it)
    res.sort(key=lambda it: (0 if (it.get("PortName") or "").upper().startswith("USB") else 1,
                             it.get("Name", "")))
    return res


def make_share_name(name):
    s = re.sub(r'[\\/\[\]:;|=,+\*\?"<>]', "", name)
    s = re.sub(r"\s+", "_", s.strip())
    s = re.sub(r"_?(Series|Printer)$", "", s, flags=re.I)
    s = re.sub(r"_{2,}", "_", s).strip("._")[:30]
    return s or "Printer"


def _primary_ip():
    """取默认路由对应网卡的本机 IP（UDP connect 不发包）。"""
    s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
    try:
        s.settimeout(0.5)
        s.connect(("8.8.8.8", 80))
        return s.getsockname()[0]
    except Exception:
        return ""
    finally:
        s.close()


# Win7 没有 Get-NetIPAddress：统一用 WMI 读网卡 IP 和子网掩码（Vista 起都有）
LOCAL_ADDR_PS = r"""
function B([string]$s){ [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($s)) }
Get-WmiObject -Class Win32_NetworkAdapterConfiguration | Where-Object { $_.IPEnabled -eq $true } | ForEach-Object {
  $ips = @($_.IPAddress)
  $masks = @($_.IPSubnet)
  $gws = @($_.DefaultIPGateway)
  $hasgw = 0
  if ($gws.Count -gt 0 -and [string]$gws[0] -ne '') { $hasgw = 1 }
  for ($i = 0; $i -lt $ips.Count; $i++) {
    $ip = [string]$ips[$i]
    if ($ip -notmatch '^\d+\.\d+\.\d+\.\d+$') { continue }
    $mask = ''
    if ($i -lt $masks.Count) { $mask = [string]$masks[$i] }
    B ($ip + "`t" + $mask + "`t" + $hasgw)
  }
}
"""


def get_local_addresses():
    res = []
    rc, out, _ = run_ps(LOCAL_ADDR_PS, timeout=45)
    if rc == 0 and out:
        for line in out.splitlines():
            s = _b64_line(line)
            if not s:
                continue
            p = s.split("\t")
            if len(p) < 3:
                continue
            ip = p[0].strip()
            try:
                prefix = ipaddress.IPv4Network("%s/%s" % (ip, p[1].strip()), strict=False).prefixlen
            except Exception:
                prefix = 24
            res.append({"IP": ip, "Prefix": prefix, "Primary": p[2].strip() == "1"})
    pri = _primary_ip()
    seen = set()
    fin = []
    for a in res:
        if a["IP"] in seen:
            continue
        seen.add(a["IP"])
        a["Primary"] = bool(pri and a["IP"] == pri)
        fin.append(a)
    if pri and pri not in seen:
        fin.insert(0, {"IP": pri, "Prefix": 24, "Primary": True})
    fin.sort(key=lambda a: (0 if a.get("Primary") else 1, a.get("IP", "")))
    return fin


def get_local_networks():
    nets = []
    for a in get_local_addresses():
        try:
            net = ipaddress.ip_interface("%s/%s" % (a["IP"], a["Prefix"])).network
        except Exception:
            continue
        if net.version == 4 and net not in nets:
            nets.append(net)
    return nets


# ---------------------------------------------------------------- 主机端各步骤

def step_share(name, share):
    """共享打印机：Win8+ 用 Set-Printer；Win7 用 WMI Win32_Printer.Put()。"""
    script = r"""
$name = %s
$share = %s
if (Get-Command Set-Printer -ErrorAction SilentlyContinue) {
  try {
    Set-Printer -Name $name -Shared $true -ShareName $share -Published $false -ErrorAction Stop
    Write-Output 'OK'
  } catch {
    Write-Output ('ERR|' + $_.Exception.Message)
  }
} else {
  try {
    $p = @(Get-WmiObject -Class Win32_Printer) | Where-Object { $_.Name -eq $name } | Select-Object -First 1
    if ($null -eq $p) {
      Write-Output 'ERR|printer not found'
    } else {
      $p.Shared = $true
      $p.ShareName = $share
      [void]$p.Put()
      $v = @(Get-WmiObject -Class Win32_Printer) | Where-Object { $_.Name -eq $name } | Select-Object -First 1
      if ($null -ne $v -and $v.Shared) { Write-Output 'OK' } else { Write-Output 'ERR|share not applied' }
    }
  } catch {
    Write-Output ('ERR|' + $_.Exception.Message)
  }
}
""" % (psq(name), psq(share))
    rc, out, err = run_ps(script, timeout=45)
    lines = [l.strip() for l in out.splitlines() if l.strip()]
    if rc == 0 and "OK" in lines:
        return True, "已共享，共享名 " + share
    msg = ""
    for l in lines:
        if l.startswith("ERR|"):
            msg = l.split("|", 1)[1]
    if not msg:
        msg = err or out or "失败"
    if "not found" in msg:
        msg = "没找到这台打印机，请点「刷新」后重新选择"
    elif "share not applied" in msg:
        msg = "共享设置没生效：请确认以管理员身份运行、打印服务已启动后再试"
    return False, msg


def step_firewall():
    """netsh 放行端口（Win7/Win10/Win11 通用，不依赖系统语言）。"""
    rules = [("PrinterShareHelper-TCP445", "TCP", "445"),
             ("PrinterShareHelper-TCP139", "TCP", "139"),
             ("PrinterShareHelper-TCP135", "TCP", "135"),
             ("PrinterShareHelper-UDP137", "UDP", "137"),
             ("PrinterShareHelper-UDP138", "UDP", "138")]
    netsh = _sys32("netsh.exe")
    added = 0
    for name, proto, port in rules:
        _run_quiet([netsh, "advfirewall", "firewall", "delete", "rule", "name=" + name], timeout=25)
        p = _run_quiet([netsh, "advfirewall", "firewall", "add", "rule",
                        "name=" + name, "dir=in", "action=allow",
                        "protocol=" + proto, "localport=" + port,
                        "profile=any", "enable=yes"], timeout=25)
        if p is not None and p.returncode == 0:
            added += 1
    # 启用系统自带的「文件和打印机共享」「网络发现」分组规则（资源 ID 与系统语言无关，失败不影响）
    for gid in ("@FirewallAPI.dll,-28502", "@FirewallAPI.dll,-32752"):
        _run_quiet([netsh, "advfirewall", "firewall", "set", "rule",
                    "group=" + gid, "new", "enable=yes"], timeout=25)
    if added == len(rules):
        return True, "已放行共享端口（445/139/135/137/138），并启用系统自带共享规则"
    if added > 0:
        return True, "已放行 %d/%d 条共享端口规则（其余失败可忽略）" % (added, len(rules))
    return False, "放行端口失败：系统防火墙服务可能未开启，或被第三方安全软件拦截（需放行 445 端口）"


PROFILE_PS = r"""
if (Get-Command Get-NetConnectionProfile -ErrorAction SilentlyContinue) {
  $ps = @(Get-NetConnectionProfile | Where-Object { $_.NetworkCategory -eq 'Public' })
  if ($ps.Count -gt 0) {
    $ps | ForEach-Object { Set-NetConnectionProfile -InterfaceIndex $_.InterfaceIndex -NetworkCategory Private -ErrorAction Stop }
    Write-Output ("OK|" + $ps.Count)
  } else { Write-Output "OK|0" }
} else {
  Write-Output "LEGACY"
}
"""


def step_profile():
    rc, out, err = run_ps(PROFILE_PS, timeout=45)
    out = out.strip()
    if rc == 0 and out == "LEGACY":
        return True, "Win7 不需要改网络位置（放行规则已对所有网络生效）"
    if rc == 0 and out.startswith("OK|"):
        n = out.split("|", 1)[1].strip()
        if n == "0":
            return True, "网络位置已是专用/域，无需修改"
        return True, "已将 %s 个网络位置改为专用" % n
    return False, err or out or "执行失败"


# 用 PowerShell 2.0 就有的 Get-Service / Set-Service / Start-Service（不依赖 sc.exe、也不依赖新版 cmdlet）
SERVICES_PS = r"""
$svcs = @('Spooler','LanmanServer','LanmanWorkstation','fdPHost','FDResPub','SSDPSRV','upnphost')
$bad = @()
foreach ($s in $svcs) {
  try { Set-Service -Name $s -StartupType Automatic -ErrorAction Stop } catch {}
  try {
    if ((Get-Service -Name $s -ErrorAction Stop).Status -ne 'Running') {
      Start-Service -Name $s -ErrorAction Stop
    }
  } catch { $bad += $s }
}
if ($bad.Count -gt 0) { Write-Output ('BAD|' + ($bad -join ',')) } else { Write-Output 'OK' }
"""


def step_services():
    rc, out, err = run_ps(SERVICES_PS, timeout=60)
    out = out.strip()
    if rc == 0 and out == "OK":
        return True, "打印、共享相关服务均在运行"
    bad = []
    if out.startswith("BAD|"):
        bad = [x for x in out.split("|", 1)[1].split(",") if x]
    elif rc != 0 or not out:
        return False, err or out or "查询服务失败"
    if "Spooler" in bad:
        return False, "打印服务（Spooler）未能启动：请打开 services.msc 手动启动后再试"
    if bad:
        return True, "共享服务已启用（%s 启动失败，不影响使用）" % "、".join(bad)
    return False, err or out or "执行失败"


def step_compat():
    """Win8+ 才需要的兼容修复：0x0000011b、Win11 命名管道连接、来宾共享。"""
    items = [
        (r"SYSTEM\CurrentControlSet\Control\Print", "RpcAuthnLevelPrivacyEnabled", 0),
        (r"SOFTWARE\Policies\Microsoft\Windows NT\Printers\PointAndPrint", "RestrictDriverInstallationToAdministrators", 0),
        (r"SOFTWARE\Policies\Microsoft\Windows NT\Printers\RPC", "RpcUseNamedPipeProtocol", 1),
        (r"SYSTEM\CurrentControlSet\Services\LanmanWorkstation\Parameters", "AllowInsecureGuestAuth", 1),
    ]
    for path, name, val in items:
        try:
            _set_dword(path, name, val)
        except Exception:
            pass
    rc, out, err = run_ps("Restart-Service Spooler -Force; Start-Sleep -Milliseconds 900; 'OK'", timeout=60)
    if rc != 0 or "OK" not in out:
        return False, "兼容设置已写入，但重启打印服务失败：%s" % (err or out or "请手动重启电脑后再试")
    return True, "已应用兼容设置（0x0000011b / Win11 命名管道连接 / 来宾共享）并重启打印服务"


# ---------------------------------------------------------------- 扫描 / 连接

HINTS = {
    # 文字规则（更准确）优先，其次按错误码匹配
    "server does not exist": "Win11 新版连共享打印机默认走 TCP 方式，对方电脑不认。软件已自动改成命名管道方式，再点一次连接即可。",
    "服务器不存在": "Win11 新版连共享打印机默认走 TCP 方式，对方电脑不认。软件已自动改成命名管道方式，再点一次连接即可。",
    "找不到驱动程序": "本机缺这台打印机的驱动：先在本机安装同型号驱动，再重新连接。",
    "找不到网络路径": "确认对方电脑开着机、没休眠，两台电脑在同一网络，地址里的共享名没写错。",
    "拒绝访问": "对方共享没有允许 Everyone 打印，或需要对方电脑的账号密码。",
    "打印处理器不存在": "对方共享出来的驱动不完整：先在对方主机上打印一张测试页，再让主机重新共享一次。",
    "0x0000011b": "打印服务 RPC 兼容拦截未生效：重试一次，还不行重启两台电脑后再连。",
    "0x00000709": "共享名无效或同名打印机冲突：确认地址里的共享名没写错；本机已有同名打印机时先删掉旧的；也可重启打印服务后再试。",
    "0x00000bcb": "对方还没装好这台打印机的驱动：先在对方主机上打印一次，或让主机把驱动共享出来。",
    "0x00000bc4": "找不到打印机：检查地址拼写、对方电脑是否开机。",
    "0x00000005": "拒绝访问：对方共享没有允许 Everyone 打印，或需要对方电脑的账号密码。",
    "0x000006d9": "打印服务没启动：已尝试启动，仍失败请重启电脑。",
    "0x00000002": "找不到文件：确认对方电脑已开机、地址正确。",
    "0x00000035": "找不到网络路径：确认对方电脑开机、在同一网络，共享名没写错。",
    "0x00000040": "对方网络连接已断开：请重启对方电脑或检查网络后再试。",
    "0x00000057": "地址格式不对：应为 \\\\电脑名\\共享名，且共享名里不能有空格或特殊符号。",
    "0x0000042d": "对方要求账号密码（登录失败）：让主机勾选允许 Everyone 打印，或连接时填对方电脑的开机用户名和密码。",
}


def hint_for(text):
    """按报错文字 / 错误码查找处理建议。

    HRESULT 常写成 0x8007xxxx（如 0x80070709 = 错误码 1801 = 0x709），
    这里把 0x 开头数字的原值和低 16 位都收进来，与 HINTS 的 0x00000709 这类键比对。
    """
    low = (text or "").lower()
    if not low:
        return ""
    for key, hint in HINTS.items():
        if not key.lower().startswith("0x") and key.lower() in low:
            return hint
    codes = set()
    for m in re.finditer(r"0x([0-9a-f]{1,8})", low):
        v = int(m.group(1), 16)
        codes.add(v)
        codes.add(v & 0xffff)
    for key, hint in HINTS.items():
        if not key.lower().startswith("0x"):
            continue
        try:
            kv = int(key, 16)
        except ValueError:
            continue
        if kv in codes or (kv & 0xffff) in codes:
            return hint
    return ""


def _probe445(ip):
    s = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    s.settimeout(0.35)
    try:
        if s.connect_ex((ip, 445)) == 0:
            return ip
    except Exception:
        pass
    finally:
        s.close()
    return None


def _list_remote_printers(host):
    try:
        p = subprocess.run(["net", "view", "\\\\" + host], capture_output=True, timeout=8,
                           creationflags=CREATE_NO_WINDOW)
    except Exception:
        return []
    out = _decode(p.stdout or b"")
    shares = []
    for line in out.splitlines():
        m = re.search(r"^(.*?)\s+(Print|打印)\s", line.rstrip())
        if m:
            name = m.group(1).strip()
            if name and name not in shares:
                shares.append(name)
    return shares


# Win7 客户端：用 WMI 检查某个共享打印机连接是否已存在
LEGACY_FOUND_PS = r"""
$srv = %s
$path = %s
$found = 0
try {
  foreach ($p in @(Get-WmiObject -Class Win32_Printer)) {
    $sn = [string]$p.ServerName
    $pn = [string]$p.PortName
    $nm = [string]$p.Name
    if ($sn -ieq $srv -or $pn -ieq $path -or $nm -ieq $path) { $found = 1 }
  }
} catch {}
if ($found -eq 1) { Write-Output 'YES' } else { Write-Output 'NO' }
"""


def _legacy_connected(host_path, full):
    rc, out, _ = run_ps(LEGACY_FOUND_PS % (psq(host_path), psq(full)), timeout=30)
    return rc == 0 and "YES" in out.split()


def connect_legacy(full):
    """Win7 客户端连接：rundll32 printui.dll /in（Win7 没有 Add-Printer 命令）。"""
    raw = full.lstrip("\\")
    parts = raw.split("\\", 1)
    if len(parts) != 2 or not parts[0] or not parts[1]:
        return False, "地址格式不对，应为 \\\\电脑名\\共享名"
    host_path = "\\\\" + parts[0]
    if _legacy_connected(host_path, full):
        return True, "这台打印机已经连接过了，可以直接使用。"
    try:
        subprocess.run([_sys32("rundll32.exe"), "printui.dll,PrintUIEntry", "/in", "/q", "/n", full],
                       capture_output=True, timeout=160, creationflags=CREATE_NO_WINDOW)
    except subprocess.TimeoutExpired:
        pass
    except Exception as e:
        return False, "调用系统打印机连接程序失败：%s" % e
    for i in range(3):
        time.sleep(1.2 if i == 0 else 1.5)
        if _legacy_connected(host_path, full):
            return True, "连接成功！以后在打印对话框里直接选这台打印机就行。"
    return False, (
        "连接失败：可能是对方需要账号密码，或本机缺少这台打印机的驱动。\n\n"
        "可以这样处理：\n"
        "1) 先在 Win7 上安装同型号打印机的驱动，再回来重新双击连接；\n"
        "2) 在「运行」里输入 %s 回车，看能否打开对方共享；提示要账号密码时，填对方电脑的开机用户名和密码；\n"
        "3) 还不行用「本地端口法」：控制面板 → 设备和打印机 → 添加打印机 → 添加本地打印机 → "
        "创建新端口选 Local Port，端口名填 %s，再选择这台打印机的驱动。" % (host_path, full))


# -*- coding: utf-8 -*-
# ---------------------------------------------------------------- 界面（v1.3 重设计）

import tkinter.font as tkfont

C_PRIMARY = "#2563EB"
C_PRIMARY_D = "#1D4ED8"
C_PRIMARY_DD = "#1E40AF"
C_PRIMARY_50 = "#EFF6FF"
C_PRIMARY_100 = "#DBEAFE"
C_PRIMARY_200 = "#BFDBFE"
C_OK = "#15803D"
C_OK_BG = "#F0FDF4"
C_OK_LINE = "#BBF7D0"
C_OK_SOFT = "#DCFCE7"
C_BAD = "#B91C1C"
C_BAD_BG = "#FEF2F2"
C_BAD_LINE = "#FECACA"
C_BAD_SOFT = "#FEE2E2"
C_INK = "#0F172A"
C_TEXT = "#334155"
C_MUTED = "#64748B"
C_SURFACE = "#FFFFFF"
C_SOFT = "#F8FAFC"
C_CANVAS = "#F1F5F9"
C_LINE = "#E2E8F0"
C_LINE2 = "#CBD5E1"
C_HOVER = "#FAFCFF"

HOST_STEPS = [
    ("设置打印机共享", "把选中的打印机设为共享"),
    ("放行共享端口", "防火墙放行 445 / 139 / 135 / 137 / 138"),
    ("网络位置", "把当前网络设为「专用网络」"),
    ("共享依赖服务", "打印、网络发现服务保持运行"),
    ("兼容修复", "处理 0x0000011b 等新版系统拦截"),
]


def _resource_path(name):
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, name)


def _parent_bg(w):
    try:
        return w.cget("bg")
    except Exception:
        return C_SURFACE


# ---- 抗锯齿圆角 ----
# Tk Canvas 没有抗锯齿，用矩形+椭圆拼圆角会出现阶梯和缺口。
# 这里改用解析式 SDF 逐像素算覆盖率，生成带透明通道的 PNG 贴到 Canvas 上。
_IMG_CACHE = {}


def _hex_rgb(s):
    s = (s or "#000000").lstrip("#")
    if len(s) == 3:
        s = s[0] * 2 + s[1] * 2 + s[2] * 2
    try:
        return int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16)
    except Exception:
        return 0, 0, 0


def _rr_cov(px, py, w, h, r):
    """点 (px, py) 在圆角矩形 [0,w]×[0,h]（圆角半径 r）内的覆盖率 0~1。"""
    if w <= 0 or h <= 0:
        return 0.0
    if r < 0.0:
        r = 0.0
    if r > w / 2.0:
        r = w / 2.0
    if r > h / 2.0:
        r = h / 2.0
    qx = abs(px - w / 2.0) - (w / 2.0 - r)
    qy = abs(py - h / 2.0) - (h / 2.0 - r)
    ax = qx if qx > 0.0 else 0.0
    ay = qy if qy > 0.0 else 0.0
    m = qx if qx > qy else qy
    if m > 0.0:
        m = 0.0
    d = math.hypot(ax, ay) + m - r
    a = 0.5 - d
    if a <= 0.0:
        return 0.0
    if a >= 1.0:
        return 1.0
    return a


def _png_bytes(w, h, rows):
    def chunk(tag, data):
        return (struct.pack(">I", len(data)) + tag + data +
                struct.pack(">I", zlib.crc32(tag + data) & 0xffffffff))
    raw = b"".join(b"\x00" + bytes(r) for r in rows)
    return (b"\x89PNG\r\n\x1a\n"
            + chunk(b"IHDR", struct.pack(">IIBBBBB", w, h, 8, 6, 0, 0, 0))
            + chunk(b"IDAT", zlib.compress(raw, 9))
            + chunk(b"IEND", b""))


def _round_image(w, h, r, fill, outline=None, width=0, ring=False, focus=None):
    """生成圆角矩形贴图（tk.PhotoImage，四角透明）。

    ring=True 只画描边、内部透明（用于外描边环）；fill=None 同效。
    outline + width>0 时描边向内占 width 像素，其余用 fill 填充。
    focus=(颜色, 内缩, 线宽) 时，在矩形内部再描一圈内嵌焦点环（不改变外形尺寸）。
    """
    w = max(1, int(round(w)))
    h = max(1, int(round(h)))
    r = float(r)
    bw = float(width or 0)
    key = (w, h, round(r, 2), fill, outline, bw, ring, focus)
    img = _IMG_CACHE.get(key)
    if img is not None:
        return img
    has_line = bool(outline) and bw > 0
    fc = _hex_rgb(fill) if fill else None
    oc = _hex_rgb(outline) if has_line else None
    only_line = ring or fc is None
    fg_rgb = _hex_rgb(focus[0]) if focus else None
    f_in = float(focus[1]) if focus else 0.0
    f_w = float(focus[2]) if focus else 0.0
    rows = []
    for y in range(h):
        py = y + 0.5
        row = bytearray()
        for x in range(w):
            px = x + 0.5
            a_out = _rr_cov(px, py, w, h, r)
            if a_out <= 0.0:
                row += b"\x00\x00\x00\x00"
                continue
            a_in = 0.0
            if has_line:
                a_in = _rr_cov(px - bw, py - bw, w - 2.0 * bw, h - 2.0 * bw, r - bw)
            if only_line:
                cov = a_out - a_in
                if cov <= 0.0:
                    row += b"\x00\x00\x00\x00"
                    continue
                if cov > 1.0:
                    cov = 1.0
                c = oc or (0, 0, 0)
                row += bytes((c[0], c[1], c[2], int(round(cov * 255))))
                continue
            if has_line:
                t = a_in / a_out
                if t < 0.0:
                    t = 0.0
                elif t > 1.0:
                    t = 1.0
                cr = oc[0] + (fc[0] - oc[0]) * t
                cg = oc[1] + (fc[1] - oc[1]) * t
                cb = oc[2] + (fc[2] - oc[2]) * t
            else:
                cr, cg, cb = fc[0], fc[1], fc[2]
            if fg_rgb is not None:
                a1 = _rr_cov(px - f_in, py - f_in, w - 2.0 * f_in, h - 2.0 * f_in, r - f_in)
                a2 = _rr_cov(px - f_in - f_w, py - f_in - f_w,
                             w - 2.0 * (f_in + f_w), h - 2.0 * (f_in + f_w),
                             r - f_in - f_w)
                rc = a1 - a2
                if rc > 1.0:
                    rc = 1.0
                if rc > 0.0:
                    cr = cr + (fg_rgb[0] - cr) * rc
                    cg = cg + (fg_rgb[1] - cg) * rc
                    cb = cb + (fg_rgb[2] - cb) * rc
            row += bytes((int(round(cr)), int(round(cg)), int(round(cb)),
                          int(round(a_out * 255))))
        rows.append(row)
    data = base64.b64encode(_png_bytes(w, h, rows)).decode("ascii")
    img = tk.PhotoImage(data=data)
    _IMG_CACHE[key] = img
    return img


def _round_box(c, x1, y1, x2, y2, r, fill, outline=None, width=0, ring=False, focus=None):
    """在 Canvas 上贴一张抗锯齿圆角矩形；x1,y1,x2,y2 为像素坐标（含两端）。"""
    w = int(round(x2 - x1 + 1))
    h = int(round(y2 - y1 + 1))
    if w <= 0 or h <= 0:
        return None
    img = _round_image(w, h, r, fill, outline if width else None,
                       width or 0, ring=ring, focus=focus)
    c.create_image(x1, y1, image=img, anchor="nw")
    return img


def _circle_image(d, fill, outline=None, width=0, ring=False):
    """正圆贴图（d×d，透明底），用于单选点 / 步骤圆点。"""
    return _round_image(d, d, d / 2.0, fill, outline, width, ring=ring)


def _draw_printer(c, x, y, size, color, width=2):
    s = size / 24.0
    w = max(1, int(round(width * s * 2)))
    c.create_rectangle(x + 7 * s, y + 3.5 * s, x + 17 * s, y + 8 * s, outline=color, width=w)
    c.create_rectangle(x + 3.5 * s, y + 8 * s, x + 20.5 * s, y + 16.5 * s, outline=color, width=w)
    c.create_rectangle(x + 7 * s, y + 14 * s, x + 17 * s, y + 20.5 * s, outline=color, width=w)
    r = max(1.0, 1.1 * s)
    c.create_oval(x + 17.2 * s - r, y + 11.4 * s - r, x + 17.2 * s + r, y + 11.4 * s + r,
                  fill=color, outline=color)


def _draw_monitor(c, x, y, size, color, width=2):
    s = size / 24.0
    w = max(1, int(round(width * s * 2)))
    c.create_rectangle(x + 3 * s, y + 4 * s, x + 21 * s, y + 16.5 * s, outline=color, width=w)
    c.create_line(x + 8 * s, y + 20 * s, x + 16 * s, y + 20 * s, fill=color, width=w)
    c.create_line(x + 12 * s, y + 16.5 * s, x + 12 * s, y + 20 * s, fill=color, width=w)


class RoundedButton(tk.Canvas):
    STYLES = {
        "primary": dict(bg=C_PRIMARY, hover=C_PRIMARY_D, active=C_PRIMARY_DD, fg="#FFFFFF",
                        border=C_PRIMARY, dis_bg=C_CANVAS, dis_fg=C_MUTED, dis_border=C_LINE),
        "ghost": dict(bg="#FFFFFF", hover=C_SOFT, active=C_CANVAS, fg=C_TEXT, border=C_LINE,
                      dis_bg=C_CANVAS, dis_fg=C_MUTED, dis_border=C_LINE),
        "copy": dict(bg="#FFFFFF", hover=C_PRIMARY_50, active=C_PRIMARY_100, fg=C_PRIMARY_D,
                     border=C_PRIMARY_200, dis_bg=C_CANVAS, dis_fg=C_MUTED, dis_border=C_LINE),
        "done": dict(bg=C_OK_BG, hover=C_OK_BG, active=C_OK_BG, fg=C_OK, border=C_OK_LINE,
                     dis_bg=C_OK_BG, dis_fg=C_OK, dis_border=C_OK_LINE),
        "soft": dict(bg=C_CANVAS, hover=C_LINE, active=C_LINE2, fg=C_TEXT, border=C_LINE,
                     dis_bg=C_CANVAS, dis_fg=C_MUTED, dis_border=C_LINE),
    }

    def __init__(self, parent, text, command, kind="primary", height=36, padx=16,
                 font=None, radius=8, F="Microsoft YaHei UI"):
        # 不用 Tk 自带高亮框（它画的是方框套圆角）；焦点环由贴图内嵌绘制，画布即按钮本身。
        super().__init__(parent, bg=_parent_bg(parent), highlightthickness=0, bd=0,
                         cursor="hand2", takefocus=1)
        self.F = F
        self.font = font or (F, -13, "bold")
        self.command = command
        self.height = height
        self.padx = padx
        self.radius = radius
        self.kind = kind
        self.enabled = True
        self._hover = False
        self._focus = False
        self._text = text
        self._font = tkfont.Font(family=F, size=self.font[1],
                                 weight="bold" if len(self.font) > 2 else "normal")
        self._base_w = None
        self._resize(text)
        self.bind("<Button-1>", self._on_press)
        self.bind("<ButtonRelease-1>", self._on_release)
        self.bind("<Enter>", self._on_enter)
        self.bind("<Leave>", self._on_leave)
        self.bind("<FocusIn>", self._on_focus_in)
        self.bind("<FocusOut>", self._on_focus_out)
        self.bind("<Return>", self._on_key)
        self.bind("<space>", self._on_key)

    def _resize(self, text):
        # 状态文案变长（如“正在设置，请稍候…”）时按钮跟着加宽；变短则保持原宽不抖动
        need = self._font.measure(text) + 2 * self.padx
        if self._base_w is None:
            self._base_w = need
        w = need if need > self._base_w else self._base_w
        self.configure(width=w, height=self.height)
        self._redraw()

    def _colors(self):
        st = self.STYLES[self.kind]
        if not self.enabled:
            return st["dis_bg"], st["dis_fg"], st["dis_border"]
        if self._hover:
            return st["hover"], st["fg"], st["border"]
        return st["bg"], st["fg"], st["border"]

    def _redraw(self):
        self._paint(*self._colors())

    def _paint(self, fill, fg, border):
        self.delete("all")
        w = int(self.cget("width"))
        h = int(self.cget("height"))
        if w <= 2 or h <= 2:
            return
        focus = None
        if self._focus and self.enabled:
            ring = "#FFFFFF" if self.kind in ("primary", "done") else C_PRIMARY
            focus = (ring, 2.5, 2.0)
        _round_box(self, 0, 0, w - 1, h - 1, self.radius, fill, border, 1, focus=focus)
        self.create_text(w / 2.0, h / 2.0 - 0.5, text=self._text, fill=fg, font=self.font)

    def _on_press(self, e):
        if self.enabled:
            st = self.STYLES[self.kind]
            self._paint(st["active"], st["fg"], st["border"])
        try:
            self.focus_set()
        except Exception:
            pass

    def _on_release(self, e):
        if not self.enabled:
            return
        inside = 0 <= e.x <= int(self.cget("width")) and 0 <= e.y <= int(self.cget("height"))
        self._redraw()
        if inside and callable(self.command):
            self.command()

    def _on_key(self, e):
        if self.enabled and callable(self.command):
            self.command()
        return "break"

    def _on_enter(self, e):
        self._hover = True
        if self.enabled:
            self.configure(cursor="hand2")
            self._redraw()

    def _on_leave(self, e):
        self._hover = False
        self._redraw()

    def _on_focus_in(self, e):
        self._focus = True
        if self.enabled:
            self._redraw()

    def _on_focus_out(self, e):
        self._focus = False
        self._redraw()

    def set_text(self, text):
        self._text = text
        self._resize(text)

    def set_kind(self, kind):
        self.kind = kind
        self._redraw()

    def set_enabled(self, enabled, kind=None):
        self.enabled = bool(enabled)
        if kind:
            self.kind = kind
        if not self.enabled:
            self._focus = False
        self.configure(cursor="hand2" if self.enabled else "arrow")
        self._redraw()


class Chip(tk.Canvas):
    STYLES = {
        "ok": (C_OK_BG, C_OK_LINE, C_OK),
        "off": (C_CANVAS, C_LINE, C_MUTED),
        "err": (C_BAD_BG, C_BAD_LINE, C_BAD),
        "info": (C_PRIMARY_50, C_PRIMARY_200, C_PRIMARY_D),
        "ver": (C_SOFT, C_LINE, C_MUTED),
    }

    def __init__(self, parent, F, bg=None):
        super().__init__(parent, bg=bg or _parent_bg(parent), highlightthickness=0, bd=0,
                         width=10, height=24)
        self.F = F
        self._font = tkfont.Font(family=F, size=-12, weight="bold")
        self._text = ""
        self._kind = "off"

    def set(self, text, kind="off"):
        self._text = text
        self._kind = kind
        if not text:
            self.delete("all")
            self.configure(width=1, height=1)
            return
        fill, line, fg = self.STYLES.get(kind, self.STYLES["off"])
        w = self._font.measure(text) + 22
        self.configure(width=w, height=24)
        self.delete("all")
        _round_box(self, 0, 0, w - 1, 23, 11, fill, line, 1)
        self.create_text(w / 2.0, 11.5, text=text, fill=fg, font=(self.F, -12, "bold"))


class StepRow(tk.Frame):
    STATES = {
        "wait": (C_CANVAS, C_MUTED),
        "run": (C_PRIMARY_100, C_PRIMARY),
        "ok": (C_OK_SOFT, C_OK),
        "fail": (C_BAD_SOFT, C_BAD),
        "skip": (C_CANVAS, C_MUTED),
    }

    def __init__(self, parent, F, idx, title, hint):
        super().__init__(parent, bg="#FFFFFF", height=30)
        self.pack_propagate(False)
        self.F = F
        self.idx = idx
        self.title = title
        self.hint = hint
        self.state = "wait"
        self.current_detail = hint
        self.dot = tk.Canvas(self, width=18, height=18, bg="#FFFFFF", highlightthickness=0)
        self.dot.pack(side="left", padx=(14, 8))
        self.lbl_t = tk.Label(self, text=title, bg="#FFFFFF", fg=C_INK, font=(F, -13, "bold"))
        self.lbl_t.pack(side="left")
        self.lbl_d = tk.Label(self, text=hint, bg="#FFFFFF", fg=C_MUTED, font=(F, -12), anchor="w")
        self.lbl_d.pack(side="left", padx=(8, 8), fill="x", expand=True)

    def set_state(self, state, detail=None):
        self.state = state
        if detail is not None:
            self.current_detail = detail
        bg, fg = self.STATES[state]
        glyph = {"wait": str(self.idx + 1), "run": "•", "ok": "✓", "fail": "✕", "skip": "–"}[state]
        self.dot.delete("all")
        self.dot.create_image(0, 0, image=_circle_image(18, bg), anchor="nw")
        self.dot.create_text(9, 8.5, text=glyph, fill=fg, font=(self.F, -10, "bold"))
        self.lbl_d.configure(text=self.current_detail,
                             fg=C_BAD if state == "fail" else (C_TEXT if state == "ok" else C_MUTED))


class Banner(tk.Frame):
    PALETTE = {
        "ok": (C_OK_BG, C_OK_LINE, C_OK, "#14532D"),
        "err": (C_BAD_BG, C_BAD_LINE, C_BAD, "#7F1D1D"),
        "info": (C_PRIMARY_50, C_PRIMARY_200, C_PRIMARY_D, C_TEXT),
    }

    def __init__(self, parent, F):
        super().__init__(parent, bg=C_PRIMARY_50, highlightthickness=1,
                         highlightbackground=C_PRIMARY_200)
        self.F = F

    def show(self, kind, title, body="", detail=None, action_text=None, action_cmd=None):
        bg, line, accent, body_fg = self.PALETTE.get(kind, self.PALETTE["info"])
        for w in self.winfo_children():
            w.destroy()
        self.configure(bg=bg, highlightbackground=line)
        glyph = {"ok": "✓", "err": "!", "info": "i"}.get(kind, "i")

        top = tk.Frame(self, bg=bg)
        top.pack(fill="x", padx=12, pady=(9, 0))
        ic = tk.Canvas(top, width=18, height=18, bg=bg, highlightthickness=0)
        ic.pack(side="left")
        ic.create_image(0, 0, image=_circle_image(18, accent), anchor="nw")
        ic.create_text(9, 8.5, text=glyph, fill="#FFFFFF", font=(self.F, -11, "bold"))
        tk.Label(top, text=title, bg=bg, fg=accent, font=(self.F, -13, "bold"),
                 anchor="w").pack(side="left", padx=(8, 0))
        if body:
            tk.Label(self, text=body, bg=bg, fg=body_fg, font=(self.F, -12), justify="left",
                     anchor="w", wraplength=700).pack(fill="x", padx=(38, 12), pady=(2, 0))

        links = []
        holder = None
        if action_text:
            lb = tk.Label(self, text=action_text, bg=bg, fg=accent, font=(self.F, -12, "bold"),
                          cursor="hand2")
            lb.bind("<Button-1>", lambda e: action_cmd() if callable(action_cmd) else None)
            links.append(lb)
        if detail:
            dl = tk.Label(self, text="查看详情 ▾", bg=bg, fg=accent, font=(self.F, -12, "bold"),
                          cursor="hand2")
            holder = {"lbl": None, "footer": None}

            def toggle(e, holder=holder, dl=dl, detail=detail, bg=bg, body_fg=body_fg):
                if holder["lbl"] is None:
                    lb2 = tk.Label(self, text=detail, bg=bg, fg=body_fg, font=(self.F, -12),
                                   justify="left", anchor="w", wraplength=690)
                    lb2.pack(fill="x", padx=(38, 12), pady=(4, 0), before=holder["footer"])
                    holder["lbl"] = lb2
                    dl.configure(text="收起详情 ▴")
                else:
                    holder["lbl"].destroy()
                    holder["lbl"] = None
                    dl.configure(text="查看详情 ▾")

            dl.bind("<Button-1>", toggle)
            links.append(dl)

        if links:
            fr = tk.Frame(self, bg=bg)
            fr.pack(fill="x", padx=(38, 12), pady=(5, 9))
            if holder is not None:
                holder["footer"] = fr
            for lb in links:
                lb.pack(side="left", padx=(0, 14))
        else:
            tk.Frame(self, bg=bg, height=9).pack(fill="x")


class RoleCard(tk.Frame):
    def __init__(self, parent, F, title, subtitle, icon_kind, command):
        super().__init__(parent, bg="#FFFFFF", highlightthickness=1,
                         highlightbackground=C_LINE, cursor="hand2")
        self.F = F
        self.icon_kind = icon_kind
        self.command = command
        self.active = False
        self.tile = tk.Canvas(self, width=34, height=34, bg="#FFFFFF", highlightthickness=0)
        self.tile.pack(side="left", padx=(10, 10), pady=9)
        tf = tk.Frame(self, bg="#FFFFFF")
        tf.pack(side="left", anchor="w", pady=9)
        self.lbl_t = tk.Label(tf, text=title, bg="#FFFFFF", fg=C_INK, font=(F, -14, "bold"))
        self.lbl_t.pack(anchor="w")
        self.lbl_s = tk.Label(tf, text=subtitle, bg="#FFFFFF", fg=C_MUTED, font=(F, -12))
        self.lbl_s.pack(anchor="w")
        for w in (self, self.tile, tf, self.lbl_t, self.lbl_s):
            w.bind("<Button-1>", lambda e: self.command())
        self._paint()

    def _paint(self):
        bg = C_PRIMARY_50 if self.active else "#FFFFFF"
        line = C_PRIMARY if self.active else C_LINE
        for w in (self, self.tile, self.lbl_t.master):
            w.configure(bg=bg)
        self.configure(highlightbackground=line)
        self.lbl_t.configure(bg=bg, fg=C_PRIMARY_D if self.active else C_INK)
        self.lbl_s.configure(bg=bg, fg=C_TEXT if self.active else C_MUTED)
        self.tile.configure(bg=bg)
        self.tile.delete("all")
        if self.active:
            _round_box(self.tile, 1, 1, 32, 32, 8, C_PRIMARY, C_PRIMARY, 1)
            color = "#FFFFFF"
        else:
            _round_box(self.tile, 1, 1, 32, 32, 8, C_CANVAS, C_LINE, 1)
            color = C_MUTED
        if self.icon_kind == "printer":
            _draw_printer(self.tile, 7, 7, 20, color, 1.8)
        else:
            _draw_monitor(self.tile, 7, 7, 20, color, 1.8)

    def set_active(self, active):
        self.active = bool(active)
        self._paint()


class PrinterList(tk.Frame):
    ROW_H = 54
    HEAD_H = 30

    def __init__(self, parent, F, on_select=None, on_connect=None):
        super().__init__(parent, bg="#FFFFFF")
        self.F = F
        self.on_select_cb = on_select
        self.on_connect_cb = on_connect
        self.rows = {}
        self.order = []
        self.selected = None
        self._hover = None
        self.locked = False
        self.local_ips = set()

        self.header = tk.Frame(self, bg=C_SOFT, height=self.HEAD_H)
        self.header.pack(fill="x")
        self.header.pack_propagate(False)
        tk.Frame(self.header, bg=C_SOFT, width=3).pack(side="left", fill="y")
        hin = tk.Frame(self.header, bg=C_SOFT)
        self.hin = hin
        hin.pack(side="left", fill="both", expand=True, padx=(13, 0))
        tk.Frame(hin, bg=C_SOFT, width=28).pack(side="left")
        self.right_pad = tk.Frame(hin, bg=C_SOFT, width=16)
        self.right_pad.pack(side="right", fill="y")
        self.right_pad.pack_propagate(False)
        fn = tk.Frame(hin, bg=C_SOFT, width=360, height=18)
        fn.pack(side="left")
        fn.pack_propagate(False)
        tk.Label(fn, text="打印机", bg=C_SOFT, fg=C_MUTED, font=(F, -12, "bold"),
                 anchor="w").pack(fill="x")
        fh = tk.Frame(hin, bg=C_SOFT, width=170, height=18)
        fh.pack(side="left")
        fh.pack_propagate(False)
        tk.Label(fh, text="所在电脑", bg=C_SOFT, fg=C_MUTED, font=(F, -12, "bold"),
                 anchor="w").pack(fill="x")
        fs = tk.Frame(hin, bg=C_SOFT, width=96, height=18)
        fs.pack(side="right")
        fs.pack_propagate(False)
        tk.Label(fs, text="状态", bg=C_SOFT, fg=C_MUTED, font=(F, -12, "bold"),
                 anchor="w").pack(fill="x")

        self.cv = tk.Canvas(self, bg="#FFFFFF", highlightthickness=0, bd=0, height=170)
        self.vsb = ttk.Scrollbar(self, orient="vertical", command=self.cv.yview,
                                 style="Vertical.TScrollbar")
        self.cv.configure(yscrollcommand=self.vsb.set)
        self.cv.pack(side="left", fill="both", expand=True)
        self.inner = tk.Frame(self.cv, bg="#FFFFFF")
        self._win = self.cv.create_window((0, 0), window=self.inner, anchor="nw")
        self.inner.bind("<Configure>", self._on_inner_config)
        self.cv.bind("<Configure>", self._on_cv_config)

    def _on_inner_config(self, e):
        self.cv.configure(scrollregion=self.cv.bbox("all"))

    def _on_cv_config(self, e):
        self.cv.itemconfigure(self._win, width=e.width)
        self.after_idle(self._auto_scroll)

    def _auto_scroll(self):
        try:
            need = self.inner.winfo_reqheight() > self.cv.winfo_height() + 1
        except Exception:
            return
        if need:
            if not self.vsb.winfo_manager():
                self.vsb.pack(side="right", fill="y", before=self.cv)
                self.right_pad.configure(width=28)
        else:
            if self.vsb.winfo_manager():
                self.vsb.pack_forget()
                self.right_pad.configure(width=16)
        try:
            self.cv.configure(scrollregion=self.cv.bbox("all"))
        except Exception:
            pass

    def _on_wheel(self, e):
        if self.cv.yview() != (0.0, 1.0):
            self.cv.yview_scroll(int(-e.delta / 120), "units")
        return "break"

    def clear(self):
        for w in self.inner.winfo_children():
            w.destroy()
        self.rows.clear()
        self.order = []
        self.selected = None
        self._hover = None
        self.cv.yview_moveto(0)
        self.after_idle(self._auto_scroll)

    def add(self, share, host, path, connected):
        if path in self.rows:
            self.set_status(path, connected)
            return
        F = self.F
        outer = tk.Frame(self.inner, bg="#FFFFFF", height=self.ROW_H)
        outer.pack(fill="x")
        outer.pack_propagate(False)
        bar = tk.Frame(outer, bg="#FFFFFF", width=3)
        bar.pack(side="left", fill="y")
        box = tk.Frame(outer, bg="#FFFFFF")
        box.pack(side="left", fill="both", expand=True, padx=(13, 16))
        rw = tk.Frame(box, bg="#FFFFFF", width=28, height=20)
        rw.pack(side="left")
        rw.pack_propagate(False)
        radio = tk.Canvas(rw, width=16, height=16, bg="#FFFFFF", highlightthickness=0)
        radio.place(x=0, rely=0.5, anchor="w")
        nw = tk.Frame(box, bg="#FFFFFF", width=360, height=42)
        nw.pack(side="left")
        nw.pack_propagate(False)
        lbl_name = tk.Label(nw, text=share, bg="#FFFFFF", fg=C_INK, font=(F, -14, "bold"),
                            anchor="w")
        lbl_name.pack(fill="x", anchor="w")
        lbl_sub = tk.Label(nw, text="连接地址  " + path, bg="#FFFFFF", fg=C_MUTED,
                           font=(F, -12), anchor="w")
        lbl_sub.pack(fill="x", anchor="w", pady=(1, 0))
        hw = tk.Frame(box, bg="#FFFFFF", width=170, height=38)
        hw.pack(side="left")
        hw.pack_propagate(False)
        lbl_host = tk.Label(hw, text=host, bg="#FFFFFF", fg=C_TEXT, font=(F, -13), anchor="w")
        lbl_host.pack(fill="x", anchor="w")
        is_local = host in self.local_ips
        lbl_hsub = tk.Label(hw, text=("本机 · 不用连接" if is_local else ""), bg="#FFFFFF",
                            fg=C_MUTED, font=(F, -12), anchor="w")
        lbl_hsub.pack(fill="x", anchor="w")
        chip = Chip(box, F, bg="#FFFFFF")
        chip.pack(side="right")

        r = dict(outer=outer, bar=bar, box=box, rw=rw, radio=radio, nw=nw, hw=hw,
                 lbl_name=lbl_name, lbl_sub=lbl_sub, lbl_host=lbl_host, lbl_hsub=lbl_hsub,
                 chip=chip, share=share, host=host, path=path, local=is_local,
                 connected=bool(connected),
                 widgets=[outer, box, rw, radio, nw, lbl_name, lbl_sub, hw, lbl_host, lbl_hsub])
        self.rows[path] = r
        self.order.append(path)
        self._refresh_chip(r)
        self.after_idle(self._auto_scroll)
        for w in r["widgets"] + [bar, chip]:
            w.bind("<Button-1>", lambda e, p=path: self._click(p))
            w.bind("<Double-Button-1>", lambda e, p=path: self._dbl(p))
            w.bind("<Enter>", lambda e, p=path: self._enter(p))
            w.bind("<Leave>", lambda e, p=path: self._leave(p))
            w.bind("<MouseWheel>", self._on_wheel)
        self._paint(path)

    def _refresh_chip(self, r):
        if r.get("local"):
            r["chip"].set("本机", "info")
        else:
            connected = bool(r.get("connected"))
            r["chip"].set("已连接" if connected else "未连接", "ok" if connected else "off")

    def _click(self, path):
        if self.locked:
            return
        self.select(path)

    def _dbl(self, path):
        if self.locked:
            return
        self.select(path)
        if callable(self.on_connect_cb):
            self.on_connect_cb(path)

    def _enter(self, path):
        if self.locked or path == self.selected:
            return
        if self._hover != path:
            prev = self._hover
            self._hover = path
            if prev:
                self._paint(prev)
            self._paint(path)

    def _leave(self, path):
        if self._hover == path:
            self._hover = None
            self._paint(path)

    def _paint(self, path):
        r = self.rows.get(path)
        if not r:
            return
        sel = (path == self.selected)
        hov = (path == self._hover) and not sel and not self.locked
        bg = C_PRIMARY_50 if sel else (C_HOVER if hov else "#FFFFFF")
        for w in r["widgets"]:
            w.configure(bg=bg)
        r["bar"].configure(bg=C_PRIMARY if sel else bg)
        rc = r["radio"]
        rc.configure(bg=bg)
        rc.delete("all")
        if sel:
            img = _round_image(16, 16, 8.0, "#FFFFFF", C_PRIMARY, 4.0)
        else:
            img = _round_image(16, 16, 8.0, "#FFFFFF", C_LINE2, 1.5)
        rc.create_image(0, 0, image=img, anchor="nw")

    def select(self, path, notify=True):
        if path not in self.rows:
            return
        prev = self.selected
        self.selected = path
        if prev:
            self._paint(prev)
        self._paint(path)
        if notify and callable(self.on_select_cb):
            self.on_select_cb(path)

    def set_status(self, path, connected):
        r = self.rows.get(path)
        if r:
            r["connected"] = bool(connected)
            self._refresh_chip(r)

    def set_locked(self, locked):
        self.locked = bool(locked)
        if locked:
            self._hover = None
        for p in self.order:
            self._paint(p)

    def set_local_ips(self, ips):
        self.local_ips = set(ips)
        for p, r in self.rows.items():
            r["local"] = r["host"] in self.local_ips
            r["lbl_hsub"].configure(text=("本机 · 不用连接" if r["local"] else ""))
            self._refresh_chip(r)


def _pick_ui_font(root):
    """Win7 没有 Microsoft YaHei UI，退回微软雅黑 / 宋体。"""
    try:
        fams = set(tkfont.families(root))
        for f in ("Microsoft YaHei UI", "Microsoft YaHei", "微软雅黑", "SimSun"):
            if f in fams:
                return f
    except Exception:
        pass
    return "Microsoft YaHei UI"


class App:
    def __init__(self, root):
        self.root = root
        self.F = _pick_ui_font(root)
        self.MONO = "Consolas"
        self.legacy = legacy_mode()
        self.q = queue.Queue()
        self.printers = []
        self.scan_rows = {}
        self.local_addrs = []
        self.local_ip_set = set()
        self._local_hosts = set()
        self.connected = set()
        self.installed_paths = set()
        self.compat_ready = False
        self.scanning = False
        self.connecting = False
        self.host_running = False
        self.host_failed = []
        self.step_applicable = 4 if self.legacy else 5
        self._host_name = ""
        self._host_share = ""
        self._conn_log = []
        self._addr_copyable = False
        self._addr_allowed = True
        self._manual_placeholder = True
        self.host_failed = []
        self.role = "host"

        root.title(APP_NAME)
        root.geometry("880x660")
        root.minsize(860, 640)
        self._set_icon()
        self._build_style()
        self._build_ui()

        threading.Thread(target=lambda: self.q.put(("local_addrs", get_local_addresses())),
                         daemon=True).start()
        self._load_printers()
        self.root.after(60, self._pump)

    def _set_icon(self):
        try:
            ico = _resource_path("app.ico")
            if os.path.exists(ico):
                self.root.iconbitmap(default=ico)
        except Exception:
            pass

    # ---------- 样式 ----------
    def _build_style(self):
        style = ttk.Style()
        try:
            style.theme_use("clam")
        except Exception:
            pass
        style.configure("TCombobox", fieldbackground=C_SURFACE, background=C_SURFACE,
                        foreground=C_INK, arrowcolor=C_MUTED, bordercolor=C_LINE2,
                        lightcolor=C_LINE2, darkcolor=C_LINE2, padding=(8, 7),
                        relief="flat", arrowsize=14)
        style.map("TCombobox",
                  fieldbackground=[("readonly", C_SURFACE), ("disabled", C_CANVAS)],
                  foreground=[("readonly", C_INK), ("disabled", C_MUTED)],
                  selectbackground=[("readonly", C_SURFACE)],
                  selectforeground=[("readonly", C_INK)],
                  bordercolor=[("focus", C_PRIMARY), ("active", C_LINE2), ("readonly", C_LINE2)],
                  lightcolor=[("focus", C_PRIMARY), ("readonly", C_LINE2)],
                  darkcolor=[("focus", C_PRIMARY), ("readonly", C_LINE2)],
                  arrowcolor=[("disabled", C_LINE2), ("readonly", C_MUTED)])
        style.configure("Thin.Horizontal.TProgressbar", troughcolor=C_LINE, background=C_PRIMARY,
                        bordercolor=C_LINE, lightcolor=C_PRIMARY, darkcolor=C_PRIMARY,
                        thickness=4, borderwidth=0)
        style.configure("Vertical.TScrollbar", troughcolor="#FFFFFF", background=C_LINE2,
                        bordercolor="#FFFFFF", arrowcolor=C_MUTED, lightcolor=C_LINE2,
                        darkcolor=C_LINE2, gripcount=0, arrowsize=10, width=10)
        try:
            self.root.option_add("*TCombobox*Listbox.font", (self.F, -13))
            self.root.option_add("*TCombobox*Listbox.background", C_SURFACE)
            self.root.option_add("*TCombobox*Listbox.foreground", C_INK)
            self.root.option_add("*TCombobox*Listbox.selectBackground", C_PRIMARY)
            self.root.option_add("*TCombobox*Listbox.selectForeground", "#FFFFFF")
            self.root.option_add("*TCombobox*Listbox.borderWidth", "0")
        except Exception:
            pass

    # ---------- 顶层结构 ----------
    def _build_ui(self):
        root = self.root
        root.configure(bg=C_SURFACE)

        header = tk.Frame(root, bg=C_SURFACE)
        header.pack(fill="x")
        head_in = tk.Frame(header, bg=C_SURFACE)
        head_in.pack(fill="x", padx=24, pady=(10, 8))
        left = tk.Frame(head_in, bg=C_SURFACE)
        left.pack(side="left")
        tile = tk.Canvas(left, width=36, height=36, bg=C_SURFACE, highlightthickness=0)
        tile.pack(side="left", padx=(0, 11))
        _round_box(tile, 0, 0, 35, 35, 10, C_PRIMARY, C_PRIMARY, 1)
        _draw_printer(tile, 8, 8, 20, "#FFFFFF", 1.9)
        tt = tk.Frame(left, bg=C_SURFACE)
        tt.pack(side="left")
        tk.Label(tt, text=APP_NAME, bg=C_SURFACE, fg=C_INK, font=(self.F, -18, "bold")).pack(anchor="w")
        tk.Label(tt, text="把设共享、查地址、连打印机，收进三次点击", bg=C_SURFACE, fg=C_MUTED,
                 font=(self.F, -12)).pack(anchor="w")
        ver = APP_VER + (" · Win7 模式" if self.legacy else " · 兼容 Win7")
        self.chip_ver = Chip(head_in, self.F, bg=C_SURFACE)
        self.chip_ver.set(ver, "ver")
        self.chip_ver.pack(side="right")
        tk.Frame(root, bg=C_LINE, height=1).pack(fill="x")

        roles = tk.Frame(root, bg=C_SURFACE)
        roles.pack(fill="x", padx=24, pady=(10, 0))
        roles.grid_columnconfigure(0, weight=1, uniform="role")
        roles.grid_columnconfigure(1, weight=1, uniform="role")
        self.role_host = RoleCard(roles, self.F, "这台电脑连着打印机", "开启共享，给同事用", "printer",
                                  lambda: self._switch_role("host", save=True))
        self.role_host.grid(row=0, column=0, sticky="ew", padx=(0, 6))
        self.role_client = RoleCard(roles, self.F, "这台电脑要用打印机", "扫描并连接共享打印机", "monitor",
                                    lambda: self._switch_role("client", save=True))
        self.role_client.grid(row=0, column=1, sticky="ew", padx=(6, 0))

        main = tk.Frame(root, bg=C_SURFACE)
        main.pack(fill="both", expand=True, padx=24, pady=(10, 10))
        self.panel_host = tk.Frame(main, bg=C_SURFACE)
        self.panel_client = tk.Frame(main, bg=C_SURFACE)
        self._build_host(self.panel_host)
        self._build_client(self.panel_client)

        init_role = "client" if "--client" in sys.argv else (load_cfg().get("role") or "host")
        if init_role not in ("host", "client"):
            init_role = "host"
        self._switch_role(init_role, save=False)

    def _switch_role(self, role, save=True):
        if role not in ("host", "client"):
            role = "host"
        self.role = role
        self.role_host.set_active(role == "host")
        self.role_client.set_active(role == "client")
        self.panel_host.pack_forget()
        self.panel_client.pack_forget()
        if role == "host":
            self.panel_host.pack(fill="both", expand=True)
        else:
            self.panel_client.pack(fill="both", expand=True)
        if save:
            cfg = load_cfg()
            if cfg.get("role") != role:
                cfg["role"] = role
                save_cfg(cfg)

    # ---------- 主机页 ----------
    def _build_host(self, parent):
        F = self.F
        tk.Label(parent, text="要共享的打印机", bg=C_SURFACE, fg=C_TEXT,
                 font=(F, -12, "bold")).pack(anchor="w")
        r1 = tk.Frame(parent, bg=C_SURFACE)
        r1.pack(fill="x", pady=(5, 0))
        self.printer_var = tk.StringVar()
        self.cb_printer = ttk.Combobox(r1, textvariable=self.printer_var, state="readonly",
                                       font=(F, -13))
        self.cb_printer.pack(side="left", fill="x", expand=True)
        self.cb_printer.bind("<<ComboboxSelected>>", self._on_printer_selected)
        self.btn_refresh = RoundedButton(r1, "刷新", self._load_printers, kind="ghost",
                                         height=36, padx=16, F=F)
        self.btn_refresh.pack(side="left", padx=(8, 0))

        r2 = tk.Frame(parent, bg=C_SURFACE)
        r2.pack(fill="x", pady=(10, 0))
        self.btn_share = RoundedButton(r2, "一键开启共享", self._on_share, kind="primary",
                                       height=40, padx=22, font=(F, -14, "bold"), F=F)
        self.btn_share.pack(side="right", anchor="s")
        left = tk.Frame(r2, bg=C_SURFACE)
        left.pack(side="left", fill="x", expand=True, padx=(0, 16))
        lab = tk.Frame(left, bg=C_SURFACE)
        lab.pack(anchor="w")
        tk.Label(lab, text="共享名", bg=C_SURFACE, fg=C_TEXT, font=(F, -12, "bold")).pack(side="left")
        tk.Label(lab, text="英文、数字、- _ .，不含空格", bg=C_SURFACE, fg=C_MUTED,
                 font=(F, -12)).pack(side="left", padx=(8, 0))
        line = tk.Frame(left, bg=C_SURFACE)
        line.pack(fill="x", pady=(5, 0))
        self.share_var = tk.StringVar()
        self.ent_share = tk.Entry(line, textvariable=self.share_var, width=24,
                                  font=(self.MONO, -13), relief="flat", bd=0,
                                  bg="#FFFFFF", fg=C_INK, insertbackground=C_INK,
                                  highlightthickness=1, highlightbackground=C_LINE2,
                                  highlightcolor=C_PRIMARY)
        self.ent_share.pack(side="left", ipady=8)
        self.chip_state = Chip(line, F, bg=C_SURFACE)
        self.chip_state.pack(side="left", padx=(10, 0))

        self.host_banner_slot = tk.Frame(parent, bg=C_SURFACE)
        self.host_banner_slot.pack(fill="x")
        self.host_banner = Banner(self.host_banner_slot, F)

        sh = tk.Frame(parent, bg=C_SURFACE)
        sh.pack(fill="x", pady=(11, 5))
        tk.Label(sh, text="完成情况", bg=C_SURFACE, fg=C_INK,
                 font=(F, -13, "bold")).pack(side="left")
        self.lbl_summary = tk.Label(sh, text="", bg=C_SURFACE, fg=C_MUTED, font=(F, -12))
        self.lbl_summary.pack(side="right")

        card = tk.Frame(parent, bg="#FFFFFF", highlightthickness=1, highlightbackground=C_LINE)
        card.pack(fill="x")
        self.steps = []
        for i, (title, hint) in enumerate(HOST_STEPS):
            row = StepRow(card, F, i, title, hint)
            row.pack(fill="x")
            if i < len(HOST_STEPS) - 1:
                tk.Frame(card, bg="#F1F5F9", height=1).pack(fill="x", padx=14)
            self.steps.append(row)
        if self.legacy:
            self.steps[4].set_state("skip", "Win7 不需要")
        self._reset_steps()

        self.addr_slot = tk.Frame(parent, bg=C_SURFACE)
        self.addr_slot.pack(fill="x")
        self.addr_card = tk.Frame(self.addr_slot, bg=C_PRIMARY_50, highlightthickness=1,
                                  highlightbackground=C_PRIMARY_200)
        ain = tk.Frame(self.addr_card, bg=C_PRIMARY_50)
        ain.pack(fill="x", padx=16, pady=(8, 8))
        tk.Label(ain, text="发给同事的连接地址", bg=C_PRIMARY_50, fg=C_PRIMARY_DD,
                 font=(F, -12, "bold")).pack(anchor="w")
        mainrow = tk.Frame(ain, bg=C_PRIMARY_50)
        mainrow.pack(fill="x", pady=(2, 0))
        self.addr_ip_var = tk.StringVar(value="")
        self.addr_name_var = tk.StringVar(value="")
        self.lbl_addr_ip = tk.Label(mainrow, textvariable=self.addr_ip_var, bg=C_PRIMARY_50,
                                    fg=C_INK, font=(self.MONO, -16, "bold"), anchor="w")
        self.lbl_addr_ip.pack(side="left")
        self.btn_copy = RoundedButton(mainrow, "复制", self._copy_ip, kind="copy", height=32,
                                      padx=14, font=(F, -12, "bold"), F=F)
        self.btn_copy.pack(side="right")
        tk.Label(ain, textvariable=self.addr_name_var, bg=C_PRIMARY_50, fg=C_MUTED,
                 font=(F, -12)).pack(anchor="w", pady=(3, 0))
        self.lbl_addr_ip.bind("<Button-1>", lambda e: self._copy_ip())
        self.lbl_addr_ip.configure(cursor="hand2")

        self.host_note_slot = tk.Frame(parent, bg=C_SURFACE)
        self.host_note_slot.pack(fill="x")
        self.host_note = tk.Label(self.host_note_slot, bg=C_SURFACE, fg=C_MUTED, justify="left",
                                  wraplength=800, font=(F, -12),
                                  text="接下来：同事电脑打开本软件，切到「这台电脑要用打印机」→ 点扫描 → 选中后点「连接这台打印机」。本机保持开机、别休眠即可。")
        self.host_note.pack(anchor="w", fill="x", pady=(6, 0))

    def _reset_steps(self):
        for r in self.steps:
            r.set_state("wait", r.hint)
        if self.legacy and len(self.steps) > 4:
            self.steps[4].set_state("skip", "Win7 不需要")
        self.host_failed = []
        self._addr_allowed = True
        self.lbl_summary.configure(text="将自动完成 %d 步" % self.step_applicable)

    def _current_printer(self):
        name = self.printer_var.get()
        return next((p for p in self.printers if p.get("Name") == name), None)

    def _set_note_visible(self, visible):
        if visible:
            self.host_note_slot.pack_propagate(True)
            if not self.host_note.winfo_manager():
                self.host_note.pack(anchor="w", fill="x", pady=(6, 0))
        else:
            if self.host_note.winfo_manager():
                self.host_note.pack_forget()
            self.host_note_slot.pack_propagate(False)
            self.host_note_slot.configure(height=1)

    def _show_host_banner(self, kind, title, body="", action_text=None, action_cmd=None):
        self.host_banner.show(kind, title, body, action_text=action_text, action_cmd=action_cmd)
        self.host_banner_slot.pack_propagate(True)
        if not self.host_banner.winfo_manager():
            self.host_banner.pack(fill="x", pady=(10, 0))
        self._set_note_visible(False)

    def _hide_host_banner(self):
        if self.host_banner.winfo_manager():
            self.host_banner.pack_forget()
        self.host_banner_slot.pack_propagate(False)
        self.host_banner_slot.configure(height=1)
        self._set_note_visible(True)

    def _update_addr_card(self):
        item = self._current_printer()
        ips = [a.get("IP") for a in self.local_addrs if a.get("IP")]
        ip0 = ips[0] if ips else ""
        if item and item.get("Shared") and item.get("ShareName"):
            if not self._addr_allowed:
                self._hide_addr_card()
                self._addr_copyable = False
                return
            share = item.get("ShareName")
            if ip0:
                text = "\\\\%s\\%s" % (ip0, share)
                self._addr_copyable = True
                self.btn_copy.set_enabled(True, kind="copy")
                self.btn_copy.set_text("复制")
            else:
                text = "正在读取本机 IP…"
                self._addr_copyable = False
                self.btn_copy.set_enabled(False)
                self.btn_copy.set_text("复制")
            self.addr_ip_var.set(text)
            self.addr_name_var.set("或 \\\\%s\\%s（按电脑名，IP 变了也能用）" % (socket.gethostname(), share))
            self.addr_slot.pack_propagate(True)
            if self._addr_allowed and not self.addr_card.winfo_manager():
                self.addr_card.pack(fill="x", pady=(12, 0))
        else:
            self._addr_copyable = False
            self._hide_addr_card()

    def _hide_addr_card(self):
        if self.addr_card.winfo_manager():
            self.addr_card.pack_forget()
        self.addr_slot.pack_propagate(False)
        self.addr_slot.configure(height=1)

    def _copy_ip(self):
        if not self._addr_copyable:
            return
        text = self.addr_ip_var.get()
        if not text or text.startswith("正在"):
            return
        try:
            self.root.clipboard_clear()
            self.root.clipboard_append(text)
            self.root.update()
        except Exception:
            return
        self.btn_copy.set_kind("done")
        self.btn_copy.set_text("✓ 已复制")

        def restore():
            if self._addr_copyable:
                self.btn_copy.set_kind("copy")
                self.btn_copy.set_text("复制")
        self.root.after(1800, restore)

    def _load_printers(self):
        self.printer_var.set("正在读取本机打印机…")
        self.cb_printer.configure(values=[], state="disabled")
        self.btn_refresh.set_enabled(False)
        threading.Thread(target=lambda: self.q.put(("printers", physical_printers(get_printers()))),
                         daemon=True).start()

    def _on_printer_selected(self, event=None):
        item = self._current_printer()
        if not item:
            return
        name = item.get("Name")
        if item.get("Shared"):
            share = item.get("ShareName") or make_share_name(name)
            self.share_var.set(share)
            self.chip_state.set("已共享", "ok")
        else:
            self.share_var.set(make_share_name(name))
            self.chip_state.set("未共享", "off")
        self._hide_host_banner()
        self._reset_steps()
        self._update_addr_card()

    def _start_host_job(self, name, share, indices):
        self.host_running = True
        self._addr_allowed = False
        self._update_addr_card()
        self.host_failed = []
        self._host_name = name
        self._host_share = share
        self.btn_share.set_enabled(False)
        self.btn_share.set_text("正在设置，请稍候…")
        self.cb_printer.configure(state="disabled")
        self.btn_refresh.set_enabled(False)
        self._hide_host_banner()
        for idx in indices:
            self.steps[idx].set_state("wait", self.steps[idx].hint)
        self.lbl_summary.configure(text="正在处理…")

        def work():
            funcs = {
                0: lambda: step_share(name, share),
                1: step_firewall,
                2: step_profile,
                3: step_services,
                4: step_compat,
            }
            for idx in indices:
                self.q.put(("host_step_begin", idx))
                try:
                    ok, detail = funcs[idx]()
                except Exception as e:
                    ok, detail = False, str(e)
                self.q.put(("host_step", idx, ok, detail))
            self.q.put(("host_done", name, share))

        threading.Thread(target=work, daemon=True).start()

    def _on_share(self):
        if self.host_running:
            return
        if not is_admin():
            self._show_host_banner("err", "需要管理员权限",
                                   "请右键本软件，选择「以管理员身份运行」后重试。")
            return
        name = self.printer_var.get()
        share = self.share_var.get().strip()
        names = [p.get("Name") for p in self.printers]
        if not name or name.startswith("（") or name not in names:
            self._show_host_banner("err", "还没选打印机", "请先在上方下拉框里选择要共享的打印机。")
            return
        if not share or re.search(r'[\\/\[\]:;|=,+\*\?"<>]', share) or " " in share:
            self._show_host_banner("err", "共享名格式不对",
                                   "只能用英文、数字和 - _ .，不能有空格或特殊符号。")
            return
        self._reset_steps()
        self._hide_host_banner()
        self._start_host_job(name, share, list(range(self.step_applicable)))

    def _retry_host(self):
        if self.host_running or not self.host_failed:
            return
        idxs = [i for i in self.host_failed if i < self.step_applicable]
        if not idxs:
            return
        self._start_host_job(self._host_name, self._host_share, idxs)

    def _update_summary(self, running=False):
        ok_n = sum(1 for r in self.steps[:self.step_applicable] if r.state == "ok")
        fail_n = sum(1 for r in self.steps[:self.step_applicable] if r.state == "fail")
        total = self.step_applicable
        if running:
            self.lbl_summary.configure(text="正在处理… %d / %d" % (ok_n + fail_n, total), fg=C_MUTED)
        elif fail_n:
            self.lbl_summary.configure(text="%d / %d 通过，%d 项未通过" % (ok_n, total, fail_n), fg=C_BAD)
        else:
            self.lbl_summary.configure(text="%d / %d 全部通过" % (ok_n, total), fg=C_OK)

    # ---------- 客户端页 ----------
    def _build_client(self, parent):
        F = self.F
        tb = tk.Frame(parent, bg=C_SURFACE)
        tb.pack(fill="x")
        self.btn_scan = RoundedButton(tb, "扫描局域网共享打印机", self._on_scan, kind="primary",
                                      height=36, padx=16, F=F)
        self.btn_scan.pack(side="left")
        self.lbl_scan = tk.Label(tb, text="尚未扫描", bg=C_SURFACE, fg=C_TEXT, font=(F, -13))
        self.lbl_scan.pack(side="left", padx=(12, 0))
        self.pb_box = tk.Frame(tb, width=110, height=14, bg=C_SURFACE)
        self.pb_box.pack(side="right")
        self.pb_box.pack_propagate(False)
        self.pb = ttk.Progressbar(self.pb_box, mode="indeterminate",
                                  style="Thin.Horizontal.TProgressbar")
        self.pb.pack_propagate(False)

        self.client_body = tk.Frame(parent, bg=C_SURFACE, height=222)
        self.client_body.pack(fill="x", pady=(12, 0))
        self.client_body.pack_propagate(False)
        self.list_view = tk.Frame(self.client_body, bg="#FFFFFF", highlightthickness=1,
                                  highlightbackground=C_LINE)
        self.plist = PrinterList(self.list_view, F, on_select=self._on_row_select,
                                 on_connect=self._on_row_connect)
        self.plist.pack(fill="both", expand=True)
        self.state_view = tk.Frame(self.client_body, bg="#FFFFFF", highlightthickness=1,
                                   highlightbackground=C_LINE)
        self.list_view.pack(fill="both", expand=True)
        self._client_state = "empty"
        self._show_client_state("empty")

        self.client_banner_slot = tk.Frame(parent, bg=C_SURFACE)
        self.client_banner_slot.pack(fill="x")
        self.client_banner = Banner(self.client_banner_slot, F)

        ft = tk.Frame(parent, bg=C_SOFT, highlightthickness=1, highlightbackground=C_LINE)
        ft.pack(fill="x", pady=(10, 0))
        fin = tk.Frame(ft, bg=C_SOFT)
        fin.pack(fill="x", padx=14, pady=10)
        self.lbl_foot = tk.Label(fin, text="选中一台后点右下角「连接这台打印机」，也可以直接双击。首次连接约 10–30 秒。",
                                 bg=C_SOFT, fg=C_MUTED, font=(F, -12), justify="left", anchor="w")
        self.lbl_foot.pack(side="left", fill="x", expand=True)
        self.btn_connect = RoundedButton(fin, "连接这台打印机", self._on_connect_selected,
                                         kind="primary", height=40, padx=22,
                                         font=(F, -14, "bold"), F=F)
        self.btn_connect.pack(side="right")
        self.btn_connect.set_enabled(False)

        self.manual_slot = tk.Frame(parent, bg=C_SURFACE)
        self.manual_slot.pack(fill="x")
        self.manual_link = tk.Label(self.manual_slot, text="找不到？手动输入地址连接 ▸", bg=C_SURFACE,
                                    fg=C_PRIMARY_D, font=(F, -13, "bold"), cursor="hand2")
        self.manual_link.pack(anchor="w", pady=(8, 0))
        self.manual_link.bind("<Button-1>", lambda e: self._toggle_manual())
        self.manual_box = tk.Frame(self.manual_slot, bg=C_SURFACE)
        mb_in = tk.Frame(self.manual_box, bg=C_SURFACE)
        mb_in.pack(fill="x", pady=(8, 0))
        self.manual_var = tk.StringVar()
        self.ent_manual = tk.Entry(mb_in, textvariable=self.manual_var, width=36,
                                   font=(F, -13), relief="flat", bd=0, bg="#FFFFFF", fg=C_MUTED,
                                   insertbackground=C_INK, highlightthickness=1,
                                   highlightbackground=C_LINE2, highlightcolor=C_PRIMARY)
        self.ent_manual.pack(side="left", ipady=8)
        self._manual_placeholder = True
        self.manual_var.set("例如 \\\\192.168.1.100\\SharedPrinter")
        self.ent_manual.bind("<FocusIn>", self._manual_focus_in)
        self.ent_manual.bind("<FocusOut>", self._manual_focus_out)
        self.ent_manual.bind("<Return>", lambda e: self._on_manual_connect())
        self.btn_manual = RoundedButton(mb_in, "连接", self._on_manual_connect, kind="soft",
                                        height=36, padx=16, F=F)
        self.btn_manual.pack(side="left", padx=(8, 0))
        tk.Label(mb_in, text="填 \\\\电脑名\\共享名，或只填对方 IP", bg=C_SURFACE, fg=C_MUTED,
                 font=(F, -12)).pack(side="left", padx=(10, 0))

    def _manual_placeholder_text(self):
        return "例如 \\\\192.168.1.100\\SharedPrinter"

    def _manual_focus_in(self, e):
        if self._manual_placeholder:
            self._manual_placeholder = False
            self.manual_var.set("")
            self.ent_manual.configure(fg=C_INK)

    def _manual_focus_out(self, e):
        if not self.manual_var.get().strip():
            self._manual_placeholder = True
            self.ent_manual.configure(fg=C_MUTED)
            self.manual_var.set(self._manual_placeholder_text())

    def _toggle_manual(self, force_open=None):
        opening = (not self.manual_box.winfo_manager()) if force_open is None else force_open
        if opening:
            self._hide_client_banner()
            self.manual_slot.pack_propagate(True)
            self.manual_box.pack(fill="x", pady=(0, 0))
            self.manual_link.configure(text="找不到？手动输入地址连接 ▾")
            self.ent_manual.focus_set()
        else:
            self.manual_box.pack_forget()
            self.manual_link.configure(text="找不到？手动输入地址连接 ▸")

    def _show_client_state(self, kind):
        self._client_state = kind
        for w in self.state_view.winfo_children():
            w.destroy()
        if self.list_view.winfo_manager():
            self.list_view.pack_forget()
        if not self.state_view.winfo_manager():
            self.state_view.pack(fill="both", expand=True)
        F = self.F
        wrap = tk.Frame(self.state_view, bg="#FFFFFF")
        wrap.place(relx=0.5, rely=0.5, anchor="center")
        if kind == "empty":
            ic = tk.Canvas(wrap, width=40, height=40, bg="#FFFFFF", highlightthickness=0)
            ic.pack()
            _round_box(ic, 0, 0, 39, 39, 12, C_PRIMARY_50, C_PRIMARY_100, 1)
            _draw_printer(ic, 10, 10, 20, C_PRIMARY, 1.8)
            tk.Label(wrap, text="还没扫描", bg="#FFFFFF", fg=C_INK,
                     font=(F, -13, "bold")).pack(pady=(8, 0))
            tk.Label(wrap, text="点上方「扫描局域网共享打印机」，\n本网段已共享的打印机会列在这里。",
                     bg="#FFFFFF", fg=C_MUTED, font=(F, -12), justify="center").pack(pady=(2, 0))
        elif kind == "scanning":
            tk.Label(wrap, text="正在扫描…", bg="#FFFFFF", fg=C_INK,
                     font=(F, -13, "bold")).pack()
            tk.Label(wrap, text="正在探测本网段有共享端口的电脑，通常 10–30 秒，请稍候。",
                     bg="#FFFFFF", fg=C_MUTED, font=(F, -12)).pack(pady=(4, 0))
        elif kind == "none":
            tk.Label(wrap, text="没找到共享打印机", bg="#FFFFFF", fg=C_INK,
                     font=(F, -13, "bold")).pack()
            tips = tk.Frame(wrap, bg="#FFFFFF")
            tips.pack(pady=(6, 0))
            for t in ("对方的电脑开着机、没休眠", "对方已经点过「一键开启共享」", "两台电脑在同一网段（同一 Wi-Fi）"):
                row = tk.Frame(tips, bg="#FFFFFF")
                row.pack(anchor="w")
                tk.Label(row, text="•", bg="#FFFFFF", fg=C_MUTED, font=(F, -12)).pack(side="left")
                tk.Label(row, text=t, bg="#FFFFFF", fg=C_TEXT, font=(F, -12)).pack(side="left", padx=(6, 0))
            lb = tk.Label(wrap, text="手动输入地址连接 →", bg="#FFFFFF", fg=C_PRIMARY_D,
                          font=(F, -12, "bold"), cursor="hand2")
            lb.pack(pady=(8, 0))
            lb.bind("<Button-1>", lambda e: self._toggle_manual(True))

    def _show_list_view(self):
        if self.state_view.winfo_manager():
            self.state_view.pack_forget()
        if not self.list_view.winfo_manager():
            self.list_view.pack(fill="both", expand=True)

    def _show_client_banner(self, kind, title, body="", detail=None,
                            action_text=None, action_cmd=None):
        self.client_banner.show(kind, title, body, detail=detail,
                                action_text=action_text, action_cmd=action_cmd)
        self.client_banner_slot.pack_propagate(True)
        if not self.client_banner.winfo_manager():
            self.client_banner.pack(fill="x", pady=(10, 0))

    def _hide_client_banner(self):
        if self.client_banner.winfo_manager():
            self.client_banner.pack_forget()
        self.client_banner_slot.pack_propagate(False)
        self.client_banner_slot.configure(height=1)

    def _is_connected(self, path):
        p = (path or "").lower()
        return p in self.connected or p in self.installed_paths

    def _is_local_host(self, host):
        """扫描到 / 手动输入的地址是不是本机（本机共享出去的打印机不用再连）。"""
        h = (host or "").strip().lstrip("\\").lower()
        if not h:
            return False
        return h in self.local_ip_set or h in self._local_hosts

    def _row(self, path):
        return self.scan_rows.get(path)

    def _set_footer_default(self):
        self.lbl_foot.configure(text="选中一台后点右下角「连接这台打印机」，也可以直接双击。首次连接约 10–30 秒。")
        self.btn_connect.set_kind("primary")
        self.btn_connect.set_enabled(False)
        self.btn_connect.set_text("连接这台打印机")

    def _show_local_footer(self):
        self.lbl_foot.configure(
            text="这台打印机就是本机共享的，已经装在本机，不用再连接；请到同事的电脑上操作。")
        self.btn_connect.set_kind("ghost")
        self.btn_connect.set_enabled(False)
        self.btn_connect.set_text("本机共享，无需连接")

    def _on_row_select(self, path):
        if self.connecting:
            return
        row = self._row(path)
        if not row:
            self._set_footer_default()
            return
        if self._is_local_host(row["host"]):
            self._show_local_footer()
            return
        if self._is_connected(path):
            self.lbl_foot.configure(text="这台打印机已经连接过了，直接打印时在对话框里选它就行。")
            self.btn_connect.set_kind("done")
            self.btn_connect.set_enabled(False)
            self.btn_connect.set_text("已连接 ✓")
        else:
            self.lbl_foot.configure(
                text="已选：%s · 首次连接约 10–30 秒，弹出「安装驱动程序」时点「安装」。" % row["share"])
            self.btn_connect.set_kind("primary")
            self.btn_connect.set_enabled(True)
            self.btn_connect.set_text("连接这台打印机")

    def _on_row_connect(self, path):
        if self.connecting:
            return
        self._connect(path)

    def _on_connect_selected(self):
        if self.connecting:
            return
        path = self.plist.selected
        if not path:
            return
        self._connect(path)

    def _add_row(self, share, host, path):
        if path in self.scan_rows:
            if self._is_connected(path):
                self.plist.set_status(path, True)
            return
        self.scan_rows[path] = {"share": share, "host": host, "path": path}
        self.plist.add(share, host, path, self._is_connected(path))

    def _ensure_row(self, path):
        if path in self.scan_rows:
            return
        raw = path.lstrip("\\")
        parts = raw.split("\\", 1)
        if len(parts) != 2:
            return
        if self._client_state != "list" or not self.list_view.winfo_manager():
            self.plist.clear()
            self.scan_rows = {}
            self._show_list_view()
            self._client_state = "list"
        self._add_row(parts[1], parts[0], path)

    def _on_scan(self):
        if self.scanning:
            return
        self.scanning = True
        self._hide_client_banner()
        self.btn_scan.set_enabled(False)
        self.btn_scan.set_text("扫描中…")
        self.plist.clear()
        self.scan_rows = {}
        self._set_footer_default()
        self._show_client_state("scanning")
        self.lbl_scan.configure(text="正在扫描本网段…")
        self.pb.pack(fill="x", pady=5)
        self.pb.start(12)

        def work():
            try:
                nets = get_local_networks()
                usable, skipped = [], []
                for n in nets:
                    if n.num_addresses <= 2048:
                        usable.append(n)
                    else:
                        skipped.append(str(n))
                if not usable:
                    self.q.put(("scan_msg", "没有找到可扫描的局域网网段（检查是否连上网线/WiFi）"))
                    self.q.put(("scan_done", []))
                    return
                ips = []
                for n in usable:
                    ips += [str(h) for h in n.hosts()]
                total = len(ips)
                self.q.put(("scan_msg", "扫描 %s（%d 个地址）…" % ("、".join(str(n) for n in usable), total)))
                alive = []
                done = 0
                with ThreadPoolExecutor(max_workers=256) as ex:
                    futs = [ex.submit(_probe445, ip) for ip in ips]
                    for fut in as_completed(futs):
                        done += 1
                        r = fut.result()
                        if r:
                            alive.append(r)
                        if done % 16 == 0 or done == total:
                            self.q.put(("scan_msg", "已扫描 %d/%d，发现 %d 台有共享端口的电脑…" % (done, total, len(alive))))
                self.q.put(("scan_msg", "读取 %d 台电脑的共享打印机…" % len(alive)))
                rows = []
                if alive:
                    with ThreadPoolExecutor(max_workers=16) as ex2:
                        futs = {ex2.submit(_list_remote_printers, ip): ip for ip in alive}
                        for fut in as_completed(futs):
                            ip = futs[fut]
                            try:
                                shares = fut.result()
                            except Exception:
                                shares = []
                            for s in shares:
                                rows.append({"share": s, "host": ip, "path": "\\\\%s\\%s" % (ip, s)})
                rows.sort(key=lambda r: (r["host"], r["share"]))
                if skipped:
                    self.q.put(("scan_msg", "已跳过过大的网段：%s（可改用手动连接）" % "、".join(skipped)))
                self.q.put(("scan_done", rows))
            except Exception as e:
                self.q.put(("scan_msg", "扫描出错：%s" % e))
                self.q.put(("scan_done", []))

        threading.Thread(target=work, daemon=True).start()

    def _connect(self, path):
        if self.connecting:
            return
        raw = (path or "").strip().lstrip("\\")
        host = raw.split("\\", 1)[0] if "\\" in raw else raw
        if host and self._is_local_host(host):
            if path in self.scan_rows:
                self.plist.select(path, notify=False)
                self._on_row_select(path)
            else:
                self._show_local_footer()
            self._show_client_banner(
                "info", "这台打印机是本机共享的，不用连接",
                "它已经装在这台电脑上了，打印时直接选它就行。要让同事连它，请到同事的电脑上打开本软件，"
                "选「这台电脑要用打印机」后再扫描连接。")
            return
        if self._is_connected(path):
            self._show_client_banner("ok", "已经连接过了", "这台打印机已在本机，打印时直接选它就行。")
            return
        row = self._row(path)
        if row is not None:
            self.plist.select(path, notify=False)
        self.connecting = True
        self._conn_log = []
        self.plist.set_locked(True)
        self.btn_connect.set_kind("primary")
        self.btn_connect.set_enabled(False)
        self.btn_connect.set_text("正在连接…")
        name = row["share"] if row else path
        self.lbl_foot.configure(text="正在连接 %s … 约 10–30 秒，弹出「安装驱动程序」请点「安装」。" % name)
        self._show_client_banner(
            "info", "正在连接 %s" % name,
            "首次连接需要安装驱动，约 10–30 秒；如系统弹出「安装驱动程序」提示，请点「安装」。")

        def work():
            ok, msg = self._do_connect(path)
            self.q.put(("connected", path, ok, msg))

        threading.Thread(target=work, daemon=True).start()

    def _do_connect(self, path):
        full = path.strip()
        raw = full.lstrip("\\")
        parts = raw.split("\\", 1)
        if len(parts) != 2 or not parts[0] or not parts[1]:
            return False, "连接失败：地址格式不对，应为 \\\\电脑名\\共享名"
        full = "\\\\%s\\%s" % (parts[0], parts[1])

        if self.legacy:
            self.q.put(("client_log", "正在用 Win7 兼容方式连接（如弹出「安装驱动程序」提示，请点「安装」）…"))
            return connect_legacy(full)

        if not self.compat_ready:
            ok, detail = step_compat()
            self.compat_ready = bool(ok)
            self.q.put(("client_log", "兼容修复：%s" % detail))

        self.q.put(("client_log", "正在安装驱动并连接（10~30 秒）…"))
        rc, out, err = run_ps(
            "Add-Printer -ConnectionName %s | Out-Null; 'OK'" % psq(full), timeout=120)
        if rc == 0 and "OK" in out:
            return True, "连接成功！以后在打印对话框里直接选这台打印机就行。"
        low = (err + " " + out).lower()
        if "already exists" in low or "已存在" in (err + out):
            return True, "这台打印机已经连接过了，可以直接使用。"
        hint = hint_for(err + " " + out)
        if hint:
            return False, "连接失败：%s\n\n提示：%s" % (err or out or "未知错误", hint)
        return False, "连接失败：%s" % (err or out or "未知原因")

    def _parse_connect_error(self, text):
        raw = (text or "").replace("\r", "").strip()
        if raw.startswith("连接失败："):
            rest = raw[len("连接失败："):].strip()
            detail = rest
            body = ""
            if "\n\n" in rest:
                detail, body = rest.split("\n\n", 1)
                detail = detail.strip()
                body = body.strip()
                if body.startswith("提示："):
                    body = body[len("提示："):].strip()
            if not body:
                body = "可能是对方电脑没开机、地址变了，或本机缺少这台打印机的驱动。可以展开「查看详情」，或点「再试一次」。"
            return "连接没有成功", body, detail
        return "连接没有成功", raw or "未知原因", ""

    # ---------- 手动连接 ----------
    def _on_manual_connect(self):
        if self.connecting:
            return
        if self._manual_placeholder:
            return
        t = self.manual_var.get().strip()
        if not t:
            return
        raw = t.replace("/", "\\").strip().lstrip("\\").rstrip("\\")
        if not raw:
            return
        self._hide_client_banner()
        if "\\" in raw:
            self._connect("\\\\" + raw)
            return
        host = raw
        if self._is_local_host(host):
            self._show_local_footer()
            self._show_client_banner(
                "info", "这是本机的地址，不用连接",
                "本机共享的打印机已经装在这台电脑上，打印时直接选它就行。"
                "要连同事的打印机，请填同事电脑的 IP 或 \\\\同事IP\\共享名。")
            return
        self.lbl_scan.configure(text="正在查询 \\\\%s 的共享打印机…" % host)

        def work():
            shares = _list_remote_printers(host)
            if not shares:
                self.q.put(("connect_info", "在 \\\\%s 上没查到共享打印机：确认对方已共享、开机，或者完整填写 \\\\IP\\共享名。" % host))
                return
            if len(shares) == 1:
                self.q.put(("manual_auto", "\\\\%s\\%s" % (host, shares[0])))
            else:
                self.q.put(("add_rows", [(s, host, "\\\\%s\\%s" % (host, s)) for s in shares]))

        threading.Thread(target=work, daemon=True).start()

    # ---------- 消息泵 ----------
    def _pump(self):
        try:
            if not self.root.winfo_exists():
                return
        except Exception:
            return
        try:
            while True:
                msg = self.q.get_nowait()
                self._handle(msg)
        except queue.Empty:
            pass
        try:
            self.root.after(60, self._pump)
        except Exception:
            pass

    def _handle(self, msg):
        kind = msg[0]
        if kind == "printers":
            items = msg[1]
            self.printers = items
            self.installed_paths = set(
                (p.get("Name") or "").lower() for p in items if (p.get("Name") or "").startswith("\\\\"))
            names = [p["Name"] for p in items]
            self.cb_printer.configure(values=names, state="readonly")
            self.btn_refresh.set_enabled(True)
            if not names:
                self.printer_var.set("（未找到本机打印机）")
                self.chip_state.set("未找到", "err")
                self.btn_share.set_enabled(False)
                self._reset_steps()
                self._update_addr_card()
                return
            self.btn_share.set_enabled(True)
            pick = None
            last = load_cfg().get("printer")
            if last:
                pick = next((p for p in items if p.get("Name") == last), None)
            if pick is None:
                pick = next((p for p in items if (p.get("PortName") or "").upper().startswith("USB")
                             and not p.get("Shared")), None)
            if pick is None:
                pick = next((p for p in items if (p.get("PortName") or "").upper().startswith("USB")), None)
            if pick is None:
                pick = items[0]
            self.printer_var.set(pick["Name"])
            self._on_printer_selected()

        elif kind == "local_addrs":
            self.local_addrs = msg[1] or []
            self.local_ip_set = set(a.get("IP") for a in self.local_addrs if a.get("IP"))
            self._local_hosts = set(self.local_ip_set)
            try:
                self._local_hosts.add(socket.gethostname().lower())
                cn = os.environ.get("COMPUTERNAME")
                if cn:
                    self._local_hosts.add(cn.lower())
            except Exception:
                pass
            if hasattr(self, "plist"):
                self.plist.set_local_ips(self.local_ip_set)
                if self.plist.selected:
                    self._on_row_select(self.plist.selected)
            self._update_addr_card()

        elif kind == "host_step_begin":
            idx = msg[1]
            if 0 <= idx < len(self.steps):
                self.steps[idx].set_state("run", "正在处理…")
            self._update_summary(running=True)

        elif kind == "host_step":
            idx, ok, detail = msg[1], msg[2], msg[3]
            if 0 <= idx < len(self.steps):
                self.steps[idx].set_state("ok" if ok else "fail", detail)
            if not ok:
                self.host_failed.append(idx)
            self._update_summary(running=True)
            if idx == 0 and ok:
                name = self._host_name
                share = self._host_share
                for p in self.printers:
                    if p.get("Name") == name:
                        p["Shared"] = True
                        p["ShareName"] = share
                cfg = load_cfg()
                cfg.update(printer=name, share=share)
                save_cfg(cfg)
                self.chip_state.set("已共享", "ok")
                self._update_addr_card()

        elif kind == "host_done":
            self.host_running = False
            self.btn_share.set_enabled(True)
            self.btn_share.set_text("一键开启共享")
            self.cb_printer.configure(state="readonly")
            self.btn_refresh.set_enabled(True)
            self._update_summary(running=False)
            self._addr_allowed = not bool(self.host_failed)
            self._update_addr_card()
            if self.host_failed:
                first = self.host_failed[0]
                row = self.steps[first]
                title = "有 %d 项没通过，同事可能连不上" % len(self.host_failed)
                body = "「%s」这一步没通过：%s" % (row.title, row.current_detail)
                self._show_host_banner("err", title, body,
                                       action_text="只重试失败的一步 ↻", action_cmd=self._retry_host)
            else:
                self._hide_host_banner()

        elif kind == "scan_msg":
            self.lbl_scan.configure(text=msg[1])

        elif kind == "scan_done":
            rows = msg[1]
            self.pb.stop()
            self.pb.pack_forget()
            self.scanning = False
            self.btn_scan.set_enabled(True)
            self.btn_scan.set_text("扫描局域网共享打印机")
            self.plist.clear()
            self.scan_rows = {}
            if rows:
                self._show_list_view()
                self._client_state = "list"
                for r in rows:
                    self._add_row(r["share"], r["host"], r["path"])
                self.lbl_scan.configure(text="发现 %d 台共享打印机" % len(rows))
                others = [r for r in rows if not self._is_local_host(r["host"])]
                pool = others or rows
                first = next((r["path"] for r in pool if not self._is_connected(r["path"])),
                             pool[0]["path"])
                self.plist.select(first)
                if not others:
                    self._show_client_banner(
                        "info", "只发现了本机共享的打印机",
                        "扫描到的是这台电脑共享出去的打印机，它已经装在本机，不用再连接。"
                        "请到同事的电脑上打开本软件，选「这台电脑要用打印机」后再扫描。")
            else:
                self._show_client_state("none")
                self._client_state = "none"
                self.lbl_scan.configure(text="没找到共享打印机")
                self._set_footer_default()

        elif kind == "client_log":
            self._conn_log.append(msg[1])

        elif kind == "connected":
            path, ok, text = msg[1], msg[2], msg[3]
            self.connecting = False
            self.plist.set_locked(False)
            if ok:
                self.connected.add(path.lower())
                self._ensure_row(path)
                self.plist.set_status(path, True)
                if self.plist.selected != path:
                    self.plist.select(path, notify=False)
                self._on_row_select(path)
                self._show_client_banner("ok", "连接成功",
                                         "这台打印机已经加到本机，以后打印时在对话框里直接选它就行。")
            else:
                title, body, detail = self._parse_connect_error(text)
                if self._conn_log:
                    join = "\n".join(self._conn_log)
                    detail = (detail + "\n\n" if detail else "") + "过程记录：\n" + join
                self._show_client_banner("err", title, body, detail=detail or None,
                                         action_text="再试一次 ↻", action_cmd=lambda: self._connect(path))
                if path in self.scan_rows:
                    if self.plist.selected == path:
                        self._on_row_select(path)
                    else:
                        self._set_footer_default()
                else:
                    self._set_footer_default()

        elif kind == "connect_info":
            self.lbl_scan.configure(text="查询完成")
            self._show_client_banner("err", "没查到共享打印机", msg[1])

        elif kind == "manual_auto":
            self._connect(msg[1])

        elif kind == "add_rows":
            self.plist.clear()
            self.scan_rows = {}
            self._show_list_view()
            self._client_state = "list"
            for share, host, path in msg[1]:
                self._add_row(share, host, path)
            n = len(msg[1])
            self.lbl_scan.configure(text="找到 %d 台共享打印机" % n)
            others = [x for x in msg[1] if not self._is_local_host(x[1])]
            self.plist.select((others or msg[1])[0][2])
            self._show_client_banner("info", "找到 %d 台共享打印机" % n,
                                     "在列表里选中要用的那台，然后点「连接这台打印机」。")


def main():
    if not is_admin():
        if elevate():
            return
    root = tk.Tk()
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
