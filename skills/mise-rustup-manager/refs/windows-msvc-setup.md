# Windows：MSVC 与 Rust 链接环境

Rust 的 `x86_64-pc-windows-msvc` target 需要 MSVC 的 `link.exe` 和 Windows SDK 导入库。仅安装 Rust 本体无法编译可执行文件，链接阶段会失败。

## 1. 安装 VS Build Tools（需要管理员）

```cmd
winget install --id Microsoft.VisualStudio.2022.BuildTools --exact ^
  --accept-package-agreements --accept-source-agreements ^
  --override "--quiet --wait --norestart --add Microsoft.VisualStudio.Workload.VCTools --includeRecommended"
```

- 安装量约 2–4 GB，网络慢时耗时较长。
- `--quiet` 不输出进度，winget 只显示转圈符；可查看 `%TEMP%\dd_setup_*.log` 与缓存目录
  `C:\ProgramData\Microsoft\VisualStudio\Packages` 的大小判断进度。
- 也可以手动下载 `vs_BuildTools.exe`，在管理员终端用相同参数运行。

确认安装：

```powershell
& "${env:ProgramFiles(x86)}\Microsoft Visual Studio\Installer\vswhere.exe" `
  -latest -products * -requires Microsoft.VisualStudio.Component.VC.Tools.x86.x64 `
  -property installationPath
```

## 2. 写入用户级 PATH / LIB / INCLUDE

在**普通 PowerShell**（非管理员）运行下面的脚本。它是幂等的，VS 升级后重跑即可刷新版本目录。

```powershell
# setup-msvc-env.ps1
$ErrorActionPreference = 'Stop'

$vswhere = "${env:ProgramFiles(x86)}\Microsoft Visual Studio\Installer\vswhere.exe"
$vs = & $vswhere -latest -products * -requires Microsoft.VisualStudio.Component.VC.Tools.x86.x64 -property installationPath
if (-not $vs) { throw 'Visual Studio / Build Tools with C++ toolset not found' }

$msvc = (Get-ChildItem "$vs\VC\Tools\MSVC" -Directory | Sort-Object Name -Descending | Select-Object -First 1).FullName
$sdkRoot = "${env:ProgramFiles(x86)}\Windows Kits\10"
$sdkVer = (Get-ChildItem "$sdkRoot\Lib" -Directory | Sort-Object Name -Descending | Select-Object -First 1).Name
$sdkLib = "$sdkRoot\Lib\$sdkVer"

$msvcBin = "$msvc\bin\Hostx64\x64"
$sdkBin = "$sdkRoot\bin\$sdkVer\x64"

# PATH：MSVC/SDK 放最前，确保早于 Git 的 /usr/bin（coreutils link.exe）
$p = [Environment]::GetEnvironmentVariable('Path', 'User')
$rest = ($p -split ';' | Where-Object { $_ -ne '' -and $_ -ne $msvcBin -and $_ -ne $sdkBin })
[Environment]::SetEnvironmentVariable('Path', (@($msvcBin, $sdkBin) + $rest) -join ';', 'User')

[Environment]::SetEnvironmentVariable('LIB', (@(
    "$msvc\lib\x64",
    "$sdkLib\ucrt\x64",
    "$sdkLib\um\x64"
) -join ';'), 'User')

[Environment]::SetEnvironmentVariable('INCLUDE', (@(
    "$msvc\include",
    "$vs\VC\Auxiliary\VS\include",
    "$sdkLib\ucrt",
    "$sdkLib\um",
    "$sdkLib\shared",
    "$sdkLib\winrt",
    "$sdkLib\cppwinrt"
) -join ';'), 'User')

"MSVC = $msvc"
"SDK  = $sdkVer"
"User PATH/LIB/INCLUDE written. Open a new terminal to take effect."
```

说明：

- `link.exe` 通过 PATH 查找；`LIB` 供其定位 `kernel32.lib` 等系统库；`INCLUDE` 供 C 编译步骤使用。
- 脚本保持纯 ASCII，避免 Windows PowerShell 5.1 按 ANSI 解析 UTF-8 文件导致语法错误。
- 环境变量写入用户作用域，不需要管理员；新终端 / 重启 IDE 后生效。

同时确保 cargo shim 目录在 PATH 中：

```powershell
$p = [Environment]::GetEnvironmentVariable('Path', 'User')
if ($p -notlike '*\.cargo\bin*') {
  [Environment]::SetEnvironmentVariable('Path', $p.TrimEnd(';') + ';' + "$env:USERPROFILE\.cargo\bin", 'User')
}
```

## 3. Git Bash 的 link.exe 冲突

Git for Windows 自带 coreutils 的 `/usr/bin/link.exe`，与 MSVC 的 `link.exe` 同名。在 Git Bash 中编译时常见报错：

```text
error: linking with `link.exe` failed
= note: link: extra operand 'xxx.rcgu.o'
       Try 'link --help' for more information.
```

根因是 PATH 中 `/usr/bin` 排在 MSVC 目录之前。必须在 `%USERPROFILE%\.bashrc` 中把 MSVC/SDK 目录前置，并导出 `LIB` / `INCLUDE` 兜底：

```bash
# mise
eval "$(mise activate bash)"

# MSVC (VS 2022 Build Tools) — required by Rust's msvc target.
# 必须位于 /usr/bin 之前，否则 Git 的 coreutils `link` 会遮蔽 MSVC 的 link.exe
_MSVC_BIN="/c/Program Files (x86)/Microsoft Visual Studio/2022/BuildTools/VC/Tools/MSVC/<msvc-version>/bin/Hostx64/x64"
_SDK_BIN="/c/Program Files (x86)/Windows Kits/10/bin/<sdk-version>/x64"
_new_path=""
_old_ifs="$IFS"; IFS=":"
for _p in $PATH; do
  case "$_p" in
    "$_MSVC_BIN"|"$_SDK_BIN") ;;
    *) _new_path="${_new_path:+$_new_path:}$_p" ;;
  esac
done
IFS="$_old_ifs"
PATH="$_MSVC_BIN:$_SDK_BIN:$_new_path"
export PATH

export LIB="C:\\Program Files (x86)\\Microsoft Visual Studio\\2022\\BuildTools\\VC\\Tools\\MSVC\\<msvc-version>\\lib\\x64;C:\\Program Files (x86)\\Windows Kits\\10\\Lib\\<sdk-version>\\ucrt\\x64;C:\\Program Files (x86)\\Windows Kits\\10\\Lib\\<sdk-version>\\um\\x64"
export INCLUDE="C:\\Program Files (x86)\\Microsoft Visual Studio\\2022\\BuildTools\\VC\\Tools\\MSVC\\<msvc-version>\\include;C:\\Program Files (x86)\\Microsoft Visual Studio\\2022\\BuildTools\\VC\\Auxiliary\\VS\\include;C:\\Program Files (x86)\\Windows Kits\\10\\include\\<sdk-version>\\ucrt;C:\\Program Files (x86)\\Windows Kits\\10\\include\\<sdk-version>\\um;C:\\Program Files (x86)\\Windows Kits\\10\\include\\<sdk-version>\\shared;C:\\Program Files (x86)\\Windows Kits\\10\\include\\<sdk-version>\\winrt;C:\\Program Files (x86)\\Windows Kits\\10\\include\\<sdk-version>\\cppwinrt"
unset _MSVC_BIN _SDK_BIN _new_path _old_ifs _p
```

将 `<msvc-version>`、`<sdk-version>` 替换为实际值（例如 `14.44.35207`、`10.0.26100.0`）。这段逻辑先移除已存在的同名条目再前置，避免重复累积。

> 该段兜底 Windows 用户环境变量：即使当前终端继承的是旧环境，Git Bash 也能正确链接。

## 4. 验证

```bash
which link                  # 应输出 Visual Studio 目录下的 link，而非 /usr/bin/link
rustc main.rs -o hello.exe
"$PWD/hello.exe"
```

若 `which link` 仍指向 `/usr/bin/link`，说明 PATH 前置未生效：检查 `.bashrc` 是否被当前 shell 加载（Git Bash 的 `.bash_profile` 是否 source `.bashrc`），或新开终端重试。

## 5. VS Build Tools 升级后

升级会更换 MSVC 版本目录（如 `14.44.35207` → 更高版本）。此时 `PATH`、`LIB`、`INCLUDE` 与 `.bashrc` 中的旧路径会失效。处理：

1. 重跑 `setup-msvc-env.ps1`；
2. 按新版本号更新 `.bashrc` 中的 `<msvc-version>` / `<sdk-version>`；
3. 新开终端，用 `which link` 与 hello world 验证。
