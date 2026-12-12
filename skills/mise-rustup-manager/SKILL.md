---
name: mise-rustup-manager
description: 用 mise + rustup 安装并统一管理 Rust 工具链，覆盖 Windows MSVC 构建依赖、PATH/LIB/INCLUDE 配置、Git Bash link.exe 冲突、项目级版本 pin、目录自动切换、upgrade/--bump 语义、rust-toolchain.toml 共存、组件隔离与 CI。当用户提到 mise 管理 Rust、多版本 Rust、rustup 工具链、Rust 安装、rust-toolchain.toml、MSVC Build Tools 或 link.exe 链接报错时使用。
---

# mise-rustup-manager

用 mise 作为入口、rustup 作为底座的 Rust 工具链管理方案。适用于需要在一台机器上并存多个 Rust 版本、按项目自动切换、并保持 node/pnpm 等工具统一用 mise 管理的场景。

## 何时使用

满足任一条件时使用本技能：

- 需要用 mise 安装或管理 Rust，而不是单独手工装 rustup。
- 一台机器上有多个项目，各自要求不同 Rust 版本。
- 需要让 `rust-toolchain.toml` 与 mise 的版本选择共存。
- Windows 上出现 MSVC / `link.exe` 相关链接错误。
- 需要为 CI 固定 Rust 版本。

## 不适用

- 只需要在单台机器装一个 Rust、不打算管理多版本：直接 `winget install Rustlang.Rustup` 或 `rustup-init` 即可，本技能的抽象层是多余的。
- 项目已完整使用 rustup 的 `rust-toolchain.toml` 且不需要 mise 统一管理：让 rustup 独立负责，避免两套机制叠加。

## 核心模型

```
全局默认   %USERPROFILE%\.config\mise\config.toml   rust@stable
项目级     <项目>/mise.toml  或  <项目>/rust-toolchain.toml
物理层     %USERPROFILE%\.rustup\toolchains\        每个版本一套，共享存放
```

必须理解的三个事实：

1. mise 的 rust 后端封装 rustup：首次安装会下载 `rustup-init`，之后用环境变量 `RUSTUP_TOOLCHAIN` 选择工具链。
2. `cargo` / `rustc` 来自 `%USERPROFILE%\.cargo\bin` 下的 rustup shim，该目录必须在 PATH 中。
3. `RUSTUP_TOOLCHAIN` 的优先级高于 `rust-toolchain.toml`。mise 激活时会设置它，因此项目文件可能被全局 pin 覆盖。

## 执行流程

### 1. 检查前置

```bash
mise --version
rustup --version          # 未安装属正常，第 2 步会装
rustc -V 2>/dev/null      # 若已存在，记录版本避免冲突
```

若机器上已有非 mise 安装的 rustup，先确认其来源与 PATH，避免两套入口并存。

### 2. 安装 Rust（全局默认）

```bash
mise use -g rust@stable
```

此命令会：

- 下载并安装 rustup 到 `%USERPROFILE%\.rustup`，shim 到 `%USERPROFILE%\.cargo\bin`；
- 安装 `stable-<host>` 工具链；
- 在全局配置写入 `rust = "stable"`。

然后确保 cargo shim 目录在 PATH 中：

```powershell
$p = [Environment]::GetEnvironmentVariable('Path', 'User')
if ($p -notlike '*\.cargo\bin*') {
  [Environment]::SetEnvironmentVariable('Path', $p.TrimEnd(';') + ';' + "$env:USERPROFILE\.cargo\bin", 'User')
}
```

### 3. Windows：安装 MSVC 构建工具

msvc target 需要 `link.exe` 与 Windows SDK 导入库。必须由管理员执行：

```cmd
winget install --id Microsoft.VisualStudio.2022.BuildTools --exact ^
  --accept-package-agreements --accept-source-agreements ^
  --override "--quiet --wait --norestart --add Microsoft.VisualStudio.Workload.VCTools --includeRecommended"
```

安装量约 2–4 GB。`--quiet` 下 winget 只显示转圈符，可用 `%TEMP%\dd_setup_*.log` 观察进度。

随后用用户级脚本写入 PATH/LIB/INCLUDE，并处理 Git Bash 的 `link.exe` 冲突。完整脚本与说明见：

`refs/windows-msvc-setup.md`

macOS / Linux 不需要本节，直接跳过。

### 4. shell 激活

Git Bash：在 `%USERPROFILE%\.bashrc` 加入

```bash
eval "$(mise activate bash)"
```

PowerShell（可选）：在 `$PROFILE` 加入

```powershell
(&mise activate pwsh) | Out-String | Invoke-Expression
```

环境变量或 shell 配置变更后，已打开的终端与 IDE 不会自动生效，必须新开终端或重启 IDE。

### 5. 验证

```bash
rustc -V
cargo -V
rustup show active-toolchain        # stable-<host>
which link                          # Windows：应指向 Visual Studio 的 link.exe
```

做一次真实链接（Git Bash）：

```bash
mkdir -p /tmp/hello && cd /tmp/hello
printf 'fn main(){println!("hello");}\n' > main.rs
rustc main.rs -o hello.exe && "$PWD/hello.exe"
```

## 多版本管理

### 项目级 pin

```bash
cd <项目>
mise use rust@1.99        # 写入 mise.toml，安装 1.99.x 最新版
mise trust                # 首次使用项目配置必须信任
```

```toml
# mise.toml
[tools]
rust = "1.99"
```

进入目录自动切换，离开回到全局默认。验证：

```bash
mise ls rust
mise exec -- rustc -V
rustup toolchain list
```

非激活环境（脚本、CI、任务调度）一律使用：

```bash
mise exec -- cargo build
mise x -- cargo run
```

### 升级语义

| 写法 | 行为 |
|---|---|
| `"1.99"` | 只在 1.99.x 内升级；跨系列需 `--bump` |
| `"1.99.0"` | 精确固定，不移动 |
| `"stable"` / `"beta"` | 通道原地更新 |
| `"nightly"` | 解析为日期版本，前进用 `mise upgrade --bump rust` |

`mise upgrade --bump rust` 会**改写** `mise.toml` 中的版本，升级前先提交或备份配置。

### 与 rust-toolchain.toml 共存

若项目已有 `rust-toolchain.toml`，mise 默认的全局 `RUSTUP_TOOLCHAIN` 会覆盖它。必须让 mise 读取该文件：

```bash
mise settings add idiomatic_version_file_enable_tools rust --local
mise trust
mise install
```

不要在 `mise.toml` 与 `rust-toolchain.toml` 中重复声明版本。

### 组件与 target

组件按工具链隔离，使用 rustup 指定版本：

```bash
rustup component add clippy --toolchain 1.99.1
rustup target add x86_64-pc-windows-gnu --toolchain 1.99.1
```

## 决策表

| 情况 | 做法 |
|---|---|
| 新项目，自管配置 | `mise.toml` 中 pin 版本 |
| 已有 `rust-toolchain.toml` | 启用 idiomatic 支持，尊重文件 |
| 只在个人全局环境使用、不随项目共享 | `mise use -g` 全局 pin |
| 需要精确复现/nightly | `mise lock` 并提交 `mise.lock` |
| IDE 未按项目切换 | 重启 IDE，或在 IDE 终端用 `mise exec --` |
| 想临时绕过 mise | `mise deactivate` 后按 rustup 默认行为 |

## 常见错误

| 现象 | 原因 | 处理 |
|---|---|---|
| `link: extra operand ...rcgu.o` | Git Bash 的 `/usr/bin/link` 抢先 | 按 `refs/windows-msvc-setup.md` 前置 MSVC 目录 |
| `rustup could not choose a version of rustc` | 无默认工具链或 mise 未激活 | `rustup default stable`，或用 `mise exec --` |
| `Config files ... are not trusted` | 项目配置未信任 | `mise trust` |
| `rust-toolchain.toml` 不生效 | 全局 `RUSTUP_TOOLCHAIN` 覆盖 | 启用 idiomatic 支持 |
| `mise ls` 显示 `(missing)` | 版本未安装 | `mise install` |
| 新终端仍用旧版本 | 环境未重载 | 新开终端、重启 IDE 或注销 |
| 下载极慢 | 代理节点对 `static.rust-lang.org` / `win.rustup.rs` 慢 | 域名设直连或换节点 |

## 检查清单

- [ ] `mise --version` 正常。
- [ ] `rustc -V` 与 `cargo -V` 可用。
- [ ] `%USERPROFILE%\.cargo\bin` 在 PATH 中。
- [ ] Windows：`which link` 指向 MSVC，hello world 能链接运行。
- [ ] 项目内 `mise ls rust` 命中预期版本。
- [ ] `mise exec -- rustc -V` 与激活 shell 结果一致。
- [ ] 多项目目录间切换时版本随之变化。
- [ ] 使用 `rust-toolchain.toml` 的项目已验证读取生效。

## 参考

- `refs/windows-msvc-setup.md` —— MSVC 安装、用户级环境变量脚本、Git Bash `link.exe` 冲突处理、VS 升级后的刷新。
- `refs/version-management.md` —— 版本 pin/切换/升级细节、lockfile、组件隔离、清理、CI 示例与命令速查。
