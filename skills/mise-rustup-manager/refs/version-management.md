# 版本管理细节

本文件补充 mise + rustup 的版本选择、切换、升级、可复现与清理细节。

## 1. 全局默认与项目 pin

```bash
# 全局
mise use -g rust@stable
mise use -g rust@1.100          # 也可固定大版本

# 项目（写入 <项目>/mise.toml）
cd <项目>
mise use rust@1.99              # 解析并安装 1.99.x 最新补丁版
mise trust                      # 首次必须信任项目配置
```

```toml
# mise.toml
[tools]
rust = "1.99"
```

不信任配置时，mise 会拒绝读取并报 `Config files ... are not trusted`，`mise ls` 也会失败。

## 2. 切换与验证

mise 激活 shell 后，按当前目录配置设置 `RUSTUP_TOOLCHAIN`：

```bash
cd proj-a && rustc -V           # 1.99.x
cd proj-b && rustc -V           # 1.100.x
cd ~        && rustc -V         # 全局默认
```

查看状态：

```bash
mise ls rust                    # 命中的配置来源、是否 missing
rustup show active-toolchain    # 显示被 RUSTUP_TOOLCHAIN 覆盖
rustup toolchain list           # 已安装的全部工具链
```

未激活 mise 的环境（脚本、CI、IDE 任务）使用：

```bash
mise exec -- cargo build
mise x -- cargo run
```

不要在非激活环境直接依赖 `cargo` 的版本，否则会落到 rustup 默认工具链。

## 3. 版本写法与升级语义

| 写法 | 含义 | `mise upgrade rust` 行为 |
|---|---|---|
| `"1.99"` | 1.99 系列 | 只在 1.99.x 内移动；跨系列提示不匹配 |
| `"1.99.0"` | 精确版本 | 不移动 |
| `"stable"` / `"beta"` | 通道 | 原地更新到通道最新 |
| `"nightly"` | 解析为具体日期版本 | 需 `mise upgrade --bump rust` 前进 |

跨系列升级会改写配置：

```bash
mise upgrade --bump rust        # 例如 "1.99" → "1.100"，并安装 1.100.x
```

仅升级当前系列补丁：

```bash
mise upgrade rust
mise outdated                   # 查看是否有超出范围的新版本
```

降级或换系列：

```bash
mise use rust@1.98
```

因为 `--bump` 会修改 `mise.toml`，执行前应确认工作区干净或已提交。

## 4. lockfile（可复现）

`mise use` 默认不生成 `mise.lock`。需要精确锁定（尤其 nightly 的日期版本）时：

```bash
mise lock
```

生成内容示例：

```toml
lockfile_version = 5

[[tools.rust]]
version = "1.99.1"
backend = "core:rust"
specifiers = ["1.99"]
```

将 `mise.lock` 提交到仓库；CI 执行 `mise install` 时会按 lock 安装。

## 5. 与 rust-toolchain.toml 共存

mise 设置的 `RUSTUP_TOOLCHAIN` 优先级高于 `rust-toolchain.toml`。如果全局是 `rust@stable`，进入带有：

```toml
# rust-toolchain.toml
[toolchain]
channel = "1.99"
```

的目录，实际仍会使用 stable。

让 mise 读取该文件：

```bash
mise settings add idiomatic_version_file_enable_tools rust --local
mise trust
mise install
```

启用后，mise 会读取 `channel`、`profile`、`components`、`targets`，`mise ls` 会显示来源为 `rust-toolchain.toml`。

规则：

- 同一项目不要在 `mise.toml` 和 `rust-toolchain.toml` 中重复写版本。
- 希望 rustup 独立管理时，不在该项目目录放 mise 的 rust 配置，也不要依赖全局 rust pin 覆盖。

## 6. 组件与 target（按工具链隔离）

```bash
rustup component add clippy --toolchain 1.99.1
rustup component add rust-src --toolchain 1.99.1
rustup target add x86_64-pc-windows-gnu --toolchain 1.99.1
rustup component list --installed --toolchain 1.99.1
```

组件不会跨工具链共享：给 1.99.1 安装 `rust-src` 后，stable 的已安装组件列表不会出现该项。

`rustup default` / `rustup override` 在 mise 激活的 shell 中会被 `RUSTUP_TOOLCHAIN` 覆盖，不要用它们做项目级切换。

## 7. 磁盘占用与清理

```bash
du -sh ~/.rustup/toolchains/*       # 每套默认 profile 约 1.1 GB
rustup toolchain uninstall 1.98.0   # 删除不再使用的版本
```

若 `mise.toml` 仍 pin 该版本，下次 `mise install` 会重新下载。

## 8. CI 示例

```yaml
- uses: jdx/mise-action@v2          # 读取 mise.toml / mise.lock 并安装
- run: mise exec -- cargo test
```

手动方式：

```bash
mise install
mise exec -- cargo build --release
```

## 9. 命令速查

```bash
# 安装 / 全局
mise use -g rust@stable
mise install

# 项目
mise use rust@1.99
mise trust
mise ls rust
mise exec -- rustc -V

# 升级
mise upgrade rust
mise upgrade --bump rust
mise outdated

# lockfile
mise lock

# rustup
rustup toolchain list
rustup component add clippy --toolchain 1.99.1
rustup target add <triple> --toolchain 1.99.1
rustup toolchain uninstall 1.98.0
```
