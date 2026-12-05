# 进货单生成 Skill

把供应商确认的实发清单按品牌和采购／寄售拆成独立的 Excel 进货单。两份标准模板随仓库分发。业务规则见 [SKILL.md](skills/obd-delivery-note/SKILL.md)。

## 生成意向补货单

在 Codex 里提供货盘管理的飞书链接，让它按需求补货量生成意向补货单。也可以提供自己的补货明细。缺少进货价时从指定 ID 的历史进货单查价，按单据日期从新到旧取最近一次有进货价的记录；同日有不同进价或始终缺价时，列出待核实项。按品牌和合作模式拆分的 Excel 全部通过回读审核后，一起出现在新的批次目录。命令、字段和表 ID 见 [意向补货与补价](skills/obd-delivery-note/SKILL.md#意向补货与补价)。

## 从 Release 安装

在 macOS 上打开终端，执行下面的命令。安装和自动更新都可匿名访问 GitHub。已在 Codex 中使用同名 skill 的用户，先备份旧安装，将需要保留的配置复制到 `~/.config/obd-delivery-note/config.json`，再切换软链接。

```bash
(
  set -e
  DATA="$HOME/.local/share/obd-delivery-note"
  SKILL="$HOME/.agents/skills/obd-delivery-note"
  if [ -e "$SKILL" ] || [ -L "$SKILL" ] || [ -e "$DATA/current" ] || [ -L "$DATA/current" ]; then
    echo "发现已有安装，请先备份旧 skill 并处理原链接。"
    exit 1
  fi
  mkdir -p "$DATA" "$HOME/.agents/skills" "$HOME/.config/obd-delivery-note"
  STAGING="$(mktemp -d "$DATA/.install.XXXXXX")"
  trap 'rm -rf -- "$STAGING"' EXIT
  curl -fL https://github.com/WangDongQaQ/obd-delivery-note/releases/latest/download/obd-delivery-note.zip -o "$STAGING/skill.zip"
  python3 -m zipfile -e "$STAGING/skill.zip" "$STAGING/skill"
  chmod +x "$STAGING/skill/scripts/run.sh"
  TAG="$(cat "$STAGING/skill/VERSION")"
  mkdir -p "$DATA/releases"
  TARGET="$DATA/releases/$TAG"
  if [ ! -d "$TARGET" ]; then
    mv "$STAGING/skill" "$TARGET"
  fi
  python3 -m venv "$DATA/.venv"
  "$DATA/.venv/bin/python" -m pip install -r "$TARGET/requirements.txt"
  ln -s "$TARGET" "$DATA/current"
  ln -s "$DATA/current" "$SKILL"
)
```

以自己的飞书账号授权 `lark-cli`，确认有权读取补货表和货品清单，然后运行 `bash ~/.agents/skills/obd-delivery-note/scripts/run.sh doctor`。在 Codex 里用 `$obd-delivery-note` 调用。

正常运行时，以本机日期为准每天最多检查一次 GitHub 的最新正式 Release。检测到新版后会下载 ZIP、校验 SHA-256、验证运行依赖并启用新版。本次命令会直接使用新版。离线或更新失败时，当前版本继续运行。可在命令前设置 `OBD_DELIVERY_NOTE_NO_UPDATE=1` 跳过检查。

默认使用当前飞书 profile。若需自定义 profile、输出目录或图片缓存，把 skill 自带的 `config.json` 复制到 `~/.config/obd-delivery-note/config.json` 后编辑。

## 从 Git 仓库运行

在 macOS 上把仓库克隆到固定目录，然后从仓库根目录执行下面的命令。如果 Codex 已经加载了同名旧版本，先确认要保留哪一份。装好后，在 Codex 中调用 `$obd-delivery-note`。

```bash
python3 -m venv .venv
.venv/bin/python -m pip install -r requirements.txt
mkdir -p ~/.agents/skills ~/.config/obd-delivery-note
ln -s "$PWD/skills/obd-delivery-note" ~/.agents/skills/obd-delivery-note
```

以自己的飞书账号授权 `lark-cli`，并确认有权读取进货单用到的补货表和货品清单。默认使用当前 profile。需要自定义 profile、输出目录或图片缓存时，将 skill 内的 `config.json` 复制到 `~/.config/obd-delivery-note/config.json` 后再编辑。

```bash
bash skills/obd-delivery-note/scripts/run.sh doctor
```

已有旧版仓库的用户先拉取一次包含更新器的版本。从 Git 仓库启动时，新版运行文件放到用户目录，Git 工作区可以继续用于开发。想让 Codex 同时从新版读取 `SKILL.md`，请用上面的 Release 安装方式。

## 离线自测

在仓库根目录运行，测试只使用自带的样例数据。

```bash
OBD_PYTHON="$PWD/.venv/bin/python" .venv/bin/python skills/obd-delivery-note/tests/test_offline.py
.venv/bin/python skills/obd-delivery-note/tests/test_update.py
```

## 发布新版

更新 `skills/obd-delivery-note/VERSION`，使用 `vX.Y.Z` 格式，完成测试并将提交推送到 GitHub。发布时同时上传 ZIP 和含版本号、校验值的更新文件。文件名固定。

```bash
(
  set -e
  TAG="$(git show HEAD:skills/obd-delivery-note/VERSION)"
  DIST="$(mktemp -d)"
  git archive --format=zip --output="$DIST/obd-delivery-note.zip" "HEAD:skills/obd-delivery-note"
  shasum -a 256 "$DIST/obd-delivery-note.zip" |
    awk -v tag="$TAG" '{printf "{\"version\":\"%s\",\"sha256\":\"%s\"}\n", tag, $1}' > "$DIST/obd-delivery-note-update.json"
  gh release create "$TAG" "$DIST/obd-delivery-note.zip" "$DIST/obd-delivery-note-update.json" \
    --target "$(git rev-parse HEAD)" --latest --generate-notes
)
```
