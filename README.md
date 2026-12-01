# 进货单生成 Skill

把供应商确认的实发清单按品牌和采购／寄售拆成独立的 Excel 进货单。两份标准模板随仓库分发。业务规则见 [SKILL.md](skills/obd-delivery-note/SKILL.md)。

## 本机安装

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

## 离线自测

在仓库根目录运行，测试只使用自带的样例数据。

```bash
OBD_PYTHON="$PWD/.venv/bin/python" .venv/bin/python skills/obd-delivery-note/tests/test_offline.py
```
