# 手写教案-skill

用于批量处理中文体育教案 Word 文件中的“教学反思（课后手写）”栏目。

这个 skill 会：

- 识别 `.docx` 与 `.doc` 教案中的反思表格
- 按每份教案的具体授课内容生成差异化反思文字
- 调用 [14790897/handwriting-web](https://github.com/14790897/handwriting-web) 生成手写体图片
- 将图片回填到 Word 表格对应单元格中
- 在尽量不改动原表格、分页和正文结构的前提下输出新文件

## 目录说明

- `SKILL.md`: skill 主说明
- `agents/openai.yaml`: skill 元数据
- `references/`: 处理规则和参考说明
- `scripts/inspect_reflection_tables.py`: 反思表格检查脚本
- `scripts/process_manifest.py`: 批量处理脚本

## 依赖

- Python 3
- LibreOffice 或 `soffice`
- 可访问的 `handwriting-web` 服务

## 安装

将本仓库放到本地 Codex skills 目录下，例如：

```bash
cp -R 手写教案-skill ~/.codex/skills/pe-lesson-handwrite-docx
```

或直接把当前目录重命名后放入 `~/.codex/skills/` 使用。

## 说明

当前流程默认使用：

- 字体：`李国夫手写体.ttf`
- 不勾选“增加下划线”
- 将“教学效果”“特色创新”“诊断改进”分别生成并回填

如果你要替换字体、背景图、命名规则或批处理清单格式，可直接修改 `SKILL.md` 与 `scripts/` 中对应逻辑。
