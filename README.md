# PPTX 文本与公式批量编辑工具

一个 Windows + PowerPoint 自动化的小工具集：
- 从 PPTX 解析文本框，生成可编辑的 TXT 与结构 JSON
- 将 TXT（含 $...$ 公式）转为计划 JSON（含 math 列表）
- 将计划写回指定 PPTX，并在 PowerPoint 中把内联公式转换为“公式对象”
- 简易 Web 前端（Flask）：上传 PPTX、编辑 TXT、应用修改、下载结果

## 目录结构（关键）
- `pptx_input/`：待修改的源 PPTX
- `pptx_json/`：从 PPTX 解析得到的结构说明（槽位顺序、形状映射）
- `pptx_txt/`：解析得到的初始 TXT（已做基本公式归一化）
- `TXT/`：用户可编辑的 TXT（[页-序] 段落格式）
- `json/`：从 TXT 生成的计划 JSON（含 `math` 与 `slot_to_shape`）
- `pptx/`：输出的修改后 PPTX（含时间戳备份）

## 安装
```bash
pip install -r requirements.txt
```

注意：仅支持 Windows（依赖 PowerPoint 桌面版 + pywin32）。

## 使用
### 方式一：命令行
1) 解析 PPTX 为结构与 TXT：
```bash
python parse_pptx_to_plan.py  # 默认扫描 pptx_input/*.pptx
```
2) 编辑 TXT（在 `TXT/{stem}_pptx_plan.txt`）
3) 由 TXT 生成 JSON 计划（含数学提取与结构对齐）：
```bash
python make_plan_from_txt.py TXT/{stem}_pptx_plan.txt
```
4) 应用到 PPTX：
```bash
python apply_plan_to_template.py json/{stem}_plan.json pptx_input/{stem}.pptx pptx/
```

### 方式二：Web 前端
```bash
python app_frontend.py
# 浏览器访问 http://127.0.0.1:7860
```
- 左侧上传 PPTX → 自动解析
- 右侧编辑 TXT → 保存（保存时会自动生成/刷新 json 计划）
- 点击“应用到 PPTX”，生成到 `pptx/` 并提供下载链接

## 文本与数学规则
- TXT 使用段落头 `[页-序]`（如 `[3-2]`）标识写入目标。
- 公式用 `$...$` 包裹（可包含 `\frac{..}{..}`、`\sqrt{..}`、上下标等）。
- 在从 TXT 生成 JSON 前，会自动执行一次 `transform_formulas`：
  - `\frac{a}{b}` -> `(a)/(b)`（保留 `$...$`）
  - `\sqrt{x}` -> `√(x)`
  - 希腊字母替换、三角函数、度数等常用替换
  - 抽取 `$...$` 内的内容到 `math` 列表，并从 `text` 中移除 `$`

## 关键脚本与重要函数
- `parse_pptx_to_plan.py`
  - `parse_pptx_to_plan(pptx_path)`: 读取 PPTX，通过 COM 遍历每页可编辑文本框，返回 `{plan, slot_to_shape}` 结构。
  - `_collect_textboxes(slide)`: 收集一页内“可编辑文本框”的顺序、形状 Id/Name、Text。
  - `_emit_json(data, output_dir)`: 写出 `pptx_json/{stem}_pptx_plan.json`。
  - `_emit_plan_txt(data, output_dir)`: 写出 `pptx_txt/{stem}_pptx_plan.txt`，并调用 `transform_formulas` 做一次公式归一化。
- `make_plan_from_txt.py`
  - `build_plan_for_txt(txt_path, output_dir)`: 读取 `TXT/{stem}_pptx_plan.txt`，先调用 `transform_formulas` 归一化，然后解析 `[页-序]` 段为 `plan[]`，抽取 `$...$` 为 `math`，移除 `$` 后写入 `text`，并按 `pptx_json` 的顺序与 `slot_to_shape` 生成 `json/{stem}_plan.json`。
  - `find_inline_math_spans(text)`: 返回 `$...$` 内所有子串（保序、可重复）。
  - `remove_math_markers(text)`: 移除 `$`，保留内部内容（用于写回 `text`）。
- `apply_plan_to_template.py`
  - `apply_plan(plan_path, template_path, output_dir, retry_delay_ms=200)`: 打开 PowerPoint 模板，按 `slot` 定位目标形状（支持 `OVERRIDE_SHAPE_INDEX` 与“第 n 个文本框”策略），写入 `text`，并对 `math` 列表逐项执行内联公式转换（调用 `TextBoxEditor.convert_substring_inline`）。
  - `_get_nth_textbox(slide, ordinal_index)`: 返回第 n 个“可编辑文本框”。
- `ppt_math_editor.py`
  - `PptApp`: 管理 COM 生命周期、前台激活与 `WScript.Shell`。
  - `PptPresentation`: 稳健式打开/关闭/保存演示文稿；`slide(index)` 获取指定页。
  - `TextBoxEditor.convert_substring_inline(textbox, target)`: 在当前文本框中选择 `target` 子串，插入内联公式（Alt+= 或 ExecuteMso），切换 Professional 样式，带一次撤销与重试机制。
- `split_return_to_finaltxt.py`
  - `transform_formulas(text)`: 数学归一化与轻度渲染清洗：
    - inline：`$...$`，display：`$$...$$`；分段处理
    - `\frac{a}{b}` -> `(a)/(b)`，`\sqrt{x}` -> `√(x)`
    - 希腊字母、三角函数、`\times/\cdot/\to/\sum/\infty/\circ` 等替换
    - 简单上下标数字 Unicode 化（非分式/根式环境）
    - `$...$` 抽取逻辑配合 `make_plan_from_txt.py` 的 `find_inline_math_spans`
- `app_frontend.py`
  - `/upload`: 上传 PPTX → 解析 → 复制 TXT 到 `TXT/` 供编辑
  - `/api/save_txt`: 以二进制直写保存 TXT，并立即生成/刷新计划 JSON
  - `/api/apply`: 保存 TXT → 生成计划 → 应用到 PPTX → 返回下载链接（含时间戳副本）

## 注意事项
- 需要安装 PowerPoint（桌面版）并允许 COM 自动化。
- 模板的形状定位通过 `slot_to_shape`（形状名/ID/序号）+ 回退“第 n 个文本框”实现；修改模板后建议重新解析。
- 解析时会清空 `pptx_json/` 与 `pptx_txt/`，避免旧文件干扰。

## 常见问题
- 公式没被转换？
  - 确保 TXT 中的公式有 `$...$` 包裹；生成 JSON 时才会被抽取为 `math` 并在写入时转换。
- 保存 TXT 后出现额外换行？
  - 前端已改为二进制直写及原样渲染；若仍遇到，提供具体段落以便复现。

## 许可
内部教学用途。
