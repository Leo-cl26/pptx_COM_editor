import os
import sys
import json
from pathlib import Path
import pythoncom
import win32com.client as win32
import shutil
try:
	from split_return_to_finaltxt import transform_formulas as _transform_formulas
except Exception:
	def _transform_formulas(text: str) -> str:
		return text


def _normalize_text(s):
	if s is None:
		return ""
	try:
		s = str(s)
	except Exception:
		s = ""
	# 统一换行：先将 CRLF -> \n，再将孤立 CR -> \n；最后移除首尾多余的 \n
	s = s.replace("\r\n", "\n").replace("\r", "\n")
	return s.strip("\n")


def _collect_textboxes(slide):
	items = []
	textboxes = []
	# 先收集所有可编辑文本框，确定“文本框序号”
	for i in range(1, slide.Shapes.Count + 1):
		sh = slide.Shapes.Item(i)
		try:
			has_tf = hasattr(sh, "HasTextFrame") and sh.HasTextFrame
			tr = getattr(getattr(sh, "TextFrame", None), "TextRange", None)
			if has_tf and tr is not None:
				textboxes.append(i)
		except Exception:
			continue
	# 逐个构建条目（保持与写入端相同的“第 n 个文本框”规则）
	for ordinal_index, shape_index in enumerate(textboxes, start=1):
		sh = slide.Shapes.Item(shape_index)
		# 形状元数据（尽量稳妥尝试获取）
		try:
			shape_id = getattr(sh, "Id", None)
		except Exception:
			shape_id = None
		try:
			shape_name = getattr(sh, "Name", None)
		except Exception:
			shape_name = None
		# 文本
		try:
			tr = sh.TextFrame.TextRange
			text = _normalize_text(getattr(tr, "Text", ""))
		except Exception:
			text = ""
		items.append({
			"ordinal": ordinal_index,
			"shape_index": shape_index,
			"shape_id": shape_id,
			"shape_name": shape_name or "",
			"text": text,
		})
	return items


def parse_pptx_to_plan(pptx_path: str) -> dict:
	pythoncom.CoInitialize()
	ppt = None
	try:
		ppt = win32.gencache.EnsureDispatch("PowerPoint.Application")
		ppt.Visible = True
		# Open(FileName, ReadOnly, Untitled, WithWindow)
		pres = ppt.Presentations.Open(pptx_path, 1, 0, True)
		plan_items = []
		slot_to_shape = {}
		for si in range(1, pres.Slides.Count + 1):
			slide = pres.Slides(si)
			items = _collect_textboxes(slide)
			for it in items:
				slot = f"{si}-{it['ordinal']}"
				plan_items.append({
					"slot": slot,
					"text": it["text"],
				})
				slot_to_shape[slot] = {
					"slide": si,
					"ordinal": it["ordinal"],
					"shape_index": it["shape_index"],
					"shape_id": it.get("shape_id"),
					"shape_name": it.get("shape_name", ""),
				}
		# 输出结构不包含数学（后续由专门解析器处理）
		p = Path(pptx_path)
		data = {
			"source_pptx": str(p),
			"title": p.stem,
			"plan": plan_items,
			"slot_to_shape": slot_to_shape,
			"slot_policy": "by_textbox_ordinal",
		}
		return data
	finally:
		try:
			if ppt is not None:
				ppt.Quit()
		except Exception:
			pass
		pythoncom.CoUninitialize()


def _emit_json(data: dict, output_dir: str) -> str:
	out_dir = Path(output_dir)
	out_dir.mkdir(parents=True, exist_ok=True)
	stem = data.get("title", "output")
	outfile = out_dir / f"{stem}_pptx_plan.json"
	out = json.dumps(data, ensure_ascii=False, indent=2)
	outfile.write_text(out, encoding="utf-8")
	return str(outfile)


def _emit_plan_txt(data: dict, output_dir: str) -> str:
	out_dir = Path(output_dir)
	out_dir.mkdir(parents=True, exist_ok=True)
	stem = data.get("title", "output")
	outfile = out_dir / f"{stem}_pptx_plan.txt"
	plan = data.get("plan", []) or []
	lines = []
	for item in plan:
		slot = item.get("slot", "")
		text = item.get("text", "") or ""
		# 仅在文本非空时输出到 txt；空文本的形状保持为 JSON 中的占位但不写入 txt
		if not str(text).strip():
			continue
		lines.append(f"[{slot}]")
		lines.append(text)
	content = "\n".join(lines)
	# 统一通过数学归一化脚本处理（如 \frac -> (..)/(..)），避免后续环节缺省
	try:
		content = _transform_formulas(content)
	except Exception:
		pass
	outfile.write_text(content, encoding="utf-8")
	return str(outfile)


def main(args: list[str]):
	root = Path(__file__).parent
	# 默认扫描项目根下的 pptx_input 目录
	default_dir = root / "pptx_input"
	inputs = []
	if not args:
		if default_dir.exists():
			inputs = [str(p) for p in default_dir.glob("*.pptx")]
		else:
			print(f"[INFO] 默认目录不存在: {default_dir}")
	else:
		for a in args:
			p = Path(a)
			if p.is_dir():
				inputs.extend([str(x) for x in p.glob("*.pptx")])
			elif p.is_file() and p.suffix.lower() == ".pptx":
				inputs.append(str(p))
	if not inputs:
		print("[INFO] 未发现待解析的 PPTX")
		return 0
	# 统一输出到英文目录
	out_main = root / "pptx_json"
	out_txt_main = root / "pptx_txt"
	out_main.mkdir(exist_ok=True)
	out_txt_main.mkdir(exist_ok=True)
	# 清空临时目录，避免旧文件干扰
	for d in (out_main, out_txt_main):
		try:
			for p in d.iterdir():
				if p.is_file():
					p.unlink(missing_ok=True)
				elif p.is_dir():
					shutil.rmtree(p, ignore_errors=True)
		except Exception:
			pass
	for ip in inputs:
		print(f"[PPTX] {ip}")
		data = parse_pptx_to_plan(ip)
		path_json = _emit_json(data, str(out_main))
		path_txt = _emit_plan_txt(data, str(out_txt_main))
	print("[DONE] PPTX 解析完成")
	return 0


if __name__ == "__main__":
	try:
		code = main(sys.argv[1:])
		sys.exit(code)
	except KeyboardInterrupt:
		sys.exit(130)


