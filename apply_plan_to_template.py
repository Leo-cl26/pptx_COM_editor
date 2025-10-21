import os
import json
import time
from pathlib import Path
from ppt_math_editor import PptApp, PptPresentation, TextBoxEditor

SLOT_TO_INDEX = lambda slot: tuple(map(int, slot.split('-')))  # '3-2' -> (3,2)

def _get_nth_textbox(slide, ordinal_index: int):
	# 根据序号(第 n 个文本框)获取形状，避免模板中形状编号不连续导致写错位置
	textboxes = []
	for i in range(1, slide.Shapes.Count + 1):
		sh = slide.Shapes.Item(i)
		try:
			if hasattr(sh, 'HasTextFrame') and sh.HasTextFrame and sh.TextFrame is not None:
				textboxes.append(sh)
		except Exception:
			continue
	if 1 <= ordinal_index <= len(textboxes):
		return textboxes[ordinal_index - 1]
	# 兜底：仍按实际形状编号返回（避免异常）
	try:
		return slide.Shapes.Item(ordinal_index)
	except Exception:
		return None

# 覆盖页-槽位到“形状编号”的映射：{page: {slot_ord: shape_id}}
# 针对模板第10页：答案文本框实际为形状#3
OVERRIDE_SHAPE_INDEX = {
	10: { 2: 3 },
}


def apply_plan(plan_path: str, template_path: str, output_dir: str, retry_delay_ms: int = 200):
	print(f"[PLAN] {plan_path}")
	plan = json.loads(Path(plan_path).read_text(encoding='utf-8'))
	title = plan.get('title', 'output')
	out_name = f"{title}.pptx"
	out_ascii = f"{title.encode('ascii','ignore').decode() or 'output'}.pptx"
	out_dir = Path(output_dir)
	out_dir.mkdir(parents=True, exist_ok=True)
	out_path = str(out_dir / out_name)
	out_path_ascii = str(out_dir / out_ascii)
	print(f"[TEMPLATE] {template_path}")
	print(f"[OUTPUT] {out_path} | fallback {out_path_ascii}")

	with PptApp(visible=True) as app:
		with PptPresentation(app, path=template_path) as pres:
			# 遍历计划槽位
			for item in plan['plan']:
				slot = item['slot']
				text = item.get('text', '')
				math_list = item.get('math', [])
				page, shape_ord = SLOT_TO_INDEX(slot)
				try:
					slide = pres.slide(page)
					shape = None
					ov_map = OVERRIDE_SHAPE_INDEX.get(page, {})
					ov_shape_id = ov_map.get(shape_ord)
					if ov_shape_id is not None:
						try:
							shape = slide.Shapes.Item(ov_shape_id)
							print(f"[MAP] override slot {slot} -> shape#{ov_shape_id}")
						except Exception:
							shape = None
					if shape is None:
						shape = _get_nth_textbox(slide, shape_ord)
					if not (hasattr(shape, 'HasTextFrame') and shape.HasTextFrame and shape.TextFrame is not None):
						print(f"[SKIP] {slot} 非文本框")
						continue
					print(f"[WRITE] {slot} text={len(text)} chars, math={len(math_list)}")
					# 写入文本
					shape.TextFrame.TextRange.Text = text
					# 内联公式转换（严格按顺序，每项仅执行一次）
					if math_list:
						editor = TextBoxEditor(app, slide)
						for idx, sub in enumerate(math_list, start=1):
							ok = editor.convert_substring_inline(shape, sub, retry_delay_ms=retry_delay_ms)
							print(f"[MATH] {slot} '{sub}' [{idx}/{len(math_list)}] -> {'OK' if ok else 'FAIL'}")
				except Exception as e:
					print(f"[WARN] 跳过槽位 {slot}: {e}")
			# 保存
			time.sleep(0.3)
			try:
				pres.save_as(out_path)
				print(f"[SAVE] {out_path}")
			except Exception as e:
				print(f"[SAVE-ERR] {e} -> fallback")
				pres.save_as(out_path_ascii)
				print(f"[SAVE] {out_path_ascii}")


if __name__ == '__main__':
    import sys
    if len(sys.argv) >= 4:
        plan_path = sys.argv[1]
        template_path = sys.argv[2]
        output_dir = sys.argv[3]
    else:
        plan_path = r"D:\课件\自动化\输出\平行四边形法则_plan.json"
        template_path = r"D:\课件\自动化\模板.pptx"
        output_dir = r"D:\课件\自动化\输出"
    apply_plan(plan_path, template_path, output_dir, retry_delay_ms=200)
