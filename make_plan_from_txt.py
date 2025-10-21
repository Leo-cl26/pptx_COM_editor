import os
import re
import json
import sys
from pathlib import Path
try:
	from split_return_to_finaltxt import transform_formulas as _transform_formulas
except Exception:
	def _transform_formulas(text: str) -> str:
		return text

# 固定模板映射：页-形状 -> 逻辑键
# 1-1: 标题（文件名）; 1-3: 副标题（可同标题）
TEMPLATE_SLOTS = [
    "1-1", "1-3",
    "2-1", "2-2",
    "3-1", "3-2",
    "4-1", "4-2",
    "5-1", "5-2",
    "6-1", "6-2",
    "7-1", "7-2",
    "8-1", "8-2",
    "9-1", "9-2",
    "10-1", "10-2",
    "11-1", "11-2",
    "12-1", "12-2",
]

# 识别 inline 公式的简单正则（可扩展）
# 仅提取 $...$ 包裹的内容作为内联公式
INLINE_MATH_DOLLAR_RE = re.compile(r"\$(.+?)\$")

SECTION_HEADER_RE = re.compile(r"^\[(.+?)\]\s*$")


def extract_blocks(txt: str):
	blocks = []
	current_title = None
	current_lines = []
	for line in txt.splitlines():
		m = SECTION_HEADER_RE.match(line)
		if m:
			# flush previous block
			if current_title is not None and current_lines:
				blocks.append((current_title, "\n".join(current_lines).strip()))
			current_title = m.group(1).strip()
			current_lines = []
			continue
		# normal content
		current_lines.append(line.rstrip())
	# tail
	if current_title is not None and current_lines:
		blocks.append((current_title, "\n".join(current_lines).strip()))
	return blocks

def parse_numbered_sections(text: str):
    """Parse lines like '1. title' followed by one/more body lines until next 'N. '."""
    lines = text.splitlines()
    sections = []
    current = None
    body_lines = []
    num_title_re = re.compile(r"^\s*(\d+)\.\s*(.+?)\s*$")
    for line in lines:
        m = num_title_re.match(line)
        if m:
            if current is not None:
                sections.append((current, "\n".join(body_lines).strip()))
            current = m.group(2).strip()
            body_lines = []
        else:
            body_lines.append(line.rstrip())
    if current is not None:
        sections.append((current, "\n".join(body_lines).strip()))
    return sections

def parse_examples_block(text: str):
    """Parse example problems: '1. ...' question and optional '答案：...' answer."""
    raw_sections = parse_numbered_sections(text)
    examples = []
    ans_re = re.compile(r"答案[:：]\s*(.*)", re.DOTALL)
    for title, body in raw_sections:
        # question text is title + body without '答案' part
        q = title
        if body:
            q = (title + "\n" + body).strip()
        a = ""
        m = ans_re.search(q)
        if m:
            a = m.group(1).strip()
            q = q[:m.start()].rstrip()
        examples.append((q, a))
    return examples


def find_inline_math_spans(text: str):
	# 按出现顺序保留，并保留重复（多次出现便于多次转换）
	spans = []
	for m in INLINE_MATH_DOLLAR_RE.finditer(text):
		span = m.group(1)
		if span:
			spans.append(span)
	return spans


_DOLLAR_RE = re.compile(r"\$(.+?)\$")

def remove_math_markers(text: str) -> str:
	r"""仅移除 $...$ 包裹，保留内部内容。"""
	if not text:
		return text
	text = _DOLLAR_RE.sub(lambda m: m.group(1), text)
	return text


def map_blocks_to_slots(file_stem: str, blocks):
    plan_items = []
    used = set()
    # 1页：标题与副标题
    # 清理文件名中的数字节序列前缀，如 "4.5.1 "、"3.4 " 等
    cleaned_title = re.sub(r"^\s*\d+(?:\.\d+)*\s*", "", file_stem)
    plan_items.append({"slot": "1-1", "text": remove_math_markers(cleaned_title), "math": []}); used.add("1-1")
    plan_items.append({"slot": "1-3", "text": remove_math_markers(cleaned_title), "math": []}); used.add("1-3")

    # 提取三个主块
    block_dict = {title: content for title, content in blocks}
    # 课前引入 → 第2页
    intro = block_dict.get("课前引入")
    if intro is not None:
        # 将“思考一下： ...”作为 2-2，其余正文作为 2-1
        # 改为全文切分，兼容半角/全角冒号及可选空白
        sep_re = re.compile(r"思考一下\s*[:：]?")
        m = sep_re.search(intro)
        part1 = intro
        part2 = ""
        if m:
            part1 = intro[:m.start()].rstrip()
            part2 = intro[m.start():].lstrip()
        # 写入 2-1 与 2-2（移除 $ 标记）
        plan_items.append({"slot": "2-1", "text": remove_math_markers(part1), "math": find_inline_math_spans(part1)}); used.add("2-1")
        if part2:
            plan_items.append({"slot": "2-2", "text": remove_math_markers(part2), "math": find_inline_math_spans(part2)}); used.add("2-2")

    # 知识点 → 解析 1..n 小节，映射到 3..7 页（最多5组）
    zhishi = block_dict.get("知识点")
    if zhishi is not None:
        sections = parse_numbered_sections(zhishi)
        for idx, (sec_title, sec_body) in enumerate(sections[:5], start=0):
            page = 3 + idx
            slot_title = f"{page}-1"; slot_body = f"{page}-2"
            plan_items.append({"slot": slot_title, "text": remove_math_markers(f"{idx+1}. {sec_title}"), "math": []}); used.add(slot_title)
            plan_items.append({"slot": slot_body, "text": remove_math_markers(sec_body), "math": find_inline_math_spans(sec_body)}); used.add(slot_body)

    # 例题 → 解析 1..n 题，映射到 8..11 页（最多4道）
    liti = block_dict.get("例题")
    if liti is not None:
        examples = parse_examples_block(liti)
        for idx, (q, a) in enumerate(examples[:4], start=0):
            page = 8 + idx
            slot_q = f"{page}-1"; slot_a = f"{page}-2"
            # 保留题号：在题干前加上 1. / 2. / 3. / 4.
            numbered_q = f"{idx+1}. {q}" if not q.strip().startswith(f"{idx+1}.") else q
            plan_items.append({"slot": slot_q, "text": remove_math_markers(numbered_q), "math": find_inline_math_spans(q)}); used.add(slot_q)
            if a:
                plan_items.append({"slot": slot_a, "text": remove_math_markers(a), "math": find_inline_math_spans(a)}); used.add(slot_a)

    # 尾页占位（如模板存在）
    if "12-1" in TEMPLATE_SLOTS and "12-1" not in used:
        plan_items.append({"slot": "12-1", "text": "谢谢观看", "math": []}); used.add("12-1")

    # 排序按 slot 自然顺序输出
    order = {s: i for i, s in enumerate(TEMPLATE_SLOTS)}
    plan_items.sort(key=lambda x: order.get(x["slot"], 999))
    return plan_items


def build_plan_for_txt(txt_path: str, output_dir: str):
	p = Path(txt_path)
	stem = p.stem
	content = Path(txt_path).read_text(encoding="utf-8")
	# 在解析为 plan.json 之前，先统一进行一次数学规范化（如 \\frac -> (..)/(..)、\\sqrt -> √(..) 等）
	try:
		content = _transform_formulas(content)
	except Exception:
		pass

	# 仅支持槽位式 TXT（形如 [d-d] 段落）；按 pptx_json 的结构顺序输出，并执行数学提取
	lines = content.splitlines()
	cur_slot = None
	buf = []
	slot_to_text: dict[str, str] = {}
	for line in lines:
		m = re.match(r"^\[(\d+-\d+)\]\s*$", line.strip())
		if m:
			if cur_slot is not None:
				raw = "\n".join(buf).rstrip("\n")
				slot_to_text[cur_slot] = raw
			cur_slot = m.group(1)
			buf = []
		else:
			buf.append(line)
	if cur_slot is not None:
		raw = "\n".join(buf).rstrip("\n")
		slot_to_text[cur_slot] = raw

	base_title = stem[:-len('_pptx_plan')] if stem.endswith('_pptx_plan') else stem

	# 读取结构说明（槽位顺序与形状映射）
	root = Path(__file__).parent
	struct_path = root / 'pptx_json' / f"{base_title}_pptx_plan.json"
	slots_order: list[str] = []
	slot_to_shape = {}
	slot_policy = 'by_textbox_ordinal'
	try:
		if struct_path.exists():
			struct = json.loads(struct_path.read_text(encoding='utf-8'))
			slots_order = [it.get('slot') for it in (struct.get('plan') or []) if isinstance(it, dict) and it.get('slot')]
			slot_to_shape = struct.get('slot_to_shape', {}) or {}
			slot_policy = struct.get('slot_policy', slot_policy)
	except Exception:
		pass

	# 生成 plan_items：仅包含 TXT 中出现的槽位；排序按结构顺序，否则按数值
	def _slot_key(s: str):
		try:
			page, idx = s.split('-')
			return (int(page), int(idx))
		except Exception:
			return (9999, 9999)

	ordered_slots = []
	if slots_order:
		ordered_slots = [s for s in slots_order if s in slot_to_text]
	else:
		ordered_slots = sorted(slot_to_text.keys(), key=_slot_key)

	plan_items = []
	for s in ordered_slots:
		raw_text = slot_to_text.get(s, "")
		math_spans = find_inline_math_spans(raw_text)
		cleaned = remove_math_markers(raw_text)
		plan_items.append({
			"slot": s,
			"text": cleaned,
			"math": math_spans,
		})

	plan = {
		"source_txt": str(p),
		"title": base_title,
		"plan": plan_items,
	}
	if slot_to_shape:
		plan["slot_to_shape"] = slot_to_shape
		plan["slot_policy"] = slot_policy

	out_dir = Path(output_dir)
	out_dir.mkdir(parents=True, exist_ok=True)
	out_path = out_dir / f"{base_title}_plan.json"
	out_path.write_text(json.dumps(plan, ensure_ascii=False, indent=2), encoding="utf-8")
	print(f"[OK] {out_path}")
	return str(out_path)


def main(args: list[str]):
	if not args:
		print("Usage: python make_plan_from_txt.py TXT_DIR_OR_FILES...")
		return 1
	targets = []
	for a in args:
		p = Path(a)
		if p.is_dir():
			for tp in p.glob("*.txt"):
				targets.append(str(tp))
		elif p.is_file():
			targets.append(str(p))
	if not targets:
		print("No txt files found.")
		return 1
	for t in targets:
		build_plan_for_txt(t, output_dir=os.path.join(Path(t).parent.parent, "输出"))
	return 0


if __name__ == "__main__":
	sys.exit(main(sys.argv[1:]))
