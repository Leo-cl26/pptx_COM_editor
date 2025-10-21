import os
import sys
from pathlib import Path

from make_plan_from_txt import build_plan_for_txt
import subprocess
import shutil


def main():
	root = Path(__file__).parent
	# 目录
	pptx_in = root / 'pptx_input'
	plan_dir = root / 'json'
	txt_dir = root / 'TXT'
	out_dir = root / 'pptx'
	plan_dir.mkdir(exist_ok=True)
	out_dir.mkdir(exist_ok=True)

	# 遍历待修改的 pptx
	pptx_files = sorted([p for p in pptx_in.glob('*.pptx')])
	if not pptx_files:
		print('[INFO] 未在 pptx_input 目录发现 pptx 文件')
		return 0

	for ip in pptx_files:
		stem = ip.stem
		# 若存在对应 TXT，先生成/更新计划（包含 math）
		txt_path = txt_dir / f"{stem}_pptx_plan.txt"
		if txt_path.exists():
			try:
				build_plan_for_txt(str(txt_path), output_dir=str(plan_dir))
			except Exception as e:
				print(f"[WARN] 生成 plan 失败: {txt_path} -> {e}")
		plan_path = plan_dir / f"{stem}_plan.json"
		if not plan_path.exists():
			print(f"[WARN] 缺少对应计划 JSON: {plan_path}，已跳过 {ip.name}")
			continue
		print(f"[APPLY] {ip} <- {plan_path}")
		subprocess.run([
			sys.executable,
			str(Path(__file__).parent / 'apply_plan_to_template.py'),
			str(plan_path),
			str(ip),
			str(out_dir)
		], check=False)

	print('[DONE] 全部处理完成')
	return 0


if __name__ == '__main__':
	sys.exit(main())


