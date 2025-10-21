import argparse
import re
from pathlib import Path
from typing import List, Dict, Tuple, Optional


def read_text(path: Path) -> str:
    return path.read_text(encoding="utf-8")


def write_text(path: Path, content: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(content, encoding="utf-8")


def parse_list(list_text: str) -> Dict[str, List[Tuple[str, str]]]:
    """Parse list.txt into mapping: base -> [(full_id, title), ...] sorted by subindex.

    Example line: '3.5.1 平衡状态定义' -> base='3.5', full_id='3.5.1', title='平衡状态定义'
    """
    lines = [line.strip() for line in list_text.splitlines() if line.strip()]
    items: Dict[str, List[Tuple[str, str]]] = {}
    for line in lines:
        m = re.match(r"^(\d+(?:\.\d+)*?)\.(\d+)\s+(.+)$", line)
        if not m:
            # Also try full_id then space title form
            m2 = re.match(r"^(\d+(?:\.\d+)*?)\.(\d+)\s*(.*)$", line)
            if not m2:
                continue
            m = m2
        base, sub, title = m.group(1), m.group(2), m.group(3).strip()
        full_id = f"{base}.{sub}"
        items.setdefault(base, []).append((full_id, title))

    # sort by numeric sub index
    for base, arr in items.items():
        arr.sort(key=lambda it: int(it[0].split(".")[-1]))
    return items


def extract_txt_blocks(content: str) -> List[str]:
    """Extract content inside ```txt ... ``` fences, return list of blocks without fences."""
    # Use multiline + dotall to capture across lines
    pattern = re.compile(r"^```txt\s*\n(.*?)\n```\s*$", re.IGNORECASE | re.MULTILINE | re.DOTALL)
    blocks = pattern.findall(content)
    if blocks:
        return blocks
    # Fallback: non-anchored fence detection
    fallback = re.compile(r"```txt\s*\n(.*?)\n```", re.IGNORECASE | re.DOTALL)
    return fallback.findall(content)


def strip_before_intro(block: str) -> str:
    """Remove any content before the marker '[课前引入]'.
    If marker not found, return original block unchanged.
    """
    idx = block.find("[课前引入]")
    if idx == -1:
        return block
    return block[idx:]


def base_from_return_filename(path: Path) -> str | None:
    m = re.match(r"^(\d+(?:\.\d+)*)return\.txt$", path.name)
    return m.group(1) if m else None


# ---------------- Formula transformation utilities ---------------- #

SUB_DIGITS = {
    '0': '₀', '1': '₁', '2': '₂', '3': '₃', '4': '₄',
    '5': '₅', '6': '₆', '7': '₇', '8': '₈', '9': '₉'
}

SUP_DIGITS = {
    '0': '⁰', '1': '¹', '2': '²', '3': '³', '4': '⁴',
    '5': '⁵', '6': '⁶', '7': '⁷', '8': '⁸', '9': '⁹'
}

GREEK_MAP = {
    r"\\alpha": "α", r"\\beta": "β", r"\\gamma": "γ", r"\\delta": "δ",
    r"\\epsilon": "ε", r"\\varepsilon": "ϵ", r"\\zeta": "ζ", r"\\eta": "η", r"\\theta": "θ",
    r"\\iota": "ι", r"\\kappa": "κ", r"\\lambda": "λ", r"\\mu": "μ",
    r"\\nu": "ν", r"\\xi": "ξ", r"\\omicron": "ο", r"\\pi": "π",
    r"\\rho": "ρ", r"\\sigma": "σ", r"\\tau": "τ", r"\\upsilon": "υ",
    r"\\phi": "φ", r"\\chi": "χ", r"\\psi": "ψ", r"\\omega": "ω",
    r"\\Alpha": "Α", r"\\Beta": "Β", r"\\Gamma": "Γ", r"\\Delta": "Δ",
    r"\\Epsilon": "Ε", r"\\Zeta": "Ζ", r"\\Eta": "Η", r"\\Theta": "Θ",
    r"\\Iota": "Ι", r"\\Kappa": "Κ", r"\\Lambda": "Λ", r"\\Mu": "Μ",
    r"\\Nu": "Ν", r"\\Xi": "Ξ", r"\\Omicron": "Ο", r"\\Pi": "Π",
    r"\\Rho": "Ρ", r"\\Sigma": "Σ", r"\\Tau": "Τ", r"\\Upsilon": "Υ",
    r"\\Phi": "Φ", r"\\Chi": "Χ", r"\\Psi": "Ψ", r"\\Omega": "Ω",
}


def _find_balanced(s: str, start: int, open_ch: str, close_ch: str) -> Optional[Tuple[int, str]]:
    depth = 0
    i = start
    if i >= len(s) or s[i] != open_ch:
        return None
    i += 1
    depth = 1
    while i < len(s):
        c = s[i]
        if c == open_ch:
            depth += 1
        elif c == close_ch:
            depth -= 1
            if depth == 0:
                return (i, s[start + 1:i])
        i += 1
    return None


def _replace_text_command(s: str) -> str:
    # Replace \text{...} or \text(...) with inner content (trim spaces)
    def repl_brace(m: re.Match) -> str:
        inner = m.group(1)
        return re.sub(r"\s+", "", inner)

    s = re.sub(r"\\text\{([^}]*)\}", repl_brace, s)
    s = re.sub(r"\\text\(([^)]*)\)", repl_brace, s)
    return s


def _replace_greek_trig_misc(s: str) -> str:
    # trig
    s = re.sub(r"\\cos", "cos", s)
    s = re.sub(r"\\sin", "sin", s)
    s = re.sub(r"\\tan", "tan", s)
    # operators
    s = s.replace(r"\times", "×")
    s = s.replace(r"\cdot", "·")
    s = s.replace(r"\to", "→")
    s = s.replace(r"\sum", "Σ")
    s = s.replace(r"\infty", "∞")
    # degree
    s = re.sub(r"\^\{\\circ\}", "°", s)
    s = re.sub(r"\^\(\\circ\)", "°", s)
    s = re.sub(r"\^\\circ", "°", s)
    # greek
    for pat, uni in GREEK_MAP.items():
        s = re.sub(pat, uni, s)
    return s


def _find_ignore_spans_for_frac_sqrt(s: str) -> List[Tuple[int, int]]:
    spans: List[Tuple[int, int]] = []
    i = 0
    while i < len(s):
        if s.startswith(r"\frac", i):
            j = i + 5
            # numerator
            if j < len(s) and s[j] in "{(":
                res1 = _find_balanced(s, j, s[j], '}' if s[j] == '{' else ')')
                if not res1:
                    i += 5
                    continue
                end1, num = res1
                j = end1 + 1
                if j < len(s) and s[j] in "{(":
                    res2 = _find_balanced(s, j, s[j], '}' if s[j] == '{' else ')')
                    if not res2:
                        i += 5
                        continue
                    end2, den = res2
                    spans.append((i, end2 + 1))
                    i = end2 + 1
                    continue
        if s.startswith(r"\sqrt", i):
            j = i + 5
            if j < len(s) and s[j] in "{(":
                res = _find_balanced(s, j, s[j], '}' if s[j] == '{' else ')')
                if res:
                    end, inner = res
                    spans.append((i, end + 1))
                    i = end + 1
                    continue
        i += 1
    return spans


def _pos_in_spans(pos: int, spans: List[Tuple[int, int]]) -> bool:
    for a, b in spans:
        if a <= pos < b:
            return True
    return False


def _find_spans_for_sub_sup(s: str) -> List[Tuple[int, int]]:
    """Find spans that represent sub/sup groups so we can avoid cutting \text inside them.
    Covers forms: _{...}, ^{...}, _( ... ), ^( ... ), _d, ^d (single digit).
    """
    spans: List[Tuple[int, int]] = []
    i = 0
    L = len(s)
    while i < L:
        c = s[i]
        if c in ('_', '^'):
            if i + 1 < L and s[i + 1] in '{(':
                open_ch = s[i + 1]
                res = _find_balanced(s, i + 1, open_ch, '}' if open_ch == '{' else ')')
                if res:
                    end, _ = res
                    spans.append((i, end + 1))
                    i = end + 1
                    continue
            elif i + 1 < L and s[i + 1].isdigit():
                spans.append((i, i + 2))
                i += 2
                continue
        i += 1
    return spans


def _convert_numeric_sub_sup_outside(s: str) -> str:
    spans = _find_ignore_spans_for_frac_sqrt(s)
    out = []
    i = 0
    L = len(s)
    while i < L:
        c = s[i]
        if c in ('_', '^') and not _pos_in_spans(i, spans):
            is_sub = (c == '_')
            if i + 1 < L and s[i + 1] == '(':  # _(x) or ^(x)
                res = _find_balanced(s, i + 1, '(', ')')
                if res:
                    end, inner = res
                    if len(inner) == 1 and inner.isdigit():
                        out.append(SUB_DIGITS[inner] if is_sub else SUP_DIGITS[inner])
                        i = end + 1
                        continue
            if i + 1 < L and s[i + 1].isdigit():  # _1 or ^2
                digit = s[i + 1]
                # only single digit case
                out.append(SUB_DIGITS[digit] if is_sub else SUP_DIGITS[digit])
                i += 2
                continue
        out.append(c)
        i += 1
    return ''.join(out)


def _replace_sqrt(s: str) -> str:
    # Support both braces and parentheses
    i = 0
    out = []
    L = len(s)
    while i < L:
        if s.startswith(r"\sqrt", i) and i + 5 < L and s[i + 5] in "{(":
            open_ch = s[i + 5]
            res = _find_balanced(s, i + 5, open_ch, '}' if open_ch == '{' else ')')
            if res:
                end, inner = res
                out.append('√(' + inner + ')')
                i = end + 1
                continue
        out.append(s[i])
        i += 1
    return ''.join(out)


def _replace_frac(s: str) -> str:
    i = 0
    out = []
    L = len(s)
    while i < L:
        if s.startswith(r"\frac", i):
            j = i + 5
            if j < L and s[j] in "{(":
                # numerator
                res1 = _find_balanced(s, j, s[j], '}' if s[j] == '{' else ')')
                if res1:
                    end1, num = res1
                    j = end1 + 1
                    if j < L and s[j] in "{(":
                        res2 = _find_balanced(s, j, s[j], '}' if s[j] == '{' else ')')
                        if res2:
                            end2, den = res2
                            # conditional pre-space: add if previous char exists and is not whitespace or '$'
                            prev_char = s[i - 1] if i - 1 >= 0 else None
                            pre_space = ' '
                            if prev_char is None or prev_char.isspace() or prev_char == '$':
                                pre_space = ''
                            # conditional post-space: add if next char exists and is not '$'
                            next_char = s[end2 + 1] if (end2 + 1) < L else None
                            post_space = ' ' if (next_char is not None and next_char != '$') else ''
                            out.append(f'{pre_space}({num})/({den}){post_space}')
                            i = end2 + 1
                            continue
        out.append(s[i])
        i += 1
    return ''.join(out)


def _split_off_text_commands(s: str) -> List[Tuple[str, str]]:
    """Split a string into segments separating \text{...} or \text(...).
    Returns list of (kind, content) where kind is 'tex' or 'text'.
    """
    segments: List[Tuple[str, str]] = []
    # Do not split \text when it lies inside frac/sqrt or sub/sup groups
    ignore_spans = _find_ignore_spans_for_frac_sqrt(s)
    ignore_spans.extend(_find_spans_for_sub_sup(s))
    i = 0
    start = 0
    L = len(s)
    while i < L:
        if s.startswith(r"\text", i):
            j = i + 5
            if j < L and s[j] in "{(":
                # If this \text is inside an ignored span, do not cut it out
                in_ignored = any(a <= i < b for (a, b) in ignore_spans)
                if not in_ignored:
                    # flush previous tex
                    if start < i:
                        segments.append(('tex', s[start:i]))
                    res = _find_balanced(s, j, s[j], '}' if s[j] == '{' else ')')
                    if res:
                        end, inner = res
                        segments.append(('text', inner))
                        i = end + 1
                        start = i
                        continue
        i += 1
    if start < L:
        segments.append(('tex', s[start:]))
    return segments


def _process_operand_token(tok: str, skip_subsup_unicode: bool) -> str:
    # Remove all spaces
    tok = re.sub(r"\s+", "", tok)
    # Remove \text{...}
    tok = _replace_text_command(tok)
    # Greek, trig, misc
    tok = _replace_greek_trig_misc(tok)
    # Replace braces with parentheses
    tok = tok.replace('{', '(').replace('}', ')')
    # 针对上下标断词空格：
    # 上标：^(...) 后若紧跟的不是 $ 或空白，则补空格；同理 ^d 形式
    tok = re.sub(r'\^\([^)]*\)(?=[^\s$])', lambda m: m.group(0) + ' ', tok)
    tok = re.sub(r'\^(\d)(?=[^\s$])', lambda m: m.group(0) + ' ', tok)
    # 下标：_(...) 后若紧跟的不是 $, ^ 或空白，则补空格；同理 _d 形式
    tok = re.sub(r'_\([^)]*\)(?=[^\s\^$])', lambda m: m.group(0) + ' ', tok)
    tok = re.sub(r'_(\d)(?=[^\s\^$])', lambda m: m.group(0) + ' ', tok)
    # Numeric sub/sup outside of frac/sqrt
    # Fallback: 处理以 ^2 / _(2) 开头的场景，确保起始位置也能被替换
    if not skip_subsup_unicode:
        tok = re.sub(r'^\^\((\d)\)', lambda m: SUP_DIGITS[m.group(1)], tok)
        tok = re.sub(r'^\^(\d)', lambda m: SUP_DIGITS[m.group(1)], tok)
        tok = re.sub(r'^_\((\d)\)', lambda m: SUB_DIGITS[m.group(1)], tok)
        tok = re.sub(r'^_(\d)', lambda m: SUB_DIGITS[m.group(1)], tok)
    if not skip_subsup_unicode:
        tok = _convert_numeric_sub_sup_outside(tok)
    # sqrt and frac replacements
    tok = _replace_sqrt(tok)
    tok = _replace_frac(tok)
    return tok


def _split_top_level(expr: str, ops: str = "=<>+-≈/") -> List[str]:
    tokens: List[str] = []
    buf: List[str] = []
    depth_brace = 0
    depth_paren = 0
    i = 0
    while i < len(expr):
        c = expr[i]
        # Special-case backslash: only split on '\\' when it is NOT starting a LaTeX command
        if c == '\\' and depth_brace == 0 and depth_paren == 0:
            nxt = expr[i + 1] if (i + 1) < len(expr) else ''
            if not nxt.isalpha():
                if buf:
                    tokens.append(''.join(buf))
                    buf = []
                tokens.append('\\')
                i += 1
                continue
            # else: fall through as part of token
        if c == '{':
            depth_brace += 1
        elif c == '}':
            depth_brace = max(0, depth_brace - 1)
        elif c == '(':  # consider parentheses too
            depth_paren += 1
        elif c == ')':
            depth_paren = max(0, depth_paren - 1)
        if depth_brace == 0 and depth_paren == 0 and c in ops:
            if buf:
                tokens.append(''.join(buf))
                buf = []
            tokens.append(c)
        else:
            buf.append(c)
        i += 1
    if buf:
        tokens.append(''.join(buf))
    return tokens


def _process_inline_math(expr: str) -> str:
    # 预处理：将 \\approx 转为 Unicode ≈（在分割前），并作为运算符参与分割
    pre_expr = expr.replace(r"\approx", "≈")
    # 若原始表达式包含分式或根式，则整段跳过上下标的 Unicode 转换
    skip_subsup_unicode = ("\\frac" in expr) or ("\\sqrt" in expr)
    # Split by top-level ops;仅在需要时保留 $ 包裹
    parts = _split_top_level(pre_expr)
    out: List[str] = []
    for p in parts:
        if len(p) == 1 and p in "=<>+-≈/\\":
            out.append(p)
        else:
            # Split out \text segments to plain text outside math
            segs = _split_off_text_commands(p)
            for kind, content in segs:
                if not content:
                    continue
                if kind == 'text':
                    out.append(content)
                else:
                    cleaned = _process_operand_token(content, skip_subsup_unicode=skip_subsup_unicode)
                    has_root = ('√(' in cleaned) or ('\\sqrt' in cleaned)
                    has_frac = (')/(' in cleaned) or ('\\frac' in cleaned)
                    has_raw_subsup = bool(re.search(r'[_^]', cleaned))
                    if has_root or has_frac or has_raw_subsup:
                        out.append(f'${cleaned}$')
                    else:
                        out.append(cleaned)
    return ''.join(out)


def _process_display_math(expr: str) -> str:
    # Similar to inline, but allow interleaving plain text and $$...$$ chunks
    pre_expr = expr.replace(r"\approx", "≈")
    skip_subsup_unicode = ("\\frac" in expr) or ("\\sqrt" in expr)
    segs = _split_off_text_commands(pre_expr)
    out: List[str] = []
    for kind, content in segs:
        if not content:
            continue
        if kind == 'text':
            out.append(content)
        else:
            cleaned = _process_operand_token(content, skip_subsup_unicode=skip_subsup_unicode)
            has_root = ('√(' in cleaned) or ('\\sqrt' in cleaned)
            has_frac = (')/(' in cleaned) or ('\\frac' in cleaned)
            has_raw_subsup = bool(re.search(r'[_^]', cleaned))
            if has_root or has_frac or has_raw_subsup:
                out.append('$$' + cleaned + '$$')
            else:
                out.append(cleaned)
    return ''.join(out)


def transform_formulas(text: str) -> str:
    # Scan text and replace $...$ and $$...$$ blocks
    res: List[str] = []
    i = 0
    L = len(text)
    while i < L:
        if text[i] == '$':
            # $$ or $
            if i + 1 < L and text[i + 1] == '$':
                # display math
                j = i + 2
                end = text.find('$$', j)
                if end != -1:
                    inner = text[j:end]
                    processed = _process_display_math(inner)
                    res.append(processed)
                    i = end + 2
                    continue
            else:
                # inline math
                j = i + 1
                # find next unescaped $
                while j < L:
                    if text[j] == '$' and text[j - 1] != '\\':
                        break
                    j += 1
                if j < L and text[j] == '$':
                    inner = text[i + 1:j]
                    res.append(_process_inline_math(inner))
                    i = j + 1
                    continue
        res.append(text[i])
        i += 1
    s = ''.join(res)
    # Fallback normalization (handles leftovers like m/s$^2$ or $₂$):
    # 1) $^d$ or $_d$ -> Unicode
    s = re.sub(r"\$\s*\^(\d)\s*\$", lambda m: SUP_DIGITS[m.group(1)], s)
    s = re.sub(r"\$\s*_\s*\(?\s*(\d)\s*\)?\s*\$", lambda m: SUB_DIGITS[m.group(1)], s)
    # 2) Remove $ around a single already-unicode superscript/subscript char
    s = re.sub(r"\$([⁰¹²³⁴⁵⁶⁷⁸⁹₀₁₂₃₄₅₆₇₈₉])\$", r"\1", s)
    # 3) If inside $...$ there are Unicode sub/sup digits, but we decided to keep $, revert them to plain forms
    def revert_unicode_in_math(m: re.Match) -> str:
        inner = m.group(1)
        # If contains any Unicode sub/sup digits, revert them
        if re.search(r"[⁰¹²³⁴⁵⁶⁷⁸⁹₀₁₂₃₄₅₆₇₈₉]", inner):
            # Simple revert: replace superscript/subscript digits back to ^d / _d
            rev = inner
            for d,u in SUP_DIGITS.items():
                rev = rev.replace(u, f'^{d}')
            for d,u in SUB_DIGITS.items():
                rev = rev.replace(u, f'_{d}')
            return f'${rev}$'
        return m.group(0)
    s = re.sub(r"\$([^$]+)\$", revert_unicode_in_math, s)
    return s


def parse_args() -> argparse.Namespace:
    app_dir = Path(__file__).resolve().parent
    parser = argparse.ArgumentParser(description="Process pptx_txt/*.txt -> TXT/*.txt with math normalization")
    parser.add_argument("--in-dir", default=str(app_dir / "pptx_txt"), help="Directory containing source .txt files")
    parser.add_argument("--out-dir", default=str(app_dir / "TXT"), help="Output directory for processed .txt files")
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    in_dir = Path(args.in_dir)
    out_dir = Path(args.out_dir)

    files = [p for p in in_dir.glob("*.txt") if p.is_file()]
    if not files:
        print(f"[Warn] No txt files found in: {in_dir}")
        return

    for f in sorted(files):
        text = read_text(f)
        transformed = transform_formulas(text)
        out_path = out_dir / f.name
        write_text(out_path, transformed)
        print(f"[OK] {out_path}")


if __name__ == "__main__":
    main()


