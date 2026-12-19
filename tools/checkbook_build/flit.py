"""Find the string literals of an Excel formula and decide which ones are text shown to the reader (output) and which are
comparison values, lookup keys, format codes or link targets (must stay English)."""
import re

SKIP_ARGS = {  # function -> argument positions (0-based) whose literals are NOT output text
    'TEXT': {1}, 'HYPERLINK': {0}, 'MATCH': {0}, 'VLOOKUP': {0}, 'HLOOKUP': {0}, 'COUNTIF': {1}, 'SUMIF': {1}, 'AVERAGEIF': {1},
    'COUNTIFS': {1, 3, 5, 7}, 'SUMIFS': {2, 4, 6, 8}, 'SEARCH': {0}, 'FIND': {0}, 'SUBSTITUTE': {1, 2}, 'INDIRECT': {0},
    'ISNUMBER': {0}, 'EXACT': {0, 1}, 'LEFT': {0}, 'RIGHT': {0}, 'MID': {0}, 'LEN': {0}, 'N': {0}, 'VALUE': {0}, 'TRIM': {0},
}

def literals(f):
    """yield (start, end, text, is_output) for every "..." literal of formula f (f without the leading '=')."""
    stack = []  # [function name, argument index]
    i, n = 0, len(f)
    out = []
    while i < n:
        ch = f[i]
        if ch == '"':
            j = i + 1; buf = []
            while j < n:
                if f[j] == '"':
                    if j + 1 < n and f[j + 1] == '"': buf.append('"'); j += 2; continue
                    break
                buf.append(f[j]); j += 1
            text = ''.join(buf)
            prev = f[:i].rstrip()[-1:] if f[:i].rstrip() else ''
            nxt = f[j + 1:].lstrip()[:1]
            is_cmp = prev in ('=', '<', '>') or nxt in ('=', '<', '>')
            ctx = stack[-1] if stack else None
            skip = ctx is not None and ctx[0] in SKIP_ARGS and ctx[1] in SKIP_ARGS[ctx[0]]
            out.append((i, j + 1, text, not is_cmp and not skip))
            i = j + 1; continue
        if ch == '(':
            m = re.search(r'([A-Z][A-Z0-9.]*)\s*$', f[:i])
            stack.append([m.group(1) if m else '', 0])
        elif ch == ')':
            if stack: stack.pop()
        elif ch == ',' and stack:
            stack[-1][1] += 1
        elif ch == '{':  # array constant: treat as comparison data
            k = f.find('}', i); out.extend((a.start() + i, a.end() + i, a.group(1), False) for a in re.finditer(r'"([^"]*)"', f[i:k + 1])); i = k + 1; continue
        i += 1
    return out

def replace_outputs(f, repl):
    """repl(text) -> replacement expression or None. Returns new formula and the list of replaced texts."""
    parts, last, done = [], 0, []
    for s, e, text, is_out in literals(f):
        if not is_out: continue
        r = repl(text)
        if r is None: continue
        parts.append(f[last:s]); parts.append(r); last = e; done.append(text)
    parts.append(f[last:])
    return ''.join(parts), done
