"""A small evaluator for the subset of Excel formulas the Speedrun sheet uses.

LibreOffice cannot run LAMBDA, LET or REDUCE, and Excel is not available in the
test machine, so tests/check.py runs the LAMBDA formulas stored in the .xlsx
through this evaluator instead. It follows Excel's rules where they matter
here: "=" on text ignores case, FIND is case-sensitive and gives #VALUE! when
nothing is found, IF only evaluates the branch it picks, arrays broadcast like
Excel's (a single row or column stretches), and REDUCE walks an array in row
order. It is a check of the formula logic, not a proof that Excel agrees.
"""

import re


class XlError(Exception):
    def __init__(self, code):
        super().__init__(code)
        self.code = code

    def __repr__(self):
        return self.code


class Arr:
    """2-D array (list of rows)."""

    def __init__(self, rows):
        self.rows = [list(r) for r in rows]

    @property
    def shape(self):
        return len(self.rows), len(self.rows[0])

    def flat(self):
        return [v for r in self.rows for v in r]

    def __repr__(self):
        return f"Arr({self.rows})"


class Lam:
    def __init__(self, params, body, env):
        self.params, self.body, self.env = params, body, env

    def call(self, ev, args):
        if len(args) != len(self.params):
            raise XlError("#VALUE!")
        env = dict(self.env)
        env.update(zip(self.params, args))
        return ev.eval(self.body, env)


# ---------------- tokenizer and parser ----------------
TOKEN = re.compile(r"""
    (?P<ws>\s+)
  | (?P<str>"(?:[^"]|"")*")
  | (?P<num>\d+(?:\.\d+)?)
  | (?P<ref>(?:[A-Za-z_][A-Za-z0-9_]*!)?\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?(?![A-Za-z0-9_(]))
  | (?P<name>[A-Za-z_][A-Za-z0-9_.]*)
  | (?P<op><=|>=|<>|[-+*/&=<>(),{};])
""", re.X)


def tokenize(s):
    out, i = [], 0
    while i < len(s):
        m = TOKEN.match(s, i)
        if not m:
            raise SyntaxError(f"bad formula near: {s[i:i + 20]!r}")
        i = m.end()
        kind = m.lastgroup
        if kind != "ws":
            out.append((kind, m.group()))
    return out


class Parser:
    PREC = {"=": 1, "<>": 1, "<": 1, ">": 1, "<=": 1, ">=": 1, "&": 2, "+": 3, "-": 3, "*": 4, "/": 4}

    def __init__(self, text):
        text = text.lstrip("=")
        text = text.replace("_xlfn.", "").replace("_xlpm.", "").replace("_xlws.", "")
        self.toks = tokenize(text)
        self.i = 0

    def peek(self):
        return self.toks[self.i] if self.i < len(self.toks) else (None, None)

    def take(self, val=None):
        tok = self.peek()
        if val is not None and tok[1] != val:
            raise SyntaxError(f"expected {val}, got {tok}")
        self.i += 1
        return tok

    def parse(self):
        node = self.expr(0)
        if self.i != len(self.toks):
            raise SyntaxError(f"leftover tokens {self.toks[self.i:]}")
        return node

    def expr(self, minp):
        left = self.unary()
        while True:
            kind, val = self.peek()
            if kind != "op" or val not in self.PREC or self.PREC[val] < minp:
                return left
            self.take()
            right = self.expr(self.PREC[val] + 1)
            left = ("bin", val, left, right)

    def unary(self):
        kind, val = self.peek()
        if kind == "op" and val == "-":
            self.take()
            return ("neg", self.unary())
        if kind == "op" and val == "+":
            self.take()
            return self.unary()
        return self.atom()

    def atom(self):
        kind, val = self.take()
        if kind == "num":
            return ("num", float(val))
        if kind == "str":
            return ("str", val[1:-1].replace('""', '"'))
        if kind == "ref":
            return ("ref", val.replace("$", ""))
        if kind == "op" and val == "(":
            e = self.expr(0)
            self.take(")")
            return e
        if kind == "op" and val == "{":
            rows, row = [], []
            while True:
                row.append(self.expr(0))
                k, v = self.take()
                if v == ",":
                    continue
                if v == ";":
                    rows.append(row)
                    row = []
                    continue
                if v == "}":
                    rows.append(row)
                    return ("arrc", rows)
                raise SyntaxError("bad array constant")
        if kind == "name":
            up = val.upper()
            if up in ("TRUE", "FALSE") and self.peek()[1] != "(":
                return ("bool", up == "TRUE")
            if self.peek()[1] == "(":
                self.take("(")
                args = []
                if self.peek()[1] != ")":
                    while True:
                        args.append(self.expr(0))
                        if self.peek()[1] == ",":
                            self.take()
                            continue
                        break
                self.take(")")
                return ("call", val, args)
            return ("name", val)
        raise SyntaxError(f"unexpected {kind} {val}")


# ---------------- evaluator ----------------
def col_num(letters):
    n = 0
    for ch in letters:
        n = n * 26 + ord(ch) - 64
    return n


class Range:
    def __init__(self, sheet, r1, c1, r2, c2):
        self.sheet, self.r1, self.c1, self.r2, self.c2 = sheet, r1, c1, r2, c2


def text_of(v):
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, float):
        return str(int(v)) if v == int(v) else repr(v)
    if isinstance(v, int):
        return str(v)
    if v is None:
        return ""
    return v


def num_of(v):
    if isinstance(v, bool):
        return 1.0 if v else 0.0
    if isinstance(v, (int, float)):
        return float(v)
    if v is None or v == "":
        return 0.0
    try:
        return float(v)
    except ValueError:
        raise XlError("#VALUE!")


def truth(v):
    if isinstance(v, bool):
        return v
    if isinstance(v, (int, float)):
        return v != 0
    if v is None:
        return False
    raise XlError("#VALUE!")


def compare(op, a, b):
    def rank(v):
        if v is None:
            return 0
        if isinstance(v, bool):
            return 3
        if isinstance(v, (int, float)):
            return 1
        return 2
    a = "" if a is None and isinstance(b, str) else a
    b = "" if b is None and isinstance(a, str) else b
    a = 0.0 if a is None else a
    b = 0.0 if b is None else b
    ra, rb = rank(a), rank(b)
    if ra != rb:
        x, y = ra, rb
    elif ra == 2:
        x, y = a.lower(), b.lower()
    else:
        x, y = a, b
    return {"=": x == y, "<>": x != y, "<": x < y, ">": x > y, "<=": x <= y, ">=": x >= y}[op]


class Evaluator:
    def __init__(self, sheets, names):
        """sheets: {name: {(row, col): value}}, names: {NAME: formula text}"""
        self.sheets = sheets
        self.names = {k.upper(): v for k, v in names.items()}
        self.cache = {}
        self.current_sheet = None

    # values -----------------------------------------------------------
    def range_values(self, rg):
        data = self.sheets[rg.sheet]
        return Arr([[data.get((r, c)) for c in range(rg.c1, rg.c2 + 1)] for r in range(rg.r1, rg.r2 + 1)])

    def deref(self, v):
        if isinstance(v, Range):
            if v.r1 == v.r2 and v.c1 == v.c2:
                return self.sheets[v.sheet].get((v.r1, v.c1))
            return self.range_values(v)
        return v

    def parse_ref(self, text):
        sheet = self.current_sheet
        if "!" in text:
            sheet, text = text.split("!")
        parts = text.split(":")
        cells = []
        for p in parts:
            m = re.match(r"([A-Z]+)(\d+)", p)
            cells.append((int(m.group(2)), col_num(m.group(1))))
        if len(cells) == 1:
            cells.append(cells[0])
        return Range(sheet, cells[0][0], cells[0][1], cells[1][0], cells[1][1])

    def named(self, name):
        key = name.upper()
        if key not in self.names:
            raise XlError("#NAME?")
        if key not in self.cache:
            node = Parser(self.names[key]).parse()
            self.cache[key] = self.eval(node, {}, keep_range=True)
        return self.cache[key]

    # elementwise ------------------------------------------------------
    def lift(self, fn, *args):
        args = [self.deref(a) for a in args]
        arrs = [a for a in args if isinstance(a, Arr)]
        if not arrs:
            bad = next((v for v in args if isinstance(v, XlError)), None)
            if bad is not None:
                return bad
            try:
                return fn(*args)
            except XlError as e:
                return e
        h = max(a.shape[0] for a in arrs)
        w = max(a.shape[1] for a in arrs)

        def at(a, i, j):
            if not isinstance(a, Arr):
                return a
            ah, aw = a.shape
            if (ah != 1 and i >= ah) or (aw != 1 and j >= aw):
                return XlError("#N/A")
            return a.rows[0 if ah == 1 else i][0 if aw == 1 else j]

        out = []
        for i in range(h):
            row = []
            for j in range(w):
                vals = [at(a, i, j) for a in args]
                bad = next((v for v in vals if isinstance(v, XlError)), None)
                if bad is not None:
                    row.append(bad)
                    continue
                try:
                    row.append(fn(*vals))
                except XlError as e:
                    row.append(e)
            out.append(row)
        return Arr(out)

    def scalar(self, v):
        v = self.deref(v)
        if isinstance(v, Arr):
            v = v.rows[0][0]
        if isinstance(v, XlError):
            raise v
        return v

    # main -------------------------------------------------------------
    def eval(self, node, env, keep_range=False):
        kind = node[0]
        if kind == "num":
            return node[1]
        if kind == "str":
            return node[1]
        if kind == "bool":
            return node[1]
        if kind == "arrc":
            return Arr([[self.scalar(self.eval(e, env)) for e in row] for row in node[1]])
        if kind == "ref":
            rg = self.parse_ref(node[1])
            return rg if keep_range else self.deref(rg)
        if kind == "name":
            if node[1] in env:
                return env[node[1]]
            v = self.named(node[1])
            return v if keep_range else self.deref(v)
        if kind == "neg":
            return self.lift(lambda a: -num_of(a), self.eval(node[1], env))
        if kind == "bin":
            op, a, b = node[1], self.eval(node[2], env), self.eval(node[3], env)
            if op == "&":
                return self.lift(lambda x, y: text_of(x) + text_of(y), a, b)
            if op in ("+", "-", "*", "/"):
                def arith(x, y, op=op):
                    x, y = num_of(x), num_of(y)
                    if op == "/" and y == 0:
                        raise XlError("#DIV/0!")
                    return {"+": x + y, "-": x - y, "*": x * y, "/": x / y if y else 0}[op]
                return self.lift(arith, a, b)
            return self.lift(lambda x, y: compare(op, x, y), a, b)
        if kind == "call":
            return self.call(node[1].upper(), node[2], env, node[1])
        raise ValueError(kind)

    def call(self, fn, args, env, raw_name):
        E = lambda n, keep=False: self.eval(args[n], env, keep)  # noqa: E731
        if fn == "LAMBDA":
            params = [a[1] for a in args[:-1]]
            return Lam(params, args[-1], env)
        if fn == "LET":
            env = dict(env)
            for k in range(0, len(args) - 1, 2):
                env[args[k][1]] = self.eval(args[k + 1], env)
            return self.eval(args[-1], env)
        if fn == "IF":
            c = self.scalar(E(0))
            if truth(c):
                return E(1)
            return E(2) if len(args) > 2 else False
        if fn == "AND":
            vals = []
            for k in range(len(args)):
                v = self.deref(E(k))
                vals.extend(v.flat() if isinstance(v, Arr) else [v])
            for v in vals:
                if isinstance(v, XlError):
                    raise v
            return all(truth(v) for v in vals)
        if fn == "OR":
            vals = []
            for k in range(len(args)):
                v = self.deref(E(k))
                vals.extend(v.flat() if isinstance(v, Arr) else [v])
            for v in vals:
                if isinstance(v, XlError):
                    raise v
            return any(truth(v) for v in vals)
        if fn == "NOT":
            return not truth(self.scalar(E(0)))
        if fn == "ISNUMBER":
            v = self.deref(E(0))
            test = lambda x: isinstance(x, (int, float)) and not isinstance(x, bool)  # noqa: E731
            if isinstance(v, Arr):
                return Arr([[test(x) for x in row] for row in v.rows])
            return test(v)
        if fn == "FIND":
            def find(needle, hay):
                pos = text_of(hay).find(text_of(needle))
                if pos < 0:
                    raise XlError("#VALUE!")
                return float(pos + 1)
            return self.lift(find, E(0), E(1))
        if fn == "UPPER":
            return self.lift(lambda v: text_of(v).upper(), E(0))
        if fn == "LEN":
            return self.lift(lambda v: float(len(text_of(v))), E(0))
        if fn == "MID":
            return self.lift(lambda s, a, n: text_of(s)[int(num_of(a)) - 1:int(num_of(a)) - 1 + int(num_of(n))],
                             E(0), E(1), E(2))
        if fn == "MIN":
            vals = []
            for k in range(len(args)):
                v = self.deref(E(k))
                vals.extend(v.flat() if isinstance(v, Arr) else [v])
            return min(num_of(v) for v in vals)
        if fn == "SEQUENCE":
            n = int(num_of(self.scalar(E(0))))
            if n < 1:
                raise XlError("#CALC!")
            return Arr([[float(i + 1)] for i in range(n)])
        if fn == "CHOOSE":
            idx = self.deref(E(0))
            options = [self.scalar(E(k)) for k in range(1, len(args))]
            if isinstance(idx, Arr):
                # Measured in Excel 365 (16.0) on 2026-12-11: CHOOSE with an array of indexes gives #VALUE! for
                # any text longer than 255 characters. This is what broke the first LAMBDA engine in real Excel.
                options = [XlError("#VALUE!") if isinstance(o, str) and len(o) > 255 else o for o in options]
            return self.lift(lambda i: options[int(num_of(i)) - 1], idx)
        if fn == "HSTACK":
            parts = [self.deref(E(k)) for k in range(len(args))]
            if all(not isinstance(p, Arr) for p in parts):
                return Arr([parts])
            raise XlError("#N/A")  # only scalars are used in this workbook
        if fn == "INDEX":
            a = self.deref(E(0))
            if not isinstance(a, Arr):
                a = Arr([[a]])
            h, w = a.shape
            r = int(num_of(self.scalar(E(1))))
            if len(args) > 2:
                c = int(num_of(self.scalar(E(2))))
            elif h == 1:
                r, c = 1, r
            elif w == 1:
                c = 1
            else:
                raise XlError("#REF!")
            if not (1 <= r <= h and 1 <= c <= w):
                raise XlError("#REF!")
            v = a.rows[r - 1][c - 1]
            if isinstance(v, XlError):
                raise v
            return v
        if fn == "ROW":
            rg = E(0, True)
            return Arr([[float(r)] for r in range(rg.r1, rg.r2 + 1)]) if rg.r1 != rg.r2 else float(rg.r1)
        if fn == "COLUMN":
            rg = E(0, True)
            return Arr([[float(c) for c in range(rg.c1, rg.c2 + 1)]]) if rg.c1 != rg.c2 else float(rg.c1)
        if fn == "SUMPRODUCT":
            arrays = [self.deref(E(k)) for k in range(len(args))]
            prod = arrays[0]
            for other in arrays[1:]:
                prod = self.lift(lambda x, y: num_of(x) * num_of(y), prod, other)
            vals = prod.flat() if isinstance(prod, Arr) else [prod]
            total = 0.0
            for v in vals:
                if isinstance(v, XlError):
                    raise v
                total += v if isinstance(v, (int, float)) and not isinstance(v, bool) else 0.0
            return total
        if fn == "REDUCE":
            acc = self.deref(E(0))
            arr = self.deref(E(1))
            lam = E(2)
            for v in (arr.flat() if isinstance(arr, Arr) else [arr]):
                acc = self.deref(lam.call(self, [acc, v]))
            return acc
        if fn == "MAKEARRAY":
            h = int(num_of(self.scalar(E(0))))
            w = int(num_of(self.scalar(E(1))))
            lam = E(2)
            return Arr([[self.scalar(lam.call(self, [float(r), float(c)])) for c in range(1, w + 1)]
                        for r in range(1, h + 1)])
        # a call of a parameter or of a defined LAMBDA name
        target = env.get(raw_name)
        if target is None:
            target = self.named(raw_name)
        if isinstance(target, Lam):
            return target.call(self, [self.deref(self.eval(a, env)) for a in args])
        raise XlError("#NAME?")

    def evaluate(self, formula, sheet):
        self.current_sheet = sheet
        return self.deref(self.eval(Parser(formula).parse(), {}))
