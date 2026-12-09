'''极简 Excel 公式求值器（只覆盖本仓库打分表用到的公式子集）。

用途：证明 templates/ 与 examples/ 里的加权总分单元格是活公式而不是硬编码数值，
并且在没有 Excel 的环境下也能把公式求值到与示例期望总分一致的结果。

支持的语法：
  数字、字符串（双引号）、单元格引用（A1 / $B$4 / Sheet!A1 / 'Sheet Name'!$A$1）、
  区域引用（A1:B2）、运算符（+ - * / ^ & = <> < > <= >= 及一元负号）、
  函数（SUM、COUNT、COUNTA、ROUND、ABS、IF、SUMPRODUCT、MAX、MIN、AND、OR）。

设计取舍：这是评估用的最小实现，不追求兼容 Excel 全语法；
任何未覆盖的语法都会抛 FormulaError，而不是静默返回错误结果。
'''

from decimal import Decimal, ROUND_HALF_UP

from openpyxl.utils import column_index_from_string, get_column_letter


class FormulaError(Exception):
    pass


OPERATORS = ('<>', '<=', '>=', '=', '<', '>', '+', '-', '*', '/', '^', '&', '(', ')', ',', '%')


def _is_cell_ref(text):
    i = 0
    n = len(text)
    if i < n and text[i] == '$':
        i += 1
    start = i
    while i < n and text[i].isalpha():
        i += 1
    if i == start or i - start > 3:
        return False
    if i < n and text[i] == '$':
        i += 1
    start = i
    while i < n and text[i].isdigit():
        i += 1
    return i > start and i == n


def _split_ref(text):
    if ':' in text:
        left, right = text.split(':', 1)
        return left, right
    return text, None


def _col_of(a1):
    letters = ''
    for ch in a1:
        if ch == '$':
            continue
        if ch.isalpha():
            letters += ch
        else:
            break
    return column_index_from_string(letters)


def _row_of(a1):
    digits = ''
    for ch in a1:
        if ch.isdigit():
            digits += ch
    return int(digits)


def _read_ref(src, i):
    n = len(src)
    j = i
    if j < n and src[j] == '$':
        j += 1
    while j < n and src[j].isalpha():
        j += 1
    if j < n and src[j] == '$':
        j += 1
    while j < n and src[j].isdigit():
        j += 1
    first = src[i:j]
    if j < n and src[j] == ':':
        j += 1
        k = j
        if k < n and src[k] == '$':
            k += 1
        while k < n and src[k].isalpha():
            k += 1
        if k < n and src[k] == '$':
            k += 1
        while k < n and src[k].isdigit():
            k += 1
        second = src[j:k]
        return first + ':' + second, k
    return first, j


def tokenize(src):
    tokens = []
    i = 0
    n = len(src)
    while i < n:
        ch = src[i]
        if ch in ' \t\r\n':
            i += 1
            continue
        if ch == '"':
            j = i + 1
            buf = []
            while j < n:
                if src[j] == '"':
                    if j + 1 < n and src[j + 1] == '"':
                        buf.append('"')
                        j += 2
                        continue
                    break
                buf.append(src[j])
                j += 1
            tokens.append(('str', ''.join(buf)))
            i = j + 1
            continue
        if ch == "'":
            j = i + 1
            buf = []
            while j < n:
                if src[j] == "'":
                    if j + 1 < n and src[j + 1] == "'":
                        buf.append("'")
                        j += 2
                        continue
                    break
                buf.append(src[j])
                j += 1
            sheet = ''.join(buf)
            j += 1
            if j >= n or src[j] != '!':
                raise FormulaError('quoted sheet name must be followed by !')
            j += 1
            ref, j = _read_ref(src, j)
            tokens.append(('ref', (sheet, ref)))
            i = j
            continue
        if ch.isalpha() or ch == '_' or ch == '$':
            j = i
            while j < n and (src[j].isalnum() or src[j] in '_$'):
                j += 1
            word = src[i:j]
            if j < n and src[j] == '(':
                tokens.append(('func', word.upper()))
                i = j
                continue
            if j < n and src[j] == '!':
                ref, j2 = _read_ref(src, j + 1)
                tokens.append(('ref', (word, ref)))
                i = j2
                continue
            if not _is_cell_ref(word):
                raise FormulaError('unsupported identifier: ' + word)
            ref, j2 = _read_ref(src, i)
            tokens.append(('ref', (None, ref)))
            i = j2
            continue
        if ch.isdigit() or (ch == '.' and i + 1 < n and src[i + 1].isdigit()):
            j = i
            while j < n and (src[j].isdigit() or src[j] == '.'):
                j += 1
            text = src[i:j]
            tokens.append(('num', float(text) if '.' in text else int(text)))
            i = j
            continue
        for op in OPERATORS:
            if src.startswith(op, i):
                tokens.append(('op', op))
                i += len(op)
                break
        else:
            raise FormulaError('unsupported character: ' + ch)
    return tokens


class Parser:
    def __init__(self, tokens):
        self.tokens = tokens
        self.pos = 0

    def peek(self):
        if self.pos < len(self.tokens):
            return self.tokens[self.pos]
        return (None, None)

    def next(self):
        tok = self.peek()
        self.pos += 1
        return tok

    def accept_op(self, op):
        t, v = self.peek()
        if t == 'op' and v == op:
            self.pos += 1
            return True
        return False

    def expect_op(self, op):
        if not self.accept_op(op):
            raise FormulaError('expected ' + op + ' near token ' + str(self.pos))

    def parse(self):
        node = self.expr()
        if self.pos != len(self.tokens):
            raise FormulaError('trailing tokens at ' + str(self.pos))
        return node

    def expr(self):
        node = self.concat()
        while True:
            t, v = self.peek()
            if t == 'op' and v in ('=', '<>', '<', '>', '<=', '>='):
                self.next()
                node = ('bin', v, node, self.concat())
            else:
                return node

    def concat(self):
        node = self.addsub()
        while self.accept_op('&'):
            node = ('bin', '&', node, self.addsub())
        return node

    def addsub(self):
        node = self.muldiv()
        while True:
            t, v = self.peek()
            if t == 'op' and v in ('+', '-'):
                self.next()
                node = ('bin', v, node, self.muldiv())
            else:
                return node

    def muldiv(self):
        node = self.unary()
        while True:
            t, v = self.peek()
            if t == 'op' and v in ('*', '/'):
                self.next()
                node = ('bin', v, node, self.unary())
            else:
                return node

    def unary(self):
        if self.accept_op('-'):
            return ('neg', self.unary())
        if self.accept_op('+'):
            return self.unary()
        return self.power()

    def power(self):
        node = self.primary()
        if self.accept_op('^'):
            return ('bin', '^', node, self.unary())
        return node

    def primary(self):
        t, v = self.next()
        if t == 'num':
            return ('num', v)
        if t == 'str':
            return ('str', v)
        if t == 'ref':
            return ('ref', v)
        if t == 'func':
            args = []
            self.expect_op('(')
            if not self.accept_op(')'):
                while True:
                    args.append(self.expr())
                    if self.accept_op(','):
                        continue
                    self.expect_op(')')
                    break
            return ('func', v, args)
        if t == 'op' and v == '(':
            node = self.expr()
            self.expect_op(')')
            return node
        raise FormulaError('unexpected token: ' + str((t, v)))


def _to_number(value):
    if value is None:
        return 0.0
    if isinstance(value, bool):
        return 1.0 if value else 0.0
    if isinstance(value, (int, float)):
        return float(value)
    if isinstance(value, str):
        try:
            return float(value.strip())
        except ValueError:
            raise FormulaError('not a number: ' + value)
    raise FormulaError('not a number: ' + str(value))


def _flatten(values):
    out = []
    for value in values:
        if isinstance(value, list):
            out.extend(_flatten(value))
        else:
            out.append(value)
    return out


def _round_half_up(value, digits):
    quant = Decimal(1).scaleb(-int(digits))
    return float(Decimal(repr(float(value))).quantize(quant, rounding=ROUND_HALF_UP))


class Evaluator:
    def __init__(self, workbook):
        self.wb = workbook
        self.memo = {}
        self.stack = set()

    def eval_formula(self, formula, default_sheet):
        src = formula[1:] if formula.startswith('=') else formula
        node = Parser(tokenize(src)).parse()
        return self.eval_node(node, default_sheet)

    def eval_node(self, node, sheet):
        kind = node[0]
        if kind == 'num':
            return node[1]
        if kind == 'str':
            return node[1]
        if kind == 'neg':
            return -_to_number(self.eval_node(node[1], sheet))
        if kind == 'bin':
            left = self.eval_node(node[2], sheet)
            right = self.eval_node(node[3], sheet)
            return self._binary(node[1], left, right)
        if kind == 'ref':
            ref_sheet, ref = node[1]
            target = ref_sheet if ref_sheet else sheet
            return self.resolve(target, ref)
        if kind == 'func':
            return self.call(node[1], node[2], sheet)
        raise FormulaError('unknown node: ' + str(node))

    def _binary(self, op, left, right):
        if op == '&':
            return ('' if left is None else str(left)) + ('' if right is None else str(right))
        if op in ('=', '<>', '<', '>', '<=', '>='):
            if isinstance(left, str) or isinstance(right, str):
                lv = ('' if left is None else str(left)).lower()
                rv = ('' if right is None else str(right)).lower()
            else:
                lv = _to_number(left)
                rv = _to_number(right)
            if op == '=':
                return lv == rv
            if op == '<>':
                return lv != rv
            if op == '<':
                return lv < rv
            if op == '>':
                return lv > rv
            if op == '<=':
                return lv <= rv
            return lv >= rv
        lnum = _to_number(left)
        rnum = _to_number(right)
        if op == '+':
            return lnum + rnum
        if op == '-':
            return lnum - rnum
        if op == '*':
            return lnum * rnum
        if op == '/':
            if rnum == 0:
                raise FormulaError('division by zero')
            return lnum / rnum
        if op == '^':
            return lnum ** rnum
        raise FormulaError('unsupported operator: ' + op)

    def resolve(self, sheet, ref):
        first, second = _split_ref(ref)
        if second is None:
            return self.cell_value(sheet, first)
        c1 = _col_of(first)
        r1 = _row_of(first)
        c2 = _col_of(second)
        r2 = _row_of(second)
        out = []
        for row in range(min(r1, r2), max(r1, r2) + 1):
            for col in range(min(c1, c2), max(c1, c2) + 1):
                out.append(self.cell_value(sheet, get_column_letter(col) + str(row)))
        return out

    def cell_value(self, sheet, a1):
        key = (sheet, a1)
        if key in self.memo:
            return self.memo[key]
        if key in self.stack:
            raise FormulaError('circular reference at ' + sheet + '!' + a1)
        ws = self.wb[sheet]
        raw = ws[a1].value
        if isinstance(raw, str) and raw.startswith('='):
            self.stack.add(key)
            try:
                value = self.eval_formula(raw, sheet)
            finally:
                self.stack.discard(key)
        else:
            value = raw
        self.memo[key] = value
        return value

    def call(self, name, argnodes, sheet):
        if name == 'IF':
            cond = self.eval_node(argnodes[0], sheet)
            truth = bool(cond) if isinstance(cond, bool) else _to_number(cond) != 0
            if truth:
                return self.eval_node(argnodes[1], sheet)
            if len(argnodes) > 2:
                return self.eval_node(argnodes[2], sheet)
            return False
        args = [self.eval_node(node, sheet) for node in argnodes]
        if name == 'SUM':
            total = 0.0
            for value in _flatten(args):
                if isinstance(value, bool) or value is None:
                    continue
                if isinstance(value, (int, float)):
                    total += float(value)
            return total
        if name == 'COUNT':
            count = 0
            for value in _flatten(args):
                if isinstance(value, bool) or value is None:
                    continue
                if isinstance(value, (int, float)):
                    count += 1
            return count
        if name == 'COUNTA':
            return len([v for v in _flatten(args) if v is not None and v != ''])
        if name == 'ROUND':
            return _round_half_up(_to_number(args[0]), int(_to_number(args[1])))
        if name == 'ABS':
            return abs(_to_number(args[0]))
        if name == 'MAX':
            return max(_to_number(v) for v in _flatten(args) if isinstance(v, (int, float)) and not isinstance(v, bool))
        if name == 'MIN':
            return min(_to_number(v) for v in _flatten(args) if isinstance(v, (int, float)) and not isinstance(v, bool))
        if name == 'AND':
            return all(bool(v) for v in _flatten(args))
        if name == 'OR':
            return any(bool(v) for v in _flatten(args))
        if name == 'SUMPRODUCT':
            return self._sumproduct(args)
        raise FormulaError('unsupported function: ' + name)

    def _sumproduct(self, args):
        arrays = []
        for arg in args:
            if isinstance(arg, list):
                arrays.append(arg)
            else:
                arrays.append([arg])
        size = len(arrays[0])
        for arr in arrays:
            if len(arr) != size:
                raise FormulaError('SUMPRODUCT dimension mismatch')
        total = 0.0
        for idx in range(size):
            product = 1.0
            for arr in arrays:
                product *= _to_number(arr[idx])
            total += product
        return total


def evaluate_cell(workbook, sheet, address):
    '''读回单元格原始值：公式串则求值，常量则原样返回。'''
    evaluator = Evaluator(workbook)
    raw = workbook[sheet][address].value
    if isinstance(raw, str) and raw.startswith('='):
        return evaluator.eval_formula(raw, sheet), raw
    return raw, raw
