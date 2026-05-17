import re
from enum import Enum, auto


class TokenType(Enum):
    NUMBER = auto()
    STRING = auto()
    BOOLEAN = auto()
    NULL = auto()
    IDENTIFIER = auto()
    DOT = auto()
    LBRACKET = auto()
    RBRACKET = auto()
    LPAREN = auto()
    RPAREN = auto()
    PIPE = auto()
    COMMA = auto()
    COLON = auto()
    PLUS = auto()
    MINUS = auto()
    STAR = auto()
    SLASH = auto()
    PERCENT = auto()
    EQ = auto()
    NEQ = auto()
    GT = auto()
    LT = auto()
    GTE = auto()
    LTE = auto()
    AND = auto()
    OR = auto()
    NOT = auto()
    IN = auto()
    NOT_IN = auto()
    CONTAINS = auto()
    EOF = auto()


_TOKEN_SPEC = [
    (re.compile(r"\s+"), None),
    (re.compile(r"not\s+in"), TokenType.NOT_IN),
    (re.compile(r"in\b"), TokenType.IN),
    (re.compile(r"not\b", re.IGNORECASE), TokenType.NOT),
    (re.compile(r"and\b", re.IGNORECASE), TokenType.AND),
    (re.compile(r"or\b", re.IGNORECASE), TokenType.OR),
    (re.compile(r"contains\b", re.IGNORECASE), TokenType.CONTAINS),
    (re.compile(r"true\b", re.IGNORECASE), TokenType.BOOLEAN),
    (re.compile(r"false\b", re.IGNORECASE), TokenType.BOOLEAN),
    (re.compile(r"null\b", re.IGNORECASE), TokenType.NULL),
    (re.compile(r"\"(?:[^\"\\]|\\.)*\""), TokenType.STRING),
    (re.compile(r"'(?:[^'\\]|\\.)*'"), TokenType.STRING),
    (re.compile(r"\d+\.\d+"), TokenType.NUMBER),
    (re.compile(r"\d+"), TokenType.NUMBER),
    (re.compile(r"[a-zA-Z_][a-zA-Z0-9_]*"), TokenType.IDENTIFIER),
    (re.compile(r"=="), TokenType.EQ),
    (re.compile(r"!="), TokenType.NEQ),
    (re.compile(r">="), TokenType.GTE),
    (re.compile(r"<="), TokenType.LTE),
    (re.compile(r">"), TokenType.GT),
    (re.compile(r"<"), TokenType.LT),
    (re.compile(r"\|\|"), TokenType.OR),
    (re.compile(r"&&"), TokenType.AND),
    (re.compile(r"\."), TokenType.DOT),
    (re.compile(r"\["), TokenType.LBRACKET),
    (re.compile(r"\]"), TokenType.RBRACKET),
    (re.compile(r"\("), TokenType.LPAREN),
    (re.compile(r"\)"), TokenType.RPAREN),
    (re.compile(r"\|"), TokenType.PIPE),
    (re.compile(r","), TokenType.COMMA),
    (re.compile(r":"), TokenType.COLON),
    (re.compile(r"\+"), TokenType.PLUS),
    (re.compile(r"-"), TokenType.MINUS),
    (re.compile(r"\*"), TokenType.STAR),
    (re.compile(r"/"), TokenType.SLASH),
    (re.compile(r"%"), TokenType.PERCENT),
]


class Token:
    __slots__ = ("type", "value")
    def __init__(self, type_, value=None):
        self.type = type_
        self.value = value

    def __repr__(self):
        return f"Token({self.type}, {self.value!r})"


class Tokenizer:
    def __init__(self, text: str):
        self.tokens = []
        pos = 0
        while pos < len(text):
            best = None
            for pattern, tok_type in _TOKEN_SPEC:
                m = pattern.match(text, pos)
                if m:
                    raw = m.group(0)
                    if tok_type is not None:
                        if tok_type == TokenType.NUMBER:
                            value = float(raw) if "." in raw else int(raw)
                        elif tok_type == TokenType.STRING:
                            value = raw[1:-1].replace('\\"', '"').replace("\\'", "'").replace("\\\\", "\\").replace("\\n", "\n").replace("\\t", "\t")
                        elif tok_type == TokenType.BOOLEAN:
                            value = raw.lower() == "true"
                        else:
                            value = raw
                        self.tokens.append(Token(tok_type, value))
                    best = len(raw)
                    break
            if best is None:
                raise SyntaxError(f"Unexpected character at position {pos}: {text[pos]!r}")
            pos += best
        self.tokens.append(Token(TokenType.EOF))
        self.idx = 0

    def peek(self):
        return self.tokens[self.idx]

    def advance(self):
        tok = self.tokens[self.idx]
        self.idx += 1
        return tok

    def expect(self, *types):
        tok = self.peek()
        if tok.type not in types:
            got = tok.type.name if tok.type else "EOF"
            expected = ", ".join(t.name for t in types)
            raise SyntaxError(f"Expected {expected}, got {got} ({tok.value!r})")
        return self.advance()

    def match(self, *types):
        if self.peek().type in types:
            return self.advance()
        return None


class ASTNode:
    pass

class NumberLiteral(ASTNode):
    __slots__ = ("value",)
    def __init__(self, value): self.value = value
    def __repr__(self): return f"Number({self.value})"

class StringLiteral(ASTNode):
    __slots__ = ("value",)
    def __init__(self, value): self.value = value
    def __repr__(self): return f"String({self.value!r})"

class BooleanLiteral(ASTNode):
    __slots__ = ("value",)
    def __init__(self, value): self.value = value
    def __repr__(self): return f"Bool({self.value})"

class NullLiteral(ASTNode):
    def __repr__(self): return "Null"

class Identifier(ASTNode):
    __slots__ = ("name",)
    def __init__(self, name): self.name = name
    def __repr__(self): return f"Ident({self.name})"

class PathAccess(ASTNode):
    __slots__ = ("base", "parts")
    def __init__(self, base, parts=None):
        self.base = base
        self.parts = parts or []

class GetAttr(ASTNode):
    __slots__ = ("obj", "name")
    def __init__(self, obj, name):
        self.obj = obj
        self.name = name
    def __repr__(self): return f"GetAttr({self.obj}, {self.name})"

class GetItem(ASTNode):
    __slots__ = ("obj", "index")
    def __init__(self, obj, index):
        self.obj = obj
        self.index = index
    def __repr__(self): return f"GetItem({self.obj}, {self.index})"

class Call(ASTNode):
    __slots__ = ("func", "args")
    def __init__(self, func, args):
        self.func = func
        self.args = args
    def __repr__(self): return f"Call({self.func}, {self.args})"

class Filter(ASTNode):
    __slots__ = ("expr", "filters")
    def __init__(self, expr, filters=None):
        self.expr = expr
        self.filters = filters or []

class FilterDef(ASTNode):
    __slots__ = ("name", "args")
    def __init__(self, name, args=None):
        self.name = name
        self.args = args or []

class UnaryOp(ASTNode):
    __slots__ = ("op", "expr")
    def __init__(self, op, expr):
        self.op = op
        self.expr = expr
    def __repr__(self): return f"Unary({self.op}, {self.expr})"

class BinOp(ASTNode):
    __slots__ = ("left", "op", "right")
    def __init__(self, left, op, right):
        self.left = left
        self.op = op
        self.right = right
    def __repr__(self): return f"BinOp({self.left} {self.op} {self.right})"


class Parser:
    def __init__(self, tokens):
        self.t = tokens

    def parse(self):
        return self._expression()

    def _expression(self):
        return self._filter_expr()

    def _filter_expr(self):
        expr = self._logical_or()
        filters = []
        while self.t.match(TokenType.PIPE):
            name = self.t.expect(TokenType.IDENTIFIER).value
            args = []
            if self.t.match(TokenType.LPAREN):
                if not self.t.peek().type == TokenType.RPAREN:
                    args.append(self._expression())
                    while self.t.match(TokenType.COMMA):
                        args.append(self._expression())
                self.t.expect(TokenType.RPAREN)
            filters.append(FilterDef(name, args))
        if filters:
            return Filter(expr, filters)
        return expr

    def _logical_or(self):
        expr = self._logical_and()
        while self.t.match(TokenType.OR):
            right = self._logical_and()
            expr = BinOp(expr, "or", right)
        return expr

    def _logical_and(self):
        expr = self._comparison()
        while self.t.match(TokenType.AND):
            right = self._comparison()
            expr = BinOp(expr, "and", right)
        return expr

    def _comparison(self):
        expr = self._addition()
        while True:
            tok = self.t.peek()
            if tok.type in (TokenType.EQ, TokenType.NEQ, TokenType.GT, TokenType.LT, TokenType.GTE, TokenType.LTE, TokenType.IN, TokenType.NOT_IN, TokenType.CONTAINS):
                self.t.advance()
                right = self._addition()
                expr = BinOp(expr, tok.value, right)
            else:
                break
        return expr

    def _addition(self):
        expr = self._multiplication()
        while True:
            tok = self.t.peek()
            if tok.type in (TokenType.PLUS, TokenType.MINUS):
                self.t.advance()
                right = self._multiplication()
                expr = BinOp(expr, tok.value, right)
            else:
                break
        return expr

    def _multiplication(self):
        expr = self._unary()
        while True:
            tok = self.t.peek()
            if tok.type in (TokenType.STAR, TokenType.SLASH, TokenType.PERCENT):
                self.t.advance()
                right = self._unary()
                expr = BinOp(expr, tok.value, right)
            else:
                break
        return expr

    def _unary(self):
        if self.t.match(TokenType.MINUS):
            return UnaryOp("-", self._unary())
        if self.t.match(TokenType.NOT):
            return UnaryOp("not", self._unary())
        return self._primary()

    def _primary(self):
        tok = self.t.peek()

        if tok.type == TokenType.NUMBER:
            self.t.advance()
            return NumberLiteral(tok.value)

        if tok.type == TokenType.STRING:
            self.t.advance()
            return StringLiteral(tok.value)

        if tok.type == TokenType.BOOLEAN:
            self.t.advance()
            return BooleanLiteral(tok.value)

        if tok.type == TokenType.NULL:
            self.t.advance()
            return NullLiteral()

        if tok.type == TokenType.LPAREN:
            self.t.advance()
            expr = self._expression()
            self.t.expect(TokenType.RPAREN)
            return expr

        if tok.type == TokenType.IDENTIFIER:
            return self._parse_path(Identifier(self.t.advance().value))

        if tok.type == TokenType.LBRACKET:
            return self._parse_list_literal()

        raise SyntaxError(f"Unexpected token: {tok.type.name} ({tok.value!r})")

    def _parse_list_literal(self):
        """Parse [ expr, expr, ... ] list literal."""
        self.t.advance()  # consume [
        elements = []
        if not self.t.peek().type == TokenType.RBRACKET:
            elements.append(self._expression())
            while self.t.match(TokenType.COMMA):
                elements.append(self._expression())
        self.t.expect(TokenType.RBRACKET)
        node = PathAccess(None, elements)
        # Continue parsing path access: [idx], .attr, (args)
        return self._parse_path(node)

    def _parse_path(self, base):
        node = base
        while True:
            tok = self.t.peek()
            if tok.type == TokenType.DOT:
                self.t.advance()
                name = self.t.expect(TokenType.IDENTIFIER).value
                node = GetAttr(node, name)
            elif tok.type == TokenType.LBRACKET:
                self.t.advance()
                index = self._expression()
                self.t.expect(TokenType.RBRACKET)
                node = GetItem(node, index)
            elif tok.type == TokenType.LPAREN:
                self.t.advance()
                args = []
                if not self.t.peek().type == TokenType.RPAREN:
                    args.append(self._expression())
                    while self.t.match(TokenType.COMMA):
                        args.append(self._expression())
                self.t.expect(TokenType.RPAREN)
                node = Call(node, args)
            else:
                break
        return node


NULL_TOKEN = None

# --- Filters ---

FILTERS = {}


def register_filter(name):
    def wrapper(fn):
        FILTERS[name] = fn
        return fn
    return wrapper


@register_filter("upper")
def _flt_upper(v, _): return str(v).upper()

@register_filter("lower")
def _flt_lower(v, _): return str(v).lower()

@register_filter("title")
def _flt_title(v, _): return str(v).title()

@register_filter("strip")
def _flt_strip(v, _): return str(v).strip() if isinstance(v, str) else v

@register_filter("length")
def _flt_length(v, _): return len(v) if hasattr(v, "__len__") else len(str(v))

@register_filter("first")
def _flt_first(v, _):
    if isinstance(v, (list, tuple)) and v: return v[0]
    if isinstance(v, str) and v: return v[0]
    return None

@register_filter("last")
def _flt_last(v, _):
    if isinstance(v, (list, tuple)) and v: return v[-1]
    if isinstance(v, str) and v: return v[-1]
    return None

@register_filter("reverse")
def _flt_reverse(v, _):
    if isinstance(v, list): return list(reversed(v))
    if isinstance(v, str): return v[::-1]
    return v

@register_filter("sort")
def _flt_sort(v, _):
    if isinstance(v, list):
        try: return sorted(v)
        except TypeError: return v
    return v

@register_filter("join")
def _flt_join(v, args):
    sep = args[0] if args else ", "
    if isinstance(v, list): return sep.join(str(x) for x in v)
    return str(v)

@register_filter("default")
def _flt_default(v, args):
    if v is None or v == "" or v is NULL_TOKEN:
        return args[0] if args else ""
    return v

@register_filter("truncate")
def _flt_truncate(v, args):
    n = int(args[0]) if args else 100
    s = str(v)
    return s[:n] + ("..." if len(s) > n else "")

@register_filter("round")
def _flt_round(v, args):
    prec = int(args[0]) if args else 0
    try: return round(float(v), prec)
    except: return v

@register_filter("json")
def _flt_json(v, _):
    import json
    return json.dumps(v, ensure_ascii=False, default=str)

@register_filter("filter_zero")
def _flt_filter_zero(v, _):
    if isinstance(v, list): return [x for x in v if x != 0 and x is not None]
    return v

@register_filter("filter_none")
def _flt_filter_none(v, _):
    if isinstance(v, list): return [x for x in v if x is not None]
    return v

@register_filter("filter_empty")
def _flt_filter_empty(v, _):
    if isinstance(v, list): return [x for x in v if x != "" and x is not None]
    return v

@register_filter("urlencode")
def _flt_urlencode(v, _):
    import urllib.parse
    return urllib.parse.quote(str(v), safe="")

@register_filter("indent")
def _flt_indent(v, args):
    prefix = args[0] if args else "  "
    s = str(v)
    return "\n".join(prefix + line for line in s.splitlines())

@register_filter("safe")
def _flt_safe(v, _): return v

@register_filter("list")
def _flt_list(v, _):
    if isinstance(v, (list, tuple)): return list(v)
    if isinstance(v, str): return [v]
    try: return list(v)
    except: return [v]


class Evaluator:
    def __init__(self, context: dict):
        self.context = context

    def eval(self, node):
        method = getattr(self, f"_eval_{type(node).__name__}", None)
        if method is None:
            raise RuntimeError(f"No evaluator for {type(node).__name__}")
        return method(node)

    def _eval_NumberLiteral(self, node):
        return node.value

    def _eval_StringLiteral(self, node):
        return node.value

    def _eval_BooleanLiteral(self, node):
        return node.value

    def _eval_NullLiteral(self, node):
        return None

    def _eval_PathAccess(self, node):
        if node.base is None:
            return [self.eval(p) for p in node.parts]
        return None

    def _eval_Identifier(self, node):
        val = self.context.get(node.name)
        if val is None:
            val = self.context.get("__vars__", {}).get(node.name)
        if val is None:
            val = self.context.get("env", {}).get(node.name)
        if val is None and "." not in node.name:
            parts = node.name.split(".")
            val = self.context
            for p in parts:
                if isinstance(val, dict): val = val.get(p)
                elif isinstance(val, (list, tuple)):
                    try: val = val[int(p)]
                    except: val = None; break
                else: val = None; break
        return val

    def _eval_GetAttr(self, node):
        obj = self.eval(node.obj)
        if isinstance(obj, dict):
            return obj.get(node.name)
        if isinstance(obj, (list, tuple)):
            try: return obj[int(node.name)]
            except: return None
        if hasattr(obj, node.name):
            return getattr(obj, node.name)
        return None

    def _eval_GetItem(self, node):
        obj = self.eval(node.obj)
        index = self.eval(node.index)
        if obj is None:
            return None
        if isinstance(obj, (list, tuple)):
            if isinstance(index, str) and index.isdigit():
                index = int(index)
            try: return obj[index]
            except: return None
        if isinstance(obj, dict):
            return obj.get(index, obj.get(str(index)))
        return None

    def _eval_Call(self, node):
        fn = self.eval(node.func)
        args = [self.eval(a) for a in node.args]
        if callable(fn):
            return fn(*args)
        return None

    def _eval_Filter(self, node):
        value = self.eval(node.expr)
        for fd in node.filters:
            fn = FILTERS.get(fd.name)
            if fn is None:
                raise RuntimeError(f"Unknown filter: {fd.name}")
            args = [self.eval(a) for a in fd.args]
            value = fn(value, args)
        return value

    def _eval_UnaryOp(self, node):
        val = self.eval(node.expr)
        if node.op == "-":
            if val is None: return None
            return -val
        if node.op == "not":
            return not val
        return val

    def _eval_BinOp(self, node):
        left = self.eval(node.left)
        right = self.eval(node.right)

        if node.op == "or": return left or right
        if node.op == "and": return left and right
        if node.op == "+":
            if isinstance(left, str) and isinstance(right, str): return left + right
            if isinstance(left, (int, float)) and isinstance(right, (int, float)): return left + right
            return str(left) + str(right)
        if node.op == "-":
            if left is None or right is None: return None
            return left - right
        if node.op == "*":
            if left is None or right is None: return None
            return left * right
        if node.op == "/":
            if left is None or right is None or right == 0: return None
            return left / right
        if node.op == "%":
            if left is None or right is None or right == 0: return None
            return left % right

        # Comparisons
        if isinstance(left, str) and isinstance(right, str):
            lc, rc = left, right
        else:
            try:
                lc, rc = float(left) if left is not None else None, float(right) if right is not None else None
            except (TypeError, ValueError):
                lc, rc = str(left).lower(), str(right).lower()

        if node.op == "==": return lc == rc
        if node.op == "!=": return lc != rc
        if node.op == ">": return lc is not None and rc is not None and lc > rc
        if node.op == "<": return lc is not None and rc is not None and lc < rc
        if node.op == ">=": return lc is not None and rc is not None and lc >= rc
        if node.op == "<=": return lc is not None and rc is not None and lc <= rc
        if node.op == "in": return str(right) in str(left) if right else False
        if node.op == "not in": return str(right) not in str(left) if right else False
        if node.op == "contains": return str(right) in str(left) if left else False

        return None


def parse(text: str):
    tokens = Tokenizer(text)
    parser = Parser(tokens)
    return parser.parse()


def evaluate(node, context: dict):
    return Evaluator(context).eval(node)


def resolve_expression(text: str, context: dict) -> tuple[bool, object]:
    if "{{" not in text:
        return False, text
    result = text
    pos = 0
    parts = []
    last_end = 0
    while True:
        start = result.find("{{", pos)
        if start == -1:
            parts.append(result[last_end:])
            break
        parts.append(result[last_end:start])
        end = result.find("}}", start + 2)
        if end == -1:
            parts.append(result[start:])
            break
        expr_str = result[start + 2:end].strip()
        try:
            ast = parse(expr_str)
            evaled = evaluate(ast, context)
            parts.append(str(evaled) if evaled is not None else "")
        except (SyntaxError, RuntimeError, Exception):
            parts.append(result[start:end + 2])
        pos = end + 2
        last_end = pos
    return True, "".join(parts)
