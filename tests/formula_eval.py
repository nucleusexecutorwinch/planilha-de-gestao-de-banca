"""Avaliador minimo de formulas do Excel, so o que a planilha usa.

Suporta: + - * / comparacoes, referencias (com aba e $), intervalos, texto entre
aspas e as funcoes IF, AND, OR, SUM, MAX, COUNTIF, SUMIF. IF e lazy, como no Excel.
"""
import re

from openpyxl.utils import column_index_from_string

TOKEN = re.compile(r"""\s*(?:
    (?P<num>\d+\.?\d*)|
    (?P<str>"[^"]*")|
    (?P<ref>(?:'[^']+'|[A-Za-z_]+)?!?\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?)|
    (?P<func>[A-Z]+)\(|
    (?P<op><>|<=|>=|[-+*/(),=<>])
)""", re.X)


class Planilha:
    def __init__(self, wb):
        self.wb = wb
        self.cache = {}

    def valor(self, aba, ref):
        ref = ref.replace("$", "")
        chave = (aba, ref)
        if chave in self.cache:
            return self.cache[chave]
        v = self.wb[aba][ref].value
        if isinstance(v, str) and v.startswith("="):
            v = Avaliador(self, aba, v[1:]).resultado()
        self.cache[chave] = v
        return v

    def intervalo(self, aba, a, b):
        a, b = a.replace("$", ""), b.replace("$", "")
        ma, mb = re.match(r"([A-Z]+)(\d+)", a), re.match(r"([A-Z]+)(\d+)", b)
        c1, c2 = column_index_from_string(ma[1]), column_index_from_string(mb[1])
        from openpyxl.utils import get_column_letter as L
        return [self.valor(aba, f"{L(c)}{r}")
                for r in range(int(ma[2]), int(mb[2]) + 1) for c in range(c1, c2 + 1)]


def _num(v):
    if v is None or v == "":
        return 0
    return v


def _cmp(a, b, op):
    if a is None:
        a = "" if isinstance(b, str) else 0
    if b is None:
        b = "" if isinstance(a, str) else 0
    if op == "=":
        return a == b
    if op == "<>":
        return a != b
    return {"<": a < b, ">": a > b, "<=": a <= b, ">=": a >= b}[op]


class Avaliador:
    def __init__(self, planilha, aba, texto):
        self.p, self.aba = planilha, aba
        self.t = []
        pos = 0
        texto = texto.strip()
        while pos < len(texto):
            m = TOKEN.match(texto, pos)
            if not m or m.end() == pos:
                raise ValueError(f"formula nao suportada: {texto!r} em {pos}")
            self.t.append((m.lastgroup, m.group(m.lastgroup)))
            pos = m.end()
        self.i = 0

    def resultado(self):
        v = self.expr()
        if self.i != len(self.t):
            raise ValueError("sobrou texto na formula")
        return v

    def ver(self):
        return self.t[self.i] if self.i < len(self.t) else (None, None)

    def pegar(self):
        tok = self.t[self.i]
        self.i += 1
        return tok

    def expr(self):
        a = self.soma()
        while self.ver()[1] in ("=", "<>", "<", ">", "<=", ">="):
            op = self.pegar()[1]
            a = _cmp(a, self.soma(), op)
        return a

    def soma(self):
        a = self.termo()
        while self.ver()[1] in ("+", "-"):
            op = self.pegar()[1]
            b = self.termo()
            a = _num(a) + _num(b) if op == "+" else _num(a) - _num(b)
        return a

    def termo(self):
        a = self.unario()
        while self.ver()[1] in ("*", "/"):
            op = self.pegar()[1]
            b = self.unario()
            a = _num(a) * _num(b) if op == "*" else _num(a) / _num(b)
        return a

    def unario(self):
        if self.ver()[1] == "-":
            self.pegar()
            return -_num(self.unario())
        return self.atomo()

    def atomo(self):
        tipo, txt = self.pegar()
        if tipo == "num":
            return float(txt)
        if tipo == "str":
            return txt[1:-1]
        if tipo == "ref":
            return self.ref(txt)
        if tipo == "op" and txt == "(":
            v = self.expr()
            self.pegar()
            return v
        if tipo == "func":
            return self.funcao(txt)
        raise ValueError(f"token inesperado {txt!r}")

    def ref(self, txt):
        aba = self.aba
        if "!" in txt:
            aba, txt = txt.split("!")
            aba = aba.strip("'")
        if ":" in txt:
            a, b = txt.split(":")
            return self.p.intervalo(aba, a, b)
        return self.p.valor(aba, txt)

    def pular_arg(self):
        """Avanca sobre um argumento sem avaliar (para o ramo nao usado do IF)."""
        n = 0
        while True:
            tipo, txt = self.ver()
            if n == 0 and txt in (",", ")") and tipo == "op":
                return
            if tipo == "func" or txt == "(":
                n += 1
            elif txt == ")":
                n -= 1
            self.i += 1

    def args_lazy_if(self):
        cond = self.expr()
        self.pegar()  # ,
        if cond:
            a = self.expr()
            self.pegar()
            self.pular_arg()
        else:
            self.pular_arg()
            self.pegar()
            a = self.expr()
        self.pegar()  # )
        return a

    def funcao(self, nome):
        if nome == "IF":
            return self.args_lazy_if()
        args = [self.expr()]
        while self.ver()[1] == ",":
            self.pegar()
            args.append(self.expr())
        self.pegar()  # )
        nums = lambda xs: [x for x in xs if isinstance(x, (int, float)) and not isinstance(x, bool)]
        plano = lambda a: [y for x in a for y in (x if isinstance(x, list) else [x])]
        if nome == "AND":
            return all(args)
        if nome == "OR":
            return any(args)
        if nome == "SUM":
            return sum(nums(plano(args)))
        if nome == "MAX":
            n = nums(plano(args))
            return max(n) if n else 0
        if nome == "COUNTIF":
            return sum(1 for x in args[0] if x == args[1])
        if nome == "SUMIF":
            alvo = args[2]
            return sum(v for c, v in zip(args[0], alvo) if c == args[1] and isinstance(v, (int, float)))
        raise ValueError(f"funcao {nome} nao suportada")


def recalcular(wb):
    return Planilha(wb)
