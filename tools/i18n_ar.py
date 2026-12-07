"""Arabic localisation for the Production Plan workbook.

build_production_plan.py builds the workbook in English, then (with --lang ar) calls localize(wb), which:
  * renames the sheets and rewrites every reference to them (cells, names, rules, validation, charts),
  * translates every text: cell values, string literals inside formulas, number-format text,
    validation lists/messages, notes, conditional-format formulas and the page footer,
  * turns every sheet right-to-left and mirrors left/right alignment.
Values used by formulas (statuses, health, priorities...) are translated identically everywhere, so the
logic is unchanged. TRANSLATIONS (in i18n_ar_text.py) holds the dictionary.
"""
import re

from openpyxl.styles import Alignment

from i18n_ar_text import SHEETS, TRANSLATIONS

ARABIC = re.compile(r"[؀-ۿ]")
LITERAL = re.compile(r'"((?:[^"]|"")*)"')
OPS = ("<>", "<=", ">=", "<", ">", "=")
_SHEET_RE = re.compile(
    r"(?:'(?P<q>[^']+)'|(?<![A-Za-z0-9_\.])(?P<u>[A-Za-z_][A-Za-z0-9_]*))!")


def _needs_translation(s):
    """Text that a reader sees (letters, not just numbers/symbols/IDs)."""
    if not s or ARABIC.search(s):
        return False
    if re.fullmatch(r"[A-Z]{1,3}-\d{3}", s):  # IDs such as PRJ-001, R-001, CR-001
        return False
    return bool(re.search(r"[A-Za-z]", s))


class Localizer:
    def __init__(self, table):
        self.t = table
        self.missing = set()

    def text(self, s, record=True):
        if not isinstance(s, str) or not _needs_translation(s):
            return s
        if s in self.t:
            return self.t[s]
        for op in OPS:  # COUNTIF criteria such as "<>Closed"
            if s.startswith(op) and s[len(op):] in self.t:
                return op + self.t[s[len(op):]]
        if record:
            self.missing.add(s)
        return s

    def sheets(self, f):
        def rep(m):
            name = m.group("q") or m.group("u")
            if name in SHEETS:
                return "'" + SHEETS[name] + "'!"
            return m.group(0)
        return _SHEET_RE.sub(rep, f)

    def formula(self, f, record=True):
        """Translate string literals and sheet names in a formula (with or without the leading '=')."""
        out, pos = [], 0
        for m in LITERAL.finditer(f):
            out.append(self.sheets(f[pos:m.start()]))
            lit = m.group(1).replace('""', '"')
            out.append('"' + self.text(lit, record).replace('"', '""') + '"')
            pos = m.end()
        out.append(self.sheets(f[pos:]))
        return "".join(out)

    def number_format(self, fmt):
        return LITERAL.sub(lambda m: '"' + self.text(m.group(1)) + '"', fmt)

    def dv_list(self, f):
        if f.startswith('"') and f.endswith('"'):
            return '"' + ",".join(self.text(x) for x in f[1:-1].split(",")) + '"'
        return self.formula(f)


def localize(wb):
    L = Localizer(TRANSLATIONS)
    is_data_row = {}
    # 1. cell values, number formats, notes, alignment
    for ws in wb.worksheets:
        hidden_helper = ws.title == "Calc"
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if isinstance(v, str):
                    if v.startswith("="):
                        c.value = L.formula(v)
                    else:
                        # data typed into input rows is translated when the dictionary knows it
                        # (sample data), otherwise left as is; helper headers on Calc are internal
                        c.value = L.text(v, record=not hidden_helper)
                if c.number_format and '"' in c.number_format:
                    c.number_format = L.number_format(c.number_format)
                if c.comment is not None:
                    c.comment.text = L.text(c.comment.text)
                    c.comment.author = L.text(c.comment.author)
                if c.has_style:
                    a = c.alignment
                    h = {"left": "right", "right": "left"}.get(a.horizontal, a.horizontal)
                    # small inner margin: Arabic text otherwise touches the right border
                    ind = (max(a.indent or 0, 1) if (a.horizontal == "left" and not a.wrap_text and not hidden_helper)
                           else a.indent)
                    c.alignment = Alignment(horizontal=h, vertical=a.vertical, wrap_text=a.wrap_text,
                                            shrink_to_fit=a.shrink_to_fit, indent=ind,
                                            text_rotation=a.text_rotation, readingOrder=2)
        # 2. conditional formatting
        for cf in ws.conditional_formatting:
            for rule in cf.rules:
                if rule.formula:
                    rule.formula = [L.formula(f) for f in rule.formula]
        # 3. data validation
        for dv in ws.data_validations.dataValidation:
            if dv.type == "list" and dv.formula1:
                dv.formula1 = L.dv_list(dv.formula1)
            else:
                dv.formula1 = L.formula(dv.formula1) if dv.formula1 else dv.formula1
                dv.formula2 = L.formula(dv.formula2) if dv.formula2 else dv.formula2
            for attr in ("prompt", "promptTitle", "error", "errorTitle"):
                setattr(dv, attr, L.text(getattr(dv, attr)))
        # 4. charts (series references)
        for ch in ws._charts:
            for s in ch.series:
                for ref in (s.val and s.val.numRef, s.cat and (s.cat.numRef or s.cat.strRef),
                            s.tx and s.tx.strRef):
                    if ref is not None and ref.f:
                        ref.f = L.sheets(ref.f)
        # 5. footer, right-to-left
        for part in (ws.oddFooter.left, ws.oddFooter.center, ws.oddFooter.right):
            if part.text:
                part.text = L.text(part.text)
        ws.sheet_view.rightToLeft = True
    # 6. defined names
    for dn in list(wb.defined_names.values()):
        dn.attr_text = L.formula(dn.attr_text)
    # 7. sheet names last (references above were rewritten from the English names)
    for ws in wb.worksheets:
        ws.title = SHEETS[ws.title]
    wb.properties.title = L.text(wb.properties.title)
    return L.missing
