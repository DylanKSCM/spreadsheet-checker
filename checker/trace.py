"""Which cells feed which. Works with loops, and with ranges that cover thousands of cells."""
from collections import defaultdict


class Trace:
    def __init__(self, book, budget=20_000_000):
        self.book, self.left = book, budget
        self.single = defaultdict(list)                     # (sheet, r, c) -> formulas that read that one cell
        self.wide = defaultdict(lambda: defaultdict(list))  # sheet -> block of rows -> [(first col, last col, formula)]
        self.size = {}
        for n, s in book.sheets.items():
            size = 1
            while size <= s.max_r + 1:
                size *= 2
            self.size[n] = size
        for x in book.cells():
            for sheet, r1, c1, r2, c2 in set(book.areas(x)):
                if (r1, c1) == (r2, c2):
                    self.single[sheet, r1, c1].append(x)
                    continue
                # Each range is stored on a few blocks of rows whose sizes are powers of two
                a, b = max(r1, 1) + self.size[sheet], min(r2, book.sheets[sheet].max_r) + self.size[sheet] + 1
                while a < b:
                    if a & 1:
                        self.wide[sheet][a].append((c1, c2, x))
                        a += 1
                    if b & 1:
                        b -= 1
                        self.wide[sheet][b].append((c1, c2, x))
                    a, b = a // 2, b // 2

    def readers(self, sheet, r, c, seen=None):
        """Formulas that read this cell directly."""
        out = list(self.single.get((sheet, r, c), ()))
        wide, i = self.wide.get(sheet), r + self.size[sheet]
        while wide and i:
            if i in wide and (seen is None or (sheet, i, c) not in seen):
                if seen is not None:
                    seen.add((sheet, i, c))
                self.left -= len(wide[i])
                out += [x for c1, c2, x in wide[i] if c1 <= c <= c2]
            i //= 2
        return out

    def reach(self, cells):
        """Everything that depends on these cells, and whether that's the whole list."""
        blocks, found, todo = set(), {}, [(x.sheet, x.r, x.c) for x in cells]
        while todo and self.left > 0:
            for x in self.readers(*todo.pop(), blocks):
                self.left -= 1
                k = (x.sheet, x.r, x.c)
                if k not in found:
                    found[k] = x
                    todo.append(k)
        return list(found.values()), not todo

    def is_end(self, x):
        """A result nobody else uses: usually the number people read."""
        return x.formula is not None and not self.readers(x.sheet, x.r, x.c)
