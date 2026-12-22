"""Step 4 (code): find the existing stories most related to each item.

With hundreds of stories, sending the whole backlog for every item is slow and makes it
easier for the model to grab the wrong story. Instead we rank stories with BM25, a classic
keyword-search scoring method, and only send the top few. It runs locally, so no extra
service (and no new place for customer data) is needed.
"""

import math
import re
from collections import Counter

STOP = set("""a an the and or but if of to in on for with at by from as is are was were be been it this that
these those we you they i he she our your their its not no so do does did can could should would will
just like also then than there here what which who when where how all any each some more most very
yeah okay ok um uh right got""".split())


SUFFIXES = ("ing", "ed", "al", "es", "s", "e")


def stem(word):
    """Very light stemming so 'hires'/'hire' and 'approve'/'approval' match."""
    for suf in SUFFIXES:
        if word.endswith(suf) and len(word) - len(suf) >= 4:
            return word[: -len(suf)]
    return word


def tokenize(text):
    return [stem(t) for t in re.findall(r"[a-z0-9_]+", str(text).lower()) if t not in STOP and len(t) > 1]


class BM25:
    def __init__(self, docs, k1=1.5, b=0.75):
        self.k1, self.b = k1, b
        self.docs = [Counter(tokenize(d)) for d in docs]
        self.lens = [sum(d.values()) for d in self.docs]
        self.avg = sum(self.lens) / max(len(self.lens), 1)
        df = Counter(t for d in self.docs for t in d)
        n = len(self.docs)
        self.idf = {t: math.log(1 + (n - f + 0.5) / (f + 0.5)) for t, f in df.items()}

    def scores(self, query):
        q = tokenize(query)
        out = []
        for d, L in zip(self.docs, self.lens):
            s = 0.0
            for t in q:
                if t in d:
                    tf = d[t]
                    s += self.idf[t] * tf * (self.k1 + 1) / (tf + self.k1 * (1 - self.b + self.b * L / self.avg))
            out.append(s)
        return out


class StoryIndex:
    def __init__(self, stories):
        self.stories = stories
        # short description counted twice: it's the most telling part of a story
        self.bm25 = BM25([f"{s['Short description']} {s['Short description']} {s['Epic']} {s['Description']} {s['Acceptance criteria']}" for s in stories])

    def top(self, query, k=5):
        scored = sorted(zip(self.bm25.scores(query), range(len(self.stories))), reverse=True)
        return [(self.stories[i], round(sc, 2)) for sc, i in scored[:k] if sc > 0]
