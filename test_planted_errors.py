import sys, tieout, copy
FFC = sys.argv[1] if len(sys.argv) > 1 else 'samples/FFC_HY2026.pdf'
base = tieout.read_pdf(FFC)
def mutated(path, *args, **kwargs):
    ls = copy.deepcopy(base)
    for l in ls:
        if l.scope=='Company' and l.statement=='Statement of financial position' and l.label=='Stock in trade': l.values[0] += 1000
        if l.scope=='Company' and l.statement=='Statement of profit or loss' and l.label=='GROSS PROFIT': l.values[2] -= 500
        if l.scope=='Company' and l.note_no==9 and l.label.startswith('Additions during the period') and 10967619 in l.values.values(): l.values[0] += 250
        if l.scope=='Company' and l.statement=='Statement of cash flows' and l.label=='Dividend received': l.values[1] += 10
        if l.scope=='Consolidated' and l.statement=='Statement of financial position' and l.label=='Short term investments': l.values[0] += 7
        if l.scope=='Company' and l.statement=='Statement of changes in equity' and l.label.startswith('Final dividend 2025'): l.values[max(l.values)] -= 1000
    return ls
for attr in ('ocr_pages', 'page_words', 'page_ctx', 'spill'):
    setattr(mutated, attr, getattr(tieout.read_pdf, attr))
tieout.read_pdf = mutated
rs, _ = tieout.run('x')
for r in rs:
    if r.ok is False:
        print(f"  p{r.page+1} [{r.check}] {r.where} | {r.item[:45]} | {r.col}: shown {tieout.fmt(r.shown)} expected {tieout.fmt(r.expected)}")
