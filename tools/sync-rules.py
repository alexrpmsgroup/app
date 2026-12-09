# copies the DEAL-RULES block from deal-rules.js into worker/worker.js (the Cloudflare service is one file)
import re,pathlib
root=pathlib.Path(__file__).resolve().parent.parent
src=(root/'deal-rules.js').read_text(); blk=src[src.index('/* DEAL-RULES:START */'):src.index('/* DEAL-RULES:END */')+len('/* DEAL-RULES:END */')]
w=(root/'worker'/'worker.js').read_text()
if '/* DEAL-RULES:START */' in w: w=w[:w.index('/* DEAL-RULES:START */')]+blk+w[w.index('/* DEAL-RULES:END */')+len('/* DEAL-RULES:END */'):]
else: w=w.replace('/* ---------- deals register:', blk+'\n\n/* ---------- deals register:',1)
(root/'worker'/'worker.js').write_text(w); print('synced')
