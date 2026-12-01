import json
d=json.load(open('data.json'))
t=open('index.template.html').read().replace('/*DATA*/{}', json.dumps(d,ensure_ascii=False))
open('index.html','w').write(t)
