import json,sys
s=open('./src.html').read()
img=json.load(open('./img.json'))
for k in ['h_daily_d','h_surf_d','h_deep_d','logo_white','logo_black']:
    s=s.replace(f'__{k}__',img[k])
s=s.replace('__IMGS__',json.dumps({k:v for k,v in img.items() if k.startswith('nfr')}))
ep=sys.argv[1] if len(sys.argv)>1 else '__ENDPOINT__'
mode=sys.argv[2] if len(sys.argv)>2 else 'artifact'
out=sys.argv[3] if len(sys.argv)>3 else './index.html'
s=s.replace('"__ENDPOINT__"',json.dumps(ep)).replace('"__MODE__"',json.dumps(mode))
open(out,'w').write(s)
print(len(s)//1024,'KB')
