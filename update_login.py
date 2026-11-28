from pathlib import Path
import ast
p=Path('app.py')
s=p.read_text(encoding='utf-8')
t=ast.parse(s)
f=next(n for n in t.body if isinstance(n,ast.FunctionDef) and n.name=='login')
lines=s.splitlines(keepends=True)
for i in range(f.lineno-1,f.end_lineno):
    if lines[i].strip()=="return redirect(url_for('dashboard'))":
        indent=lines[i][:len(lines[i])-len(lines[i].lstrip())]
        lines[i]=indent+"nonce = request.form.get('saved_login_nonce', '')\n"+indent+"if len(nonce) == 36 and all(ch in '0123456789abcdef-' for ch in nonce):\n"+indent+"    return redirect(url_for('dashboard', saved_login_nonce=nonce))\n"+lines[i]
        break
else:
    raise SystemExit('Expected successful-login redirect not found; no changes made.')
new=''.join(lines)
compile(new,str(p),'exec')
Path('app.py.login-backup').write_text(s,encoding='utf-8')
p.write_text(new,encoding='utf-8')
print('Updated app.py; backup: app.py.login-backup')
