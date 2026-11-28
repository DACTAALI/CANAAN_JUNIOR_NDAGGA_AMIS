"""Prepare a Netlify archive from a newly built, signed Canaan APK."""
import argparse, hashlib, json, re, subprocess, zipfile
from pathlib import Path
p=argparse.ArgumentParser(); p.add_argument('apk',type=Path);p.add_argument('version_code',type=int);p.add_argument('version_name');p.add_argument('backend');p.add_argument('--aapt',default='aapt');p.add_argument('--apksigner',default='apksigner');a=p.parse_args()
if not re.fullmatch(r'https://[A-Za-z0-9.-]+',a.backend) or 'cis-amis' in a.backend.lower():p.error('Use your verified Canaan Render HTTPS origin')
subprocess.run([a.apksigner,'verify',str(a.apk)],check=True)
meta=subprocess.check_output([a.aapt,'dump','badging',str(a.apk)],text=True)
if "package: name='com.canaan.primary.ndagga.amis'" not in meta or f"versionCode='{a.version_code}'" not in meta or f"versionName='{a.version_name}'" not in meta:p.error('APK package or version mismatch')
data=a.apk.read_bytes(); info={'enabled':True,'versionCode':a.version_code,'versionName':a.version_name,'sha256':hashlib.sha256(data).hexdigest()}
with zipfile.ZipFile('CANAAN_PRIMARY_NDAGGA_AMIS-Netlify-Deploy.zip','w',zipfile.ZIP_DEFLATED) as z:
    z.writestr('android-update.json',json.dumps(info));z.writestr(f'android/CANAAN_PRIMARY_NDAGGA_AMIS-{a.version_code}.apk',data)
    z.writestr('_redirects',f'/* {a.backend}/:splat 200\n');z.writestr('_headers','/android-update.json\n  Cache-Control: no-cache, no-store\n/android/*.apk\n  Content-Type: application/vnd.android.package-archive\n')
print('Created Canaan Netlify deployment archive')
