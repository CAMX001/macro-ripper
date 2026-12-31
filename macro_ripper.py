"""Macro Ripper: read-only VBA source recovery. No Excel automation or macro execution."""
# PyInstaller --windowed can set sys.stdout/sys.stderr to None.
# oletools and some dependencies expect writable streams.
import sys
import os
if sys.stdout is None:
    sys.stdout = open(os.devnull, 'w', encoding='utf-8')
if sys.stderr is None:
    sys.stderr = open(os.devnull, 'w', encoding='utf-8')

from pathlib import Path
import json
import re
import tkinter as tk
from tkinter import filedialog, messagebox

MAX_INPUT = 50 * 1024 * 1024
MAX_MODULES = 500
MAX_SOURCE = 5 * 1024 * 1024

def safe_name(name):
    if not re.fullmatch(r'[A-Za-z_][A-Za-z0-9_]{0,100}', name):
        raise ValueError('Unsupported module name: ' + repr(name))
    return name

def extract(path):
    from oletools.olevba import VBA_Parser
    if path.stat().st_size > MAX_INPUT:
        raise ValueError('Input exceeds the 50 MiB preview limit.')
    parser = VBA_Parser(str(path))
    records=[]
    try:
        if not parser.detect_vba_macros():
            raise ValueError('No VBA source was detected.')
        for _, stream, filename, source in parser.extract_macros():
            match=re.search(r'(?im)^Attribute VB_Name\s*=\s*"([^"]+)"',source)
            name=safe_name(match.group(1) if match else Path(filename.replace('\\','/')).stem)
            if len(source.encode('utf-8')) > MAX_SOURCE:
                raise ValueError('Module exceeds the 5 MiB preview limit: ' + name)
            if any(r['name'].casefold()==name.casefold() for r in records):
                raise ValueError('Duplicate module name: ' + name)
            records.append({'name':name,'source':source,'stream':str(stream)})
            if len(records)>MAX_MODULES:
                raise ValueError('Too many modules (limit 500).')
    finally:
        parser.close()
    if not records:
        raise ValueError('No extractable modules found.')
    return records

def save(path, records):
    base=path.with_name(path.stem+' - VBA SOURCE')
    folder=base
    n=2
    while folder.exists():
        folder=path.with_name(f'{base.name} ({n})')
        n+=1
    folder.mkdir()
    try:
        for r in records:
            (folder/(r['name']+'.txt')).write_text(r['source'],encoding='utf-8-sig')
        manifest={'input_filename':path.name,'module_count':len(records),
                  'modules':[{'name':r['name'],'stream':r['stream']} for r in records],
                  'limitations':['No workbook rebuilding','UserForm designer resources not exported',
                                 'No guarantee of source completeness for malformed or unsupported projects']}
        (folder/'manifest.json').write_text(json.dumps(manifest,indent=2),encoding='utf-8')
        return folder
    except Exception:
        import shutil
        shutil.rmtree(folder)
        raise

def main():
    root=tk.Tk();root.withdraw()
    try:
        filename=filedialog.askopenfilename(parent=root,title='Choose a workbook you are authorized to inspect',
          filetypes=[('Macro-enabled Excel workbook','*.xlsm'),('All files','*.*')])
        if not filename:return
        path=Path(filename)
        if path.suffix.lower()!='.xlsm':
            raise ValueError('This preview supports .xlsm only.')
        if not messagebox.askyesno('Permission and ethical use',
            'IMPORTANT: VBA source code may be confidential or copyrighted.\n\n'
            'Before proceeding, we strongly recommend asking the original author or rights holder '
            'for explicit permission, preferably in writing. Possessing a workbook does not '
            'necessarily grant permission to extract its source code.\n\n'
            'Proceed only if you created the code or have clear authorization to inspect it. '
            'Do not extract or distribute someone else\'s code without permission.\n\n'
            'Do you confirm that you have the necessary authorization?',parent=root):return
        records=extract(path)
        folder=save(path,records)
        messagebox.showinfo('Extraction complete',f'Extracted {len(records)} modules to:\n{folder}\n\nOriginal unchanged.',parent=root)
    except Exception as exc:
        messagebox.showerror('Macro Ripper stopped',f'{type(exc).__name__}: {exc}',parent=root)
    finally:root.destroy()

if __name__=='__main__':main()
