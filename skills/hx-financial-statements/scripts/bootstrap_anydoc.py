# -*- coding: utf-8 -*-
"""anydoc 前置检测 / 自动安装 / 自动执行。

用法：
  python bootstrap_anydoc.py --check                    # 只检测
  python bootstrap_anydoc.py --install                  # 检测 + 缺失则安装
  python bootstrap_anydoc.py --install --convert a.pdf # 安装后自动转换（md 输出到 --out）
  python bootstrap_anydoc.py --convert a.pdf -o a.md    # 只转换（缺模块则自动安装）

anydoc 来源：https://github.com/firecrawl/anydoc
  * Python 绑定：PyPI `firecrawl-anydoc`（import anydoc）
  * 官方 skill：skills/convert-documents-to-markdown/SKILL.md（与本脚本同一套转换能力）
"""
import argparse
import os
import subprocess
import sys
import urllib.request

SKILL_URL = ('https://raw.githubusercontent.com/firecrawl/anydoc/main/'
             'skills/convert-documents-to-markdown/SKILL.md')
SKILL_DIRS = [
    os.path.join(os.path.expanduser('~'), '.omp', 'agent', 'skills', 'convert-documents-to-markdown'),
    os.path.join(os.path.expanduser('~'), '.claude', 'skills', 'convert-documents-to-markdown'),
    os.path.join(os.path.expanduser('~'), '.codex', 'skills', 'convert-documents-to-markdown'),
]
PY_PKG = 'firecrawl-anydoc'


def have_python_module():
    try:
        import anydoc  # noqa: F401
        return True
    except Exception:
        return False


def find_skill_dir():
    for d in SKILL_DIRS:
        if os.path.isfile(os.path.join(d, 'SKILL.md')):
            return d
    return None


def install_python_module():
    print('[anydoc] 安装 Python 绑定 %s ...' % PY_PKG)
    r = subprocess.run([sys.executable, '-m', 'pip', 'install', '-q', PY_PKG],
                       capture_output=True, text=True)
    if r.returncode != 0:
        print(r.stdout, r.stderr)
        return False
    return have_python_module()


def install_skill(target=None):
    d = target or SKILL_DIRS[0]
    os.makedirs(d, exist_ok=True)
    dst = os.path.join(d, 'SKILL.md')
    try:
        urllib.request.urlretrieve(SKILL_URL, dst)
    except Exception as e:  # 网络不通不致命：Python 绑定已可用
        print('[anydoc] 官方 skill 下载失败（不阻塞）：%s' % e)
        return False
    print('[anydoc] 已安装官方 skill -> %s' % dst)
    return True


def ensure(check_only=False):
    st = {'skill_dir': find_skill_dir(), 'python_module': have_python_module()}
    print('[anydoc] 检测结果：skill=%s  python模块=%s'
          % (st['skill_dir'] or '缺失', '已安装' if st['python_module'] else '缺失'))
    if check_only:
        return st
    if not st['python_module']:
        if not install_python_module():
            print('[anydoc] Python 绑定安装失败')
            return st
    if not st['skill_dir']:
        install_skill()
        st['skill_dir'] = find_skill_dir()
    print('[anydoc] 前置就绪，可以直接转换')
    return st


def convert(path, out=None):
    """优先用 Python 绑定；失败（需 OCR / 不支持）时回退 npx CLI。"""
    try:
        import anydoc
        text = anydoc.to_markdown(path)
        if out:
            with open(out, 'w', encoding='utf-8') as f:
                f.write(text)
            print('[anydoc] 已写出 %s (%d 字符)' % (out, len(text)))
        else:
            print(text)
        return 0
    except Exception as e:
        name = type(e).__name__
        if 'NeedsOcr' in name:
            print('[anydoc] 需要 OCR：%s' % e)
            print('        扫描件请用 OCR 管线（见 extract-financial-statements skill 的 scripts/ocr_page.py）')
            return 3
        print('[anydoc] Python 绑定失败(%s: %s)，回退 npx CLI ...' % (name, e))
    cmd = ['npx', '-y', '@firecrawl/anydoc', path]
    if out:
        cmd += ['-o', out]
    r = subprocess.run(cmd)
    return r.returncode


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--check', action='store_true')
    ap.add_argument('--install', action='store_true')
    ap.add_argument('--convert')
    ap.add_argument('-o', '--out')
    a = ap.parse_args()
    if a.convert:
        ensure(check_only=False)
        return convert(a.convert, a.out)
    ensure(check_only=a.check and not a.install)
    return 0


if __name__ == '__main__':
    sys.exit(main())
