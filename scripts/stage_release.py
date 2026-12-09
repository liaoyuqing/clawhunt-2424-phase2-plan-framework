'''生成发布目录 release/：仓库内容的唯一来源。

工程根目录里还放着本单的内部工作文件（需求快照、调度说明、会话标识、临时探针目录），
这些不应出现在公开仓库里。本脚本按白名单把交付内容复制到 release/，
建仓与推送只以 release/ 为 source，避免误推内部文件。

用法：python scripts/stage_release.py
输出：release/ 目录 + 终端打印每个复制项。
'''

import argparse
import os
import shutil
import stat
import sys

WHITELIST_FILES = [
    'README.md',
    'requirements.txt',
    'docs/phase2-plan-outline.md',
    'templates/direction-scorecard-template.md',
    'templates/phase2-direction-scoring-template.xlsx',
    'templates/scoring-rubric.md',
    'examples/direction-scorecard-example.md',
    'examples/phase2-direction-scoring-example.xlsx',
]

GITIGNORE_TEXT = """__pycache__/
*.pyc
*.pyo
.pytest_cache/
.DS_Store
"""

WHITELIST_DIRS = [
    'scripts',
    'evidence',
]

SKIP_DIR_NAMES = {'__pycache__', '.pytest_cache', '.mypy_cache'}


def _force_remove(func, path, _exc_info):
    # git 在 Windows 上把对象文件置为只读，直接 rmtree 会 PermissionError。
    os.chmod(path, stat.S_IWRITE)
    func(path)


def copy_file(src, dst):
    os.makedirs(os.path.dirname(dst), exist_ok=True)
    shutil.copy2(src, dst)
    return os.path.getsize(dst)


def copy_tree(src, dst):
    count = 0
    total = 0
    for dirpath, dirnames, filenames in os.walk(src):
        dirnames[:] = [d for d in dirnames if d not in SKIP_DIR_NAMES]
        for name in filenames:
            if name.endswith(('.pyc', '.pyo')):
                continue
            source = os.path.join(dirpath, name)
            relative = os.path.relpath(source, src)
            target = os.path.join(dst, relative)
            total += copy_file(source, target)
            count += 1
    return count, total


def main():
    parser = argparse.ArgumentParser(description='生成发布目录')
    parser.add_argument('--root', default=os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
    parser.add_argument('--out', default='release')
    args = parser.parse_args()
    root = args.root
    out = os.path.join(root, args.out)

    if os.path.isdir(out):
        shutil.rmtree(out, onerror=_force_remove)
    os.makedirs(out, exist_ok=True)

    total_bytes = 0
    for rel in WHITELIST_FILES:
        src = os.path.join(root, rel.replace('/', os.sep))
        if not os.path.exists(src):
            print('SKIP (missing) ' + rel)
            continue
        size = copy_file(src, os.path.join(out, rel.replace('/', os.sep)))
        total_bytes += size
        print('FILE  %-52s %8d bytes' % (rel, size))

    for rel in WHITELIST_DIRS:
        src = os.path.join(root, rel)
        if not os.path.isdir(src):
            print('SKIP (missing dir) ' + rel)
            continue
        count, size = copy_tree(src, os.path.join(out, rel))
        total_bytes += size
        print('DIR   %-52s %3d files %8d bytes' % (rel + '/', count, size))

    print('RELEASE_DIR ' + os.path.join(args.out))
    print('TOTAL_BYTES %d' % total_bytes)
    gitignore_path = os.path.join(out, '.gitignore')
    with open(gitignore_path, 'w', encoding='utf-8', newline='\n') as handle:
        handle.write(GITIGNORE_TEXT)
    print('FILE  %-52s %8d bytes' % ('.gitignore', os.path.getsize(gitignore_path)))
    return 0


if __name__ == '__main__':
    sys.exit(main())
