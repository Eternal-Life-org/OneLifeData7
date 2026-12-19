"""Check tracked Data7 references before packaging. Run from the Data7 checkout."""

from collections import Counter
from functools import lru_cache
import os
from pathlib import Path
import re
import subprocess
import sys


def check(root):
    # Ignored editor files can make missing assets appear to work locally.
    folders = ('objects', 'animations', 'categories', 'transitions', 'sprites', 'sounds')
    names = subprocess.check_output(['git', '-C', root, 'ls-files', '-z', '--', *folders])
    files = set(names.decode().split('\0'))
    counts = Counter()
    errors = 0

    def report(path, message):
        nonlocal errors
        errors += 1
        if errors <= 30:
            print(f'{path}: {message}', file=sys.stderr)

    def require_object(path, number):
        # Transitions use 0 for empty and negative IDs for special actions.
        if int(number) > 0 and f'objects/{number}.txt' not in files:
            report(path, f'缺少 objects/{number}.txt')

    @lru_cache(maxsize=None)
    def asset(name):
        return name in files and (root / name).is_file() and (root / name).stat().st_size > 0

    for path in sorted(files):
        if not re.match(r'^(objects|animations|categories|transitions)/-?\d.*\.txt$', path):
            continue
        folder, name = path.split('/')
        counts[folder] += 1
        try:
            text = (root / path).read_text(encoding='utf-8')
        except (FileNotFoundError, UnicodeError) as error:
            report(path, str(error))
            continue
        if not text or '\0' in text:
            report(path, '文件为空或含 NUL 字符')
            continue

        if folder == 'transitions':
            # The filename carries the inputs (possibly with _LA/_LT/_CONT flags).
            inputs = re.match(r'^(-?\d+)_(-?\d+)(?:_|\.txt$)', name)
            outputs = re.match(r'^(-?\d+)\s+(-?\d+)(?:\s|$)', text)
            if not inputs or not outputs:
                report(path, '无法读取合成输入或输出 ID')
                continue
            for number in inputs.groups() + outputs.groups():
                require_object(path, number)
            continue

        number = re.split('[_.]', name)[0]
        key = 'parentID' if folder == 'categories' else 'id'
        if text.partition('\n')[0] != f'{key}={number}':
            report(path, f'{key} 与文件名不一致，应为 {number}')
        if folder != 'objects':
            require_object(path, number)
        if folder == 'categories':
            members = re.findall(r'^(-?\d+)\b', text, re.M)
            if f'numObjects={len(members)}' not in text.splitlines():
                report(path, 'numObjects 与分类成员数不一致')
            for member in members:
                require_object(path, member)
            continue

        if folder == 'animations' and f'numSounds={text.count("soundParam=")}' not in text.splitlines():
            report(path, 'numSounds 与动画音效数不一致')
        if folder == 'objects':
            sprites = re.findall(r'^spriteID=(\d+)$', text, re.M)
            if f'numSprites={len(sprites)}' not in text.splitlines():
                report(path, 'numSprites 与图层数不一致')
            for sprite in dict.fromkeys(sprites):
                for ext in ('txt', 'tga'):
                    file = f'sprites/{sprite}.{ext}'
                    if not asset(file):
                        report(path, f'{file} 缺失或为空')

        for sound_set in re.findall(r'^(?:sounds|soundParam)=(\S+)', text, re.M):
            for sound in re.findall(r'(?:^|[,#])(\d+):', sound_set):
                if not any(asset(f'sounds/{sound}.{ext}') for ext in ('aiff', 'ogg')):
                    report(path, f'缺少音效 sounds/{sound}.aiff 或 .ogg')

    for folder in folders[:4]:
        if not counts[folder]:
            report(folder, '未找到已纳入 Git 的数据文件')
    print('Data7: ' + ', '.join(f'{k}={v}' for k, v in counts.items()))
    return errors


if __name__ == '__main__':
    root = Path(sys.argv[1]) if len(sys.argv) > 1 else Path.cwd()
    errors = check(root)
    if errors:
        message = f'发现 {errors} 处资源问题（最多显示 30 处）'
        # Tags predating this check can have dangling references. Keep them rebuildable.
        legacy = not (root / '.github/scripts/check-data.py').is_file()
        if legacy and os.environ.get('GITHUB_EVENT_NAME') == 'workflow_dispatch':
            print(f'::warning::历史标签重打包：{message}')
        else:
            sys.exit(message)
