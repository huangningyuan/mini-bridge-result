import os
import shutil
import subprocess
import sys

PROJECT_ROOT = os.path.dirname(os.path.abspath(__file__))
os.chdir(PROJECT_ROOT)

REQUIRED_PACKAGES = [
    'openpyxl==3.1.5',
    'xlrd==2.0.2',
    'pypinyin==0.55.0',
    'tkinterdnd2==0.7.0',
    'pyinstaller==6.22.3',
]

APP_NAME = '迷你桥牌课堂成绩管理'
ENTRY = 'main.py'


def run(cmd, check=True):
    print('  $', ' '.join(cmd) if isinstance(cmd, list) else cmd)
    result = subprocess.run(cmd, check=check)
    return result


def step1_install():
    print('[1/3] 安装依赖...')
    run([sys.executable, '-m', 'pip', 'install', '-q'] + REQUIRED_PACKAGES)
    print('  完成\n')


def step2_clean():
    print('[2/3] 清理旧构建...')
    for d in ['build']:
        if os.path.exists(d):
            shutil.rmtree(d)
            print(f'  已删除 {d}/')
    exe = os.path.join('dist', f'{APP_NAME}.exe')
    if os.path.exists(exe):
        os.remove(exe)
        print(f'  已删除 {exe}')
    spec = f'{APP_NAME}.spec'
    if os.path.exists(spec):
        os.remove(spec)
        print(f'  已删除 {spec}')
    print()


def step3_build():
    print('[3/3] PyInstaller 打包...')
    cmd = [
        sys.executable, '-m', 'PyInstaller',
        '--noconfirm', '--clean',
        '--onefile', '--windowed',
        '--name', APP_NAME,
        '--collect-all', 'tkinterdnd2',
        '--collect-all', 'pypinyin',
        ENTRY,
    ]
    run(cmd)
    print()


def main():
    print('=' * 50)
    print('  迷你桥牌课堂成绩管理系统 - 打包')
    print('=' * 50)
    print()

    step1_install()
    step2_clean()
    step3_build()

    exe = os.path.join('dist', f'{APP_NAME}.exe')
    if os.path.exists(exe):
        size_mb = os.path.getsize(exe) / 1024 / 1024
        print('=' * 50)
        print(f'  打包完成!')
        print(f'  输出: {exe}')
        print(f'  大小: {size_mb:.1f} MB')
        print('=' * 50)
    else:
        print('打包失败，未找到输出文件')
        sys.exit(1)


if __name__ == '__main__':
    main()