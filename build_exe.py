import PyInstaller.__main__
import os

if __name__ == '__main__':
    print("开始构建可执行文件...")
    PyInstaller.__main__.run([
        'app_gui.py',
        '--name=实物工单预处理工具',
        '--onefile',
        '--windowed',
        '--clean',
        '--noconfirm',
        '--distpath=.',  # Build to current directory
        # Exclude common heavy libraries not used
        '--exclude-module=matplotlib',
        '--exclude-module=scipy',
        '--exclude-module=torch',
        '--exclude-module=tensorflow',
        '--exclude-module=cv2',
        '--exclude-module=PIL',
        '--exclude-module=zmq',
        '--exclude-module=IPython',
        '--exclude-module=docutils',
        '--exclude-module=jedi',
    ])
    print("构建完成！请查看目录下的 '实物工单预处理工具.exe'")
