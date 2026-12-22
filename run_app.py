import os
import sys
import streamlit.web.cli as stcli

if __name__ == "__main__":
    # PyInstaller가 만든 임시 폴더(_MEIPASS)로 작업 경로를 강제 이동
    if hasattr(sys, '_MEIPASS'):
        os.chdir(sys._MEIPASS)
    
    # main.py 실행 (이제 경로를 잃어버리지 않음)
    sys.argv = ["streamlit", "run", "main.py", "--global.developmentMode=false"]
    sys.exit(stcli.main())