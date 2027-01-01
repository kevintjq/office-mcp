import os,sys
from pathlib import Path
base=Path(__file__).resolve().parent
sys.path.insert(0,str(base))
os.chdir(base)
temp = base.parent / "Temp"
temp.mkdir(exist_ok=True)
for key in ("TEMP","TMP","TMPDIR"):
    os.environ[key]=str(temp)
import core, powerpoint, word, excel
if __name__=="__main__":
    core.run()
