"""Developer entry point; all imports resolve from this project's vendor folder."""
import sys,runpy
from pathlib import Path
root=Path(__file__).parent
sys.path.insert(0,str(root/'vendor'))
sys.path.insert(0,str(root))
if len(sys.argv)>1 and sys.argv[1]=='--script':
    script=sys.argv[2];sys.argv=sys.argv[2:];runpy.run_path(script,run_name='__main__')
else:
    runpy.run_path(str(root/'app.py'),run_name='__main__')
