"""Run in a fresh directory with matching source.svg/source.png or source.drawio/source.png pairs."""
import sys,subprocess,tempfile,shutil
from pathlib import Path
from editable_pptx import export
from pptx_review import review
def run(folder,sources):
 folder=Path(folder).resolve()
 refs=[Path(f).with_suffix('.png') for f in sources]
 for f in refs:
  if not f.exists():raise FileNotFoundError(f)
 folder.mkdir(parents=True,exist_ok=False)
 export(sources,folder/'round1.pptx')
 best=None
 with tempfile.TemporaryDirectory() as profile:
  for i in range(1,5):
   ppt=folder/f'round{i}.pptx';pdf=ppt.with_suffix('.pdf')
   subprocess.run(['soffice','-env:UserInstallation='+Path(profile).as_uri(),'--headless','--convert-to','pdf','--outdir',str(folder),str(ppt)],check=True,timeout=240)
   scores,moved=review(ppt,pdf,refs,folder/f'round{i+1}.pptx' if i<4 else None)
   if best and (sum(scores)>=sum(best) or any(a>b+.02 for a,b in zip(scores,best))):break
   best=scores
   for f in [ppt,pdf]:shutil.copyfile(f,folder/('selected'+f.suffix))
   if not moved:break
 print('Review selected.pdf visually before delivery.')
if __name__=='__main__':run(sys.argv[1],sys.argv[2:])
