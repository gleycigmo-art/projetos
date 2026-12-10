import sys,subprocess,re,numpy as np,wave
import os; sys.path.insert(0,os.path.dirname(os.path.abspath(__file__))); from narr import N
SR=22050
import json
META={}
def synth(t):
    subprocess.run(["espeak-ng","-v","mb-br3","-s","142","-p","30","-w","/tmp/x.wav",t],check=True,stderr=subprocess.DEVNULL)
    w=wave.open("/tmp/x.wav"); a=np.frombuffer(w.readframes(w.getnframes()),np.int16).astype(np.float32)/32768
    idx=np.where(np.abs(a)>0.01)[0]; return a[max(idx[0]-200,0):idx[-1]+800]
for k,t in N.items():
    parts=re.split(r"\s*\[\[P(\d+)\]\]\s*",t); out=[]; offs=[]
    for i,p in enumerate(parts):
        if i%2==0: offs.append(round(sum(len(o) for o in out)/SR,3)); out.append(synth(p))
        else: out.append(np.zeros(int(SR*int(p)/1000),np.float32))
    a=np.concatenate(out); 
    w=wave.open(f"vo/{k}.wav","wb"); w.setnchannels(1); w.setsampwidth(2); w.setframerate(SR)
    w.writeframes((np.clip(a,-1,1)*32767).astype(np.int16).tobytes()); w.close()
    print(k, round(len(a)/SR,2)); META[k]={'dur':round(len(a)/SR,3),'parts':offs}

json.dump(META,open('vo/meta.json','w'),indent=1)
