import asyncio, edge_tts, json, subprocess, sys
sys.path.insert(0,'/home/claude/vid'); from script import SC
async def main():
    dur={}
    for sid,_,_,t,_,_ in SC:
        c=edge_tts.Communicate(t,'zh-TW-HsiaoChenNeural',rate='+10%'); await c.save(f'/home/claude/vid/vo/{sid}.mp3')
        d=float(subprocess.check_output(['ffprobe','-v','error','-show_entries','format=duration','-of','csv=p=0',f'/home/claude/vid/vo/{sid}.mp3']).strip()); dur[sid]=d
    json.dump(dur,open('/home/claude/vid/vo/dur.json','w')); print(dur, sum(dur.values()))
asyncio.run(main())
