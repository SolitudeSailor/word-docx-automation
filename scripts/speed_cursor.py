"""Single-slot, disposable Word cursor renderer. No acknowledgements."""
import mmap,os,sys,time,subprocess,json
from pathlib import Path
class Feed:
    def __init__(self,hwnd):
        key='WordView'+os.urandom(12).hex()
        self.mem=mmap.mmap(-1,4096,tagname=key)
        self.seq=0
        self.child=subprocess.Popen([sys.executable,__file__,key,str(hwnd)],creationflags=subprocess.CREATE_NO_WINDOW)
    def post(self,role,x):
        data=json.dumps([role,x['start'],x['end']-1]).encode()
        self.seq+=1
        self.mem[0]=1
        self.mem[32:32+len(data)+1]=data+b'\0'
        self.mem[4:8]=self.seq.to_bytes(4,'little')
        self.mem[0]=0
    def close(self):
        self.mem[1]=1
        count=int.from_bytes(self.mem[8:12],'little')
        if self.child.poll() is None:
            try:self.child.terminate()
            except OSError:pass
        self.mem.close()
        return count

def messages(mem,h,mod):
    import pythoncom,win32gui,win32com.client
    pythoncom.CoInitialize()
    try:
        last=hits=0
        obj=None
        previous=None
        while not mem[1] and win32gui.IsWindow(h):
            time.sleep(.024)
            seq=mem[4:8]
            if mem[0] or not int.from_bytes(seq,'little') or seq==last:continue
            data=mem[32:512].split(b'\0')[0]
            if mem[0] or seq!=mem[4:8]:continue
            role,a,b=json.loads(data)
            try:
                if obj is None:
                    kids=[]
                    win32gui.EnumChildWindows(h,lambda k,_:kids.append(k) if win32gui.GetClassName(k)=='_WwG' and win32gui.IsWindowVisible(k) else None,None)
                    _,res=win32gui.SendMessageTimeout(kids[0],61,0,-16,2,120)
                    win=win32com.client.Dispatch(pythoncom.ObjectFromLresult(res,pythoncom.IID_IDispatch,0))
                    obj=object.__new__(mod.Cursors)
                    obj.win=win;obj.hwnd=h;obj.doc=win.Document
                    obj._ole=win._oleobj_;obj._id=obj._ole.GetIDsOfNames(0,'GetPoint')
                view=obj._view()
                if role=='table':b=min(b,a+2)
                box=obj._rect(a,b,view)
                if not box and seq==mem[4:8] and not mem[1]:
                    obj.win.ScrollIntoView(obj.doc.Range(a,min(a+1,b)),True)
                    box=obj._rect(a,b,view)
                if seq!=mem[4:8] or mem[0] or mem[1]:continue
                last=seq
                if not box:continue
                name=mod.owner(role)
                if previous:
                    yield dict(c='off',a=previous)
                    if previous!=name:yield dict(c='go',a=previous,dim=0)
                x,y=obj._tip(box)
                yield dict(c='go',a=name,x=x,y=y,dim=1,ms=32)
                yield dict(c='hit',a=name,box=box,text='')
                previous=name
                hits+=1;mem[8:12]=hits.to_bytes(4,'little')
            except Exception as exc:
                if os.getenv('WORD_DIAG'):print(repr(exc),file=sys.stderr,flush=True)
                obj=None
    finally:pythoncom.CoUninitialize()

if __name__=='__main__':
    import types
    from word_modes import overlay
    cls=overlay()
    mod=types.SimpleNamespace(**cls.__init__.__globals__)
    mem=mmap.mmap(-1,4096,tagname=sys.argv[1])
    h=int(sys.argv[2])
    sys.stdin=types.SimpleNamespace(buffer=(json.dumps(m).encode() for m in messages(mem,h,mod)))
    mod.serve(h)

