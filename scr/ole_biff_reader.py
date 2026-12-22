"""Minimal read-only OLE2 / BIFF8 reader for tabular .xls workbooks.
Uses Python standard library only, preserving data without Microsoft Excel.
"""
import struct
from datetime import datetime, timedelta
from pathlib import Path

FREE=0xFFFFFFFF; END=0xFFFFFFFE

class OLE:
    def __init__(self,path):
        self.data=Path(path).read_bytes(); h=self.data[:512]
        assert h[:8]==bytes.fromhex('D0CF11E0A1B11AE1'), 'Not an OLE2 file'
        self.sector_size=1<<struct.unpack_from('<H',h,30)[0]
        self.minisize=1<<struct.unpack_from('<H',h,32)[0]
        self.minicut=struct.unpack_from('<I',h,56)[0]
        nfat=struct.unpack_from('<I',h,44)[0]
        firstdir=struct.unpack_from('<I',h,48)[0]
        firstmini=struct.unpack_from('<I',h,60)[0]; nmini=struct.unpack_from('<I',h,64)[0]
        firstdif=struct.unpack_from('<I',h,68)[0]; ndif=struct.unpack_from('<I',h,72)[0]
        difat=list(struct.unpack_from('<109I',h,76)); di=firstdif
        for _ in range(ndif):
            sec=self.sector(di)
            difat.extend(struct.unpack_from(f'<{self.sector_size//4-1}I',sec))
            di=struct.unpack_from('<I',sec,self.sector_size-4)[0]
        fatbytes=b''.join(self.sector(s) for s in difat if s not in (FREE,END))
        self.fat=struct.unpack('<%dI'%(len(fatbytes)//4),fatbytes)
        dirdata=self.chain(firstdir)
        self.entries=[]
        for i in range(0,len(dirdata),128):
            e=dirdata[i:i+128]
            if len(e)<128: break
            name_len=struct.unpack_from('<H',e,64)[0]
            name=e[:max(0,name_len-2)].decode('utf-16le','replace') if name_len>=2 else ''
            kind=e[66]
            st=struct.unpack_from('<I',e,116)[0]
            size=struct.unpack_from('<Q',e,120)[0]
            if name: self.entries.append((name,kind,st,size))
        root=next((x for x in self.entries if x[1]==5),None)
        self.ministream=self.chain(root[2]) if root and root[3] else b''
        if firstmini != END and nmini:
            minidata=self.chain(firstmini)
            self.minifat=struct.unpack('<%dI'%(len(minidata)//4),minidata)
        else:self.minifat=[]
    def sector(self,n):
        p=512+n*self.sector_size
        return self.data[p:p+self.sector_size]
    def chain(self,start):
        seg=[]; seen=set(); idx=start
        while idx not in (END,FREE) and idx<len(self.fat):
            if idx in seen: break
            seen.add(idx); seg.append(self.sector(idx)); idx=self.fat[idx]
        return b''.join(seg)
    def get(self,name):
        rec=next((e for e in self.entries if e[0].lower()==name.lower()),None)
        if not rec:raise KeyError(name)
        _,_,idx,size=rec
        if size<self.minicut:
            out=[]; seen=set()
            while idx not in (END,FREE) and idx<len(self.minifat):
                if idx in seen:break
                seen.add(idx);pos=idx*self.minisize
                out.append(self.ministream[pos:pos+self.minisize]);idx=self.minifat[idx]
            return b''.join(out)[:size]
        return self.chain(idx)[:size]


def records(data):
    pos=0
    while pos+4<=len(data):
        tag, length=struct.unpack_from('<HH',data,pos)
        if pos+4+length>len(data):break
        yield pos,tag,data[pos+4:pos+4+length]
        pos+=4+length


def decode_sst(parts):
    # Parse SST string objects, where CONTINUE section begins with 1-byte unicode option if inside character data.
    p=0; off=0
    def getn(n):
        nonlocal p,off
        buf=b''
        while n:
            if p>=len(parts):raise ValueError('Unexpected SST end')
            take=min(n,len(parts[p])-off)
            if take==0:
                p+=1;off=0;continue
            buf+=parts[p][off:off+take];off+=take;n-=take
        return buf
    count,unique=struct.unpack('<II',getn(8))
    out=[]
    for _ in range(unique):
        cch,flags=struct.unpack('<HB',getn(3))
        rich=bool(flags&8); ext=bool(flags&4); is16=bool(flags&1)
        nrich=struct.unpack('<H',getn(2))[0] if rich else 0
        nextlen=struct.unpack('<I',getn(4))[0] if ext else 0
        rem=cch; pieces=[]
        while rem:
            if p>=len(parts):raise ValueError('String crosses missing SST data')
            if off==len(parts[p]):
                p+=1;off=0
                if p>=len(parts):raise ValueError('Truncated SST CONTINUE')
                # CONTINUE continuation text starts with 1-byte compression flag
                is16=bool(parts[p][off]&1);off+=1
            unit=2 if is16 else 1
            take=min(rem,(len(parts[p])-off)//unit)
            if take==0:
                p+=1;off=0
                if p<len(parts):is16=bool(parts[p][off]&1);off+=1
                continue
            val=parts[p][off:off+take*unit]
            pieces.append(val.decode('utf-16le' if is16 else 'latin1','replace'))
            off+=take*unit;rem-=take
        if nrich: getn(4*nrich)
        if nextlen: getn(nextlen)
        out.append(''.join(pieces))
    return out


def rknum(x):
    raw=x&0xFFFFFFFC
    if x&2:
        value=struct.unpack('<i',struct.pack('<I',x))[0]>>2
    else:
        value=struct.unpack('<d',struct.pack('<Q',raw<<32))[0]
    return value/100 if x&1 else value

class BIFF:
    def __init__(self,path):
        self.path=path; self.ole=OLE(path);self.data=self.ole.get('Workbook')
        self.sheets=[];self.sst=[];self.date1904=False
        allrec=list(records(self.data))
        for index,(p,tag,b) in enumerate(allrec):
            if tag==0x85:
                # BOUNDSHEET8 4-offset 1-visibility 1-type 1-charlen 1-flags
                off,vis,typ,cch,flag=struct.unpack_from('<IBBBB',b,0)
                name=b[8:8+(cch*2 if flag&1 else cch)].decode('utf-16le' if flag&1 else 'latin1','replace')
                self.sheets.append((name,off,typ))
            if tag==0x22:
                self.date1904=bool(struct.unpack('<H',b[:2])[0])
            if tag==0xfc:
                parts=[b]
                j=index+1
                while j<len(allrec) and allrec[j][1]==0x3c:
                    parts.append(allrec[j][2]);j+=1
                self.sst=decode_sst(parts)
        self.nstrings=len(self.sst)
    def rows(self, name, maxrows=None):
        found=next((s for s in self.sheets if s[0].lower()==name.lower()),None)
        if not found:raise KeyError(name)
        data=self.data;off=found[1]; cells={}; maxrow=0
        pos=off; pending_string_cell=None
        while pos+4<=len(data):
            tag,n=struct.unpack_from('<HH',data,pos)
            if pos+4+n>len(data):break
            b=data[pos+4:pos+4+n];pos+=4+n
            if tag==0x0a:break
            if tag==0xfd: # LABELSST
                r,c,xf,sid=struct.unpack_from('<HHHI',b)
                cells[(r,c)]=self.sst[sid] if sid<len(self.sst) else '';maxrow=max(maxrow,r)
            elif tag==0x203: # NUMBER
                r,c,xf,val=struct.unpack_from('<HHHd',b)
                cells[(r,c)]=val;maxrow=max(maxrow,r)
            elif tag==0x27e:
                r,c,xf,rk=struct.unpack_from('<HHHI',b)
                cells[(r,c)]=rknum(rk);maxrow=max(maxrow,r)
            elif tag==0xbd: # MULRK
                r,firstcol=struct.unpack_from('<HH',b)
                lastcol=struct.unpack_from('<H',b,len(b)-2)[0]
                for i,c in enumerate(range(firstcol,lastcol+1)):
                    rk=struct.unpack_from('<I',b,4+i*6+2)[0]
                    cells[(r,c)]=rknum(rk)
                maxrow=max(maxrow,r)
            elif tag==0x204: # LABEL  (BIFF old)
                if len(b)>=8:
                    r,c,xf,sz=struct.unpack_from('<HHHH',b)
                    cells[(r,c)]=b[8:8+sz].decode('latin1','replace');maxrow=max(maxrow,r)
            elif tag==0x6: # FORMULA with cached result
                r,c,xf=struct.unpack_from('<HHH',b)
                valbytes=b[6:14]
                if valbytes[6:]!=b'\xff\xff':
                    cells[(r,c)]=struct.unpack('<d',valbytes)[0]
                else:
                    ty=valbytes[0]
                    if ty==1:cells[(r,c)]=bool(valbytes[2])
                    elif ty==2:cells[(r,c)]='ERROR'
                    elif ty==0:pending_string_cell=(r,c)
                maxrow=max(maxrow,r)
            elif tag==0x207 and pending_string_cell:
                # STRING result for FORMULA
                cch,flag=struct.unpack_from('<HB',b)
                s=b[3:3+(2*cch if flag&1 else cch)]
                cells[pending_string_cell]=s.decode('utf-16le' if flag&1 else 'latin1','replace')
                pending_string_cell=None
            if maxrows and maxrow>=maxrows: break
        if not cells:return []
        width=max(c for r,c in cells)+1
        result=[[None]*width for _ in range(min(maxrow+1,maxrows or maxrow+1))]
        for (r,c),v in cells.items():
            if r<len(result):result[r][c]=v
        return result

if __name__=='__main__':
    import sys
    f=BIFF(sys.argv[1]);print('SHEETS',f.sheets,'SST',f.nstrings)
    for name,_,typ in f.sheets:
        if typ!=0:continue
        rows=f.rows(name,20)
        print('\nSHEET',name,'rows scanned',len(rows),'sample columns',len(rows[0]) if rows else 0)
        for i,row in enumerate(rows[:12]):
            print(i+1,[(chr(65+j) if j<26 else j,str(v)[:80]) for j,v in enumerate(row) if v is not None][:14])
