; 7-zip is an open source archiver that supports multiple archive formats.
; Usage of 7z.dll requires custom COM interfaces (see implementations below).
; Mcode is used where 7z uses multithreading (e.g. to read files).
; Mcode only tested for 64 bit AHK (32 bit Mcode not tested).

; To create or open archive:
; arc := archive("test.7z")

; To set password:
; arc.pwd := "Password"

; To set compression options:
; arc.SetProperties("x",9,"m","PPMd")
; compression options are in pairs
; above means x9 (maximum compression), mPPMd (method PPMd)

; To add a file to archive:
; arc.add(A_ScriptName)

; 7z allows the same file to be added multiple times. 
; if you don't want that, you will need to implement code to scan the archive and exclude the same file.

; To add multiple files:
; arc.add("file1","file2","file3","**\*.ahk","**\7z.dll")
; **\ for recursive search (**\ means 0 or more directory levels similar to unix glob)

; To add a memory buffer as a file:
; arc.write(buffer,"destination_name")

; To list files in archive
; arc.list()

; To extract files
; arc.extract("destination_path")

; To extract a single file to a memory buffer
; buf := arc.read("7z.ahk")

; To delete a file
; arc.delete("7z.ahk")

; [Codebox=autohotkey file=7z.ahk]; AHK class for accessing 7z and other archives using 7z.dll
#Requires AutoHotkey v2.0
#DllLoad "7z.dll"
#DllLoad "oleaut32.dll"
arc:=archive("test.7z")
arc.SetProperties("x",9,"m","PPMd")
arc.pwd:="Test"	
arc.add("*.*")
buf := FileRead(A_ScriptFullPath,"RAW")
arc.write(buf,"7z2.ahk")
MsgBox arc.list()
arc.delete("7z2.ahk")
MsgBox arc.list()
arc.extract("dest")
if buf:=arc.read("7z.ahk") {
	MsgBox buf.size " bytes"
	MsgBox StrGet(buf,"UTF-8")
}
exitapp

; 7z uses COM interfaces to communicate
; The 7z ComObj is created using Dllcall CreateObject with guid and interface id 
;
; GUIDs and interface IDs are in Guid.txt
; Handler GUIDs are {23170F69-40C1-278A-1000-000110xx0000} e.g.
;  01 Zip = {23170f69-40c1-278a-1000-000110010000}
;  02 BZip2
;  03 Rar
;  04 Arj
;  05 Z
;  06 Lzh
;  07 7z	= {23170f69-40c1-278a-1000-000110070000}
;  08 Cab...
;
; Interface IIDs are {23170F69-40C1-278A-0000-00yy00xx0000}
; IInArchive = 06,60 = "{23170F69-40C1-278A-0000-000600600000}" 
;	x(Open(IInStream *stream, const UInt64 *maxCheckStartPosition, IArchiveOpenCallback *openCallback)) \
;	x(Close()) \
;	x(GetNumberOfItems(UInt32 *numItems)) \
;	x(GetProperty(UInt32 index, PROPID propID, PROPVARIANT *value)) \
;	x(Extract(const UInt32 *indices, UInt32 numItems, Int32 testMode, IArchiveExtractCallback *extractCallback)) \
;	x(GetArchiveProperty(PROPID propID, PROPVARIANT *value)) \
;	x(GetNumberOfProperties(UInt32 *numProps)) \
;	x(GetPropertyInfo(UInt32 index, BSTR *name, PROPID *propID, VARTYPE *varType)) \
;	x(GetNumberOfArchiveProperties(UInt32 *numProps)) \
;	x(GetArchivePropertyInfo(UInt32 index, BSTR *name, PROPID *propID, VARTYPE *varType)) 
; IOutArchive {23170F69-40C1-278A-0000-000600A00000}
;  x(UpdateItems(ISequentialOutStream *outStream, UInt32 numItems, IArchiveUpdateCallback *updateCallback)) 
;		numItems = total number of items in output archive
;  x(GetFileTimeType(UInt32 *type))
;
; After creating the 7z ComObj, call the methods via ComCall
; 7z methods start at 3 (after QueryInterface, AddRef, Release)
; So to open archive
; 1) DllCall("7z.dll\CreateObject","Ptr",guid,"Ptr",iid,"Ptr*",&obj:=0,"HRESULT")
; 2) ComCall(3,obj,"Ptr",InStream,"Int64*",0,"Ptr",OpenCallBack)
;
; User must implement COM interfaces for IInStream, IOutStream, Callbacks, password 
; The interface descriptions are in IArchive.h, IPassword.h, IStream.h, PropID.h...
; See: https://dspace.cuni.cz/bitstream/handle/20.500.11956/36190/DPTX_2010_1__0_258843_0_89357.pdf
; also https://github.com/cielavenir/mini7z
;
; Use Buffer() to implement a COM interface stucture.
; The first entry is always a pointer to a Virtual Table.
; The subsequent entries are used to store user data.
; 
; The virtual table is a list of methods addresses (pointers).
; The addresses can be created using CallBackCreate (but see below).
; First three methods are always QueryInterface, AddRef, Release
; The first parameter in each method is always the COM interface
; (to allow the method to access user data stored in the interface).
; Other than addref/release, the methods return HRESULT, e.g. 0 for S_OK
;
; QueryInterface is called by 7z to get additional interfaces.
; AddRef / Release are called to increment/decrement usage count.
; When usage count is 0, interface can be freed, and for
; file stream interfaces, the file should be closed.
; AddRef / Release should return the object usage count.
; AddRef should be called for every new copy of an interface pointer.
; So if one return a copy in e.g. QueryInterface, AddRef should be called.
;
; Some methods receive/return special parameters
;  BSTR
;	Creator must create it with SysAllocString.
;	Receiver must free it using SysFreeString.
;
;  PROPVARIANT
;	Correct data type must be used.
;	Otherwise 7z will throw ncorrect parameter error.
;	They are cleared with PropVariantClear
;	Propvariants are always 8 byte aligned
;
;  FILETIME
;	Number of 100-nanosecond intervals since January 1, 1601 (UTC). 
;	Stored as two 32-bit unsigned integers, dwLowDateTime and dwHighDateTime.
;	May not be 8 byte aligned
;
; 7z uses separate threads for IInStream to read files when adding multiple files.
; CallBackCreate cannot be used as interruption of a callback by another callback crashes AHK.
; SyncCallBackCreate cannot be used, as it locks the threads.
; So IInStream uses self-contained MCode.
; If MCode is not used, then only one file can be added at a time.

class archive {
	__New(fn,volsize:=0,tmp:="~", ext:="7z") {
		; Initialize COM interfaces & variables
		this.IArchiveOpenCallback:=vt(OpenSetTotal, OpenSetCompleted)	
		this.IArchiveOpenVolumeCallback:=vt(VolGetProperty,GetStream)
		this.IArchiveExtractCallback:=vt(SetTotal, SetCompleted, GetOutStream, PrepareOperation, SetOperationResult)
		this.IArchiveUpdateCallback:=vt(SetTotal, SetCompleted, GetUpdateItemInfo, GetProperty, GetInStream, SetOperationResult)
		this.ICryptoGetTextPassword:=vt(CryptoGetTextPassword)
		this.ICryptoGetTextPassword2:=vt(CryptoGetTextPassword2)
		this.fn := fn, this.volsize:=volsize, this.tmp:=tmp
		this.pwd:="", this.ask:="", this.timeformat:="yyyy-MM-dd hh:mm:ss"

		; Create 7z Com Objects for reading and writing. See GUID.txt in 7z source.
		; {23170F69-40C1-278A-1000-000110xx0000} Handler GUID, x:=offset 13
		Numput("Int64",0x278A40C123170F69,"Int64",0x071001000010, codec:=Buffer(32))
		; {23170F69-40C1-278A-0000-000600600000} IInArchive interface
		Numput("Int64",0x278A40C123170F69,"Int64",0x600006000000, iid:=codec.ptr+16) 
		this.tar:=hd:="" ; identify archive format by file header & file extension
		if fn is String {
			ext := StrLower(RegExReplace(RegExReplace(fn,"\.001$"),".+\."))	; get file format by ext
			this.tar:=RegExReplace(fn ".tar","i)(.*)\.t(?:ar\.[^\\]+|[gb]z)(\.tar)|.*","$1$2")
			try f:=FileOpen(fn,"r"), hd:=Format("{:016x}",f.ReadInt64()), f.Close()
		} else if fn is Buffer {
			Loop n:=min(8,fn.size) 
				hd .= Format("{:02x}",NumGet(fn,n-A_Index,"UChar"))
		}
		id:=map("zip",1,"bz2",2,"rar",3,"arj",4,"z",5,"lzh",6,"7z",7,"cab",8,"rar5",0xCC,"tar",0xEE,"gz",0xEF,"tgz",0xEF,"tbz",2)
		magic:="1c27afbc7z37$(*MARK:7z)|(0403|0605|0807)4b50$(*MARK:zip)|01071a21726152$(*MARK:rar5)|00071a21726152$(*MARK:rar)"
			. "|4643534d$(*MARK:cab)|685a42$(*MARK:bz2)|ea60$(*MARK:arj)|606c2d$(*MARK:lzh)|8b1f$(*MARK:gz)"
		if RegExMatch(hd,magic,&x)	; try header detection, first byte in header is the last hexcode in the match
			NumPut("UChar",id[x.mark],codec,13)
		else if id.Has(ext) 
			NumPut("UChar",id[ext],codec,13)
		else throw Error(ext " not recognised.",-1)
		DllCall("7z\CreateObject","Ptr",codec,"Ptr",iid,"Ptr*",&reader:=0)
		this.ext:=ext, this.reader:=reader
		try this.writer:=ComObjQuery(reader,"{23170F69-40C1-278A-0000-000600A00000}")
		catch { ; note: 7z cannot create some archive types (e.g. rar)
			NumPut("UChar",0xA0,iid,13)
			DllCall("7z\CreateObject","Ptr",codec,"Ptr",iid,"Ptr*",&writer:=0)
			this.writer:=writer
		}
		return

		vt(methods*) {	
			interface:=Buffer(A_PtrSize*(methods.length+4)).DefineProp('__Delete', { call: __Delete })
			p:=NumPut("Ptr",interface.ptr+A_PtrSize,interface)
			for f in [QueryInterface,AddRef,Release,methods*]
				p:=NumPut("Ptr",CallBackCreate(f),p)
			return interface

			__Delete(i) {
				Loop (i.size // A_PtrSize)-1
					CallBackFree(NumGet(i,A_Index*A_PtrSize,"Ptr"))
			}
		}

		QueryInterface(p, riid, ppvObject) {	
		; {23170F69-40C1-278A-0000-000300030000} IInStream
		; {23170F69-40C1-278A-0000-000300040000} IOutStream
		; {23170F69-40C1-278A-0000-000500100000} ICryptoGetTextPassword (IArchiveOpenCallback / IArchiveExtractCallback)
		; {23170F69-40C1-278A-0000-000500110000} ICryptoGetTextPassword2 (IArchiveUpdateCallback)
		; {23170F69-40C1-278A-0000-000600300000} IArchiveOpenVolumeCallback (IArchiveOpenCallback / IArchiveExtractCallback)
			switch NumGet(riid,8,"Int64") {
				case 0x30003000000, 0x40003000000: NumPut("Ptr",p,ppvObject)
				case 0x100005000000: NumPut("Ptr",this.ICryptoGetTextPassword.ptr,ppvObject)
				case 0x110005000000: NumPut("Ptr",this.ICryptoGetTextPassword2.ptr,ppvObject)
				case 0x300006000000: NumPut("Ptr",this.IArchiveOpenVolumeCallback.ptr,ppvObject)
								 this.vol := this.fn	; initialize for volume callback
				default:
					; DllCall("ole32.dll\StringFromGUID2", "ptr", riid, "ptr", buf := Buffer(78), "int", 39)
					; name := "?"
					; for n in ["reader","writer","updater","readmem","writemem","IArchiveExtractCallback","IArchiveUpdateCallback"]
					;	try if (p=this.%n%) || (p=this.%n%.ptr) 
					;		name := n
					; MsgBox name ":" StrGet(buf)
					return 0x80004002	; E_NOINTERFACE
			}
			; DllCall("ole32.dll\StringFromGUID2", "ptr", riid, "ptr", buf := Buffer(78), "int", 39)
			; MsgBox A_Clipboard:=StrGet(buf)
			return 0
		}
		AddRef(p) => 1
		Release(p) => 0

		; IArchiveOpenCallback(x) 
		;  x(SetTotal(const UInt64 *files, const UInt64 *bytes)) 
		;  x(SetCompleted(const UInt64 *files, const UInt64 *bytes)) 
		OpenSetTotal(p, files, bytes) => 0 
		OpenSetCompleted(p, files, bytes) => 0

		; IArchiveOpenVolumeCallback(x)	
		; x(GetProperty(PROPID propID, PROPVARIANT *value)) \
		; x(GetStream(const wchar_t *name, IInStream **inStream))
		; This is for custom multivolume archives e.g.
		;	.part01.rar to .part99.rar
		;	.part1.rar to .partNNN.rar
		;	.cab, part2.cab, ...
		; 	.rar, r00, r01... 
		; 	.zip, z01, ...
		; For multivolume 7z.001, archive is simply split, and requires
		; IInStream that streams all archive volumes as one 'virtual' file
		VolGetProperty(p,propid,pv) {
		; If kpidName (4) requested, return the path of the current volume
			DllCall("ole32\PropVariantClear", "ptr", pv)
			if propid=4 || propid=3 {	; should usually ask 4
				if !FileExist(vol := this.vol)
					throw("Multi-volume archive: " this.vol " not found.")
				NumPut("Int64",8,"Ptr",DllCall('oleaut32\SysAllocString','Ptr',StrPtr(vol),'Ptr'),pv)
			; Lines below not needed? 7z usually only call GetProperty once
				if p:=RegExMatch(vol,"i)\.part\K(0\d+)(\.)",&n) 
					this.vol := SubStr(vol,1,p-1) SubStr("00" n.1+1,-n.len[1]) SubStr(vol,n.pos[2])
				else if p:=RegExMatch(vol,"i)\.part\K(\d+)(\.)",&n) 
					this.vol := SubStr(vol,1,p-1) n.1+1 SubStr(vol,n.pos[2])
				else if p:=RegExMatch(vol,"i)\.rar$")
					this.vol := SubStr(vol,1,p+1) "00"
				else if p:=RegExMatch(vol,"i)\.zip")
					this.vol := SubStr(vol,1,p+1) "01"
				else if p:=RegExMatch(vol,"i)\.cab")
					this.vol := SubStr(vol,1,p) "part2.cab"
				else if p:=RegExMatch(vol,"i)\.[a-z]\K\d\d",&n)	; eg. r01
					this.vol := SubStr(vol,1,p-1) SubStr("0" n[]+1,-2)
			}
			return 0
		}
		GetStream(p,name,instream) {
		;  Open the specified file and return a new IInStream object.
		;  Should close old IInStream objects
			this.input:=IInStream(StrGet(name))
			NumPut("Ptr",this.input.ptr,instream)
		}

		; IProgress(x) 
		;  x(SetTotal(UInt64 total)) 
		;  x(SetCompleted(const UInt64 *completeValue)) 
		;
		; {23170F69-40C1-278A-0000-000600200000} IArchiveExtractCallback (inherits IProgress)
		; SetTotal, SetCompleted, GetStream, PrepareOperation, SetOperationResult
		;  x(GetStream(UInt32 index, ISequentialOutStream **outStream, Int32 askExtractMode)) 
		;  x(PrepareOperation(Int32 askExtractMode)) 
		;  x(SetOperationResult(Int32 opRes)) 
		SetTotal(p, total) => 0 ; 2nd 
		SetCompleted(p, completedValue) => 0	; 3rd
		GetOutStream(p, index, outStream, askExtractMode) {	; askExtractMode: kExtract 0, kTest 1, kSkip 2
			ComCall(6,this.reader,"Int",index,"Int",3,"Ptr",pv:=Buffer(A_PtrSize*2+8,0)) 
			if pstr:=NumGet(pv,8,"Ptr")	; get file path from archive handler
				this.iof := StrGet(pstr)
			else if this.tar
				this.iof := this.tar
			else this.iof := RegExReplace(this.fn,"i)(\.\d{3})?\.[a-z]+$|\.[a-z]+(\.\d{3})?$")
			DllCall("ole32\PropVariantClear", "ptr", pv)
			if !askExtractMode {	; kExtract 0
				if Type(this.dest) != "Buffer"  {
					this.iof:=this.dest "\" this.iof
					DirCreate(RegExReplace(this.iof,"\\[^\\]+$"))
					io:=IOutStream(this.iof)
				} else io:=IOutBuf(this.dest)
				NumPut("Ptr",io.ptr,outStream)
			} else NumPut("Ptr",0,outStream) ; kTest / kSkip
			Return 0 ; S_OK
		}
		PrepareOperation(p, askExtractMode) => 0	; 5th
		SetOperationResult(p, opRes) {
			static res:=["Unsupported Method","Data Error","CRC Error","Unavailable","Unexpected End","Data After End","Is Not Archive","Headers Error", "Wrong Password"]
			if opRes	; kOK = 0
				MsgBox this.iof " " res[opRes]
			return 0
		}

		; IProgress(x) 
		;	x(SetTotal(UInt64 total)) 
		;	x(SetCompleted(const UInt64 *completeValue)) 
		;
		; IArchiveUpdateCallback: SetTotal, SetCompleted, GetUpdateItemInfo, GetProperty, GetStream, SetOperationResult
		;	x(GetUpdateItemInfo(UInt32 index, Int32 *newData, Int32 *newProps, UInt32 *indexInArchive)) \
		;	x(GetProperty(UInt32 index, PROPID propID, PROPVARIANT *value)) \
		;	x(GetStream(UInt32 index, ISequentialInStream **inStream)) \
		;	x(SetOperationResult(Int32 operationResult)) \
		GetUpdateItemInfo(p, index, newData, newProps, arcidx) {
		; Index: specifies the zero-based index of the current item in the list of source files provided by the caller
		; NewData (output): Set to 1 if the item has new data (needs compression), 0 otherwise.
		; newProperties (output): Set to 1 if the item has new properties (needs metadata update), 0 otherwise.
		; indexInArchive (output): The index of the item as it currently exists in the target archive (if updating an existing archive), 
		;						or -1 if the item is new or irrelevant to the existing archive state.
		; Add new item: newdata := 1, arcidx := -1
		; Keep item: newdata := 0, newprops := 0, arcidx := index of file in original archive
		; (Delete item: newdata := 0, arcidx := -1; ? can crash; better just skip the deleted archive item)
			if this.keep is array {
				if index < this.keep.length {
					NumPut("Int",0,newData), NumPut("Int",0,newProps)
					NumPut("Int",this.keep[index+1],arcidx)
				} else NumPut("Int",1,newData), NumPut("Int",1,newProps), NumPut("Int",-1,arcidx)
			} else if index<this.keep
				NumPut("Int",0,newData), NumPut("Int",0,newProps), NumPut("Int",index,arcidx)	
			else NumPut("Int",1,newData), NumPut("Int",1,newProps), NumPut("Int",-1,arcidx)
			return 0
		}
		GetProperty(p, index, propid, pv) {
		; Called to retrieve specific properties for the item at the given index (e.g., kpidPath, kpidSize, kpidLastWriteTime)
			DllCall("ole32\PropVariantClear", "ptr", pv)	; initialize to VT_EMPTY
			if this.src is Buffer {
				switch propid { 
					case 3: NumPut("Int64",8,"Ptr",DllCall('oleaut32\SysAllocString','Ptr',StrPtr(this.path),'Ptr'),pv)
					case 6: NumPut("Int64",11,"Int",0,pv)
					case 7: NumPut("Int64",21,"Int64",this.src.size,pv)
					case 9: NumPut("Int64",19,"Int",this.attr,pv)
					case 10,11,12: NumPut("Int64",64,"Int64",DateDiff(this.ftime,"1601","s")*10000000,pv)
					case 21: NumPut("Int64",11,"Int",0,pv) ; sfx
					case 40: NumPut("Int64",19,"Ptr",0,pv)	; kpidTimeType: windows time 
					case 28, 53, 99, 25, 100, 26, 90, 54: 
					default:
						MsgBox "Memory IArchiveUpdateCallback - PropID: " propid " " this.path
				}
			} else {
				if this.keep is array
					fd := this.src[index-this.keep.length+1]
				else fd := this.src[index-this.keep+1]
				switch propid { 
				; 7z handler asks for 9, 12, 3, 6, 21, 7
				; zip handler asks for 9, 3, 6, 12, 28, 7, 40 (timetype)
					case 3: NumPut("Int64",8,"Ptr",DllCall('oleaut32\SysAllocString','Ptr',fd.ptr+40,'Ptr'),pv)
					case 6: NumPut("Int64",11,"Int",0,pv)
					case 7: NumPut("Int64",21,"Int64",NumGet(fd,"Int64"),pv)	; size
					case 9: NumPut("Int64",19,"Int",NumGet(fd,32,"UInt"),pv)	; attrib
					case 10,11,12: NumPut("Int64",64,"Int64",NumGet(fd,propid*8-72,"Int64"),pv)	; cTime, aTime, mTime
					case 21: NumPut("Int64",11,"Int",0,pv) ; VT_BOOL ; isAnti (sfx)
					case 28:	; comment, called by zip handler
					case 40: NumPut("Int64",19,"Ptr",0,pv)	; time format
					case 53:	; kpidPosixAttrib, for .tar archive
					case 99: 	; kpidUserId
					case 25:	; kpidUser
					case 100:	; kpidGroupId
					case 26:	; kpidGroup
					case 90:	; kpidHardLink
					case 54:	; kpidSymLink
					default:
						MsgBox "IArchiveUpdateCallback - PropID: " propid " " StrGet(fd.ptr+40)
				}
			}
			return 0
		}
		GetInStream(p, index, inStream) { 
		; Called to obtain an input stream (ISequentialInStream) for the data of the item at the given index. 
		; This is where the application provides the actual file data to be compressed and written to the archive.
			if type(this.src) != "Buffer" {
				if this.keep is array
					fd := this.src[index-this.keep.length+1]
				else fd := this.src[index-this.keep+1]
				io:=IInStream(this.iof:=StrGet(fd.ptr+40))
			} else io:=IInBuf(this.src)
			NumPut("Ptr",io.ptr,inStream)
			Return 0 ; S_OK
		}

		; For getting password to open archive
		CryptoGetTextPassword(p,password) {
			if !this.pwd {
				o:=InputBox("Please Enter Password",this.fn)
				if o.result="Cancel"
					return 0x80004004	; return E_ABORT 0x80004004 stops extraction; return S_FALSE (0x00000001) continues extraction without password
				this.pwd := o.value
			}
			NumPut("Ptr",DllCall('oleaut32\SysAllocString','Ptr',StrPtr(this.pwd),'Ptr'),password)
			return 0
		}

		; For getting password to encrypt archive
		; CryptoGetTextPassword2(Int32 *passwordIsDefined, BSTR *password)
		; Caller sets BSTR value as NULL (no string).
		; if passwordIsDefined := 1, *password contains password string
		CryptoGetTextPassword2(p,passwordIsDefined,password) {
			if this.ask {
				o:=InputBox("Please Set Password",this.fn,,this.pwd)
				if o.result="OK" 
					this.pwd:=o.value
			}
			if this.pwd {
				bstr:=DllCall('oleaut32\SysAllocString','Ptr',StrPtr(this.pwd),'Ptr')
				NumPut("Int",1,passwordIsDefined)
				NumPut("Ptr",bstr,password)
			} else NumPut("Int",0,passwordIsDefined)
			return 0
		}
	}

	__Delete() {
		ComCall(2,this.reader)	; Reader.Release()
	}

	; IInStream {23170F69-40C1-278A-0000-000300030000}
	; For reading archives that have been simply split
	; dwDesiredAccess: GENERIC_WRITE 0x40000000, GENERIC_READ 0x80000000
	; dwShareMode: FILE_SHARE_DELETE=4, FILE_SHARE_READ=1, FILE_SHARE_WRITE=7
	; CREATE_NEW=1, CREATE_ALWAYS=2, OPEN_EXISTING=3, OPEN_ALWAYS=4, TRUNCATE_EXISTING=5
	Open() {
		fn:=this.fn, this.readpos:=unset
		if fn is Buffer {
			input:=IInBuf(fn)
		} else if -1!=h:=DllCall('CreateFile','ptr',strptr(fn),'uint',0x80000000,'uint',7,'ptr',0,'uint',3,'uint',0,'ptr',0,'ptr') {
			ref:=1, pos:=0
			; if 7z.001 / .001.7z setup support for split archives
			if f:=RegExMatch(fn,".*\.\K001\b") { 
				pre:=SubStr(fn,1,f-1) "{:03}" SubStr(fn,f+3)
				vol:=1, sizes:=[], sz:=0
				Loop {
					if FileExist(f:=Format(pre,A_Index)) 
						sizes.push(sz+=FileGetSize(f))
					else break
				}
			}	
			input := vt(QueryInterface,AddRef,Release,Read,Seek)
		} else return 0
		reader := this.reader, this.readpos:=0
		if r:=ComCall(3,reader,"Ptr",input,"int64*",0,"Ptr",this.IArchiveOpenCallback) ; Open
			throw OsError(r)
		return reader
	
		QueryInterface(p, riid, ppvObject) {
			; {23170F69-40C1-278A-0000-000300030000}	IInStream 
			if NumGet(riid,13,"Char")=3 { 
				NumPut("Ptr",p,ppvObject)
				ref++
				return 0
			}
			return 0x80004002	; E_NOINTERFACE
		}
		
		AddRef(this) => ++ref
		
		Release(this) {
			ref--
			if !ref
				DllCall("CloseHandle","Ptr",h)
			return ref
		}
	
		Read(p, data, size, processed) {
			if DllCall("ReadFile","Ptr",h,"Ptr",data,"UInt",size,"Int*",&done:=0,"Ptr",0) {
				if isSet(vol) { ; multivolume archive
					While (size>done) && FileExist(f:=Format(pre,vol+1)) {
						DllCall("CloseHandle","Ptr",h), vol++
						h:=DllCall('CreateFile','ptr',strptr(f),'uint',0x80000000,'uint',7,'ptr',0,'uint',3,'uint',0,'ptr',0,'ptr')
						DllCall("ReadFile","Ptr",h,"Ptr",data+done,"UInt",size-done,"Int*",&more:=0,"Ptr",0)
						done+=more
					} 
					pos+=done
				}
				if processed
					NumPut("Int64",done,processed)
				if pos>this.readpos
					this.readpos:=pos
				return 0
			}
			MsgBox "Read error with " fn (IsSet(vol)? ", vol " vol : ", ") " size:" size " bytes; " OsError().Message
			return 0x80004005	; E_FAIL
		}
	
		Seek(p, offset, origin, newpos) {	; FILE_BEGIN 0; FILE_CURRENT 1; FILE_END 2
			if !IsSet(vol) {
				if DllCall("SetFilePointerEx","Ptr",h,"Int64",offset,"Ptr",newpos,"UInt",origin) 
					return 0
			} else { ; multivolume seek, convert to absolute offset
				if origin=1 
					offset += pos
				else if origin=2	; end
					offset += sizes[-1]
				if offset=pos {	; if offset unchanged
					if newpos
						NumPut("Int64",pos,newpos)
					return 0
				}	
				Loop sizes.length
					if offset <= sizes[A_Index] {
						if vol!=A_Index {
							vol:=A_Index, f:=Format(pre,A_Index)
							DllCall("CloseHandle","Ptr",h)
							h:=DllCall('CreateFile','ptr',strptr(f),'uint',0x80000000,'uint',7,'ptr',0,'uint',3,'uint',0,'ptr',0,'ptr')
						}
						if A_Index>1 {
							pos := sizes[A_Index-1]
							offset -= pos
						} else pos:=0
						break
					}
				if DllCall("SetFilePointerEx","Ptr",h,"Int64",offset,"Int64*",&np:=0,"UInt",0) {
					pos+=np
					if newpos
						NumPut("Int64",pos,newpos)
					return 0
				}
			}
			o:=["FILE_BEGIN","FILE_CURRENT","FILE_END"]
			MsgBox "Open: Seek error with " fn (IsSet(vol)? ", vol " vol : ", ") ", offset: " offset ", origin: " o[origin+1] " " OsError().Message
			return 0x80004005	; E_FAIL
		}
	}

	; {23170F69-40C1-278A-0000-000300040000} IOutStream
	; For saving simple split archives 
	Save(numItems)	{
		fn:=this.fn

		; for saving to buffer
		if fn is Buffer {
			output:=IOutBuf(fn)
			ComCall(3,this.writer,"Ptr",output,"int",numItems,"Ptr",this.IArchiveUpdateCallback)
			ComCall(4,this.reader)	; close reader
			return numItems
		}

		; try support tar.gz / .tgz / tar.bz2 / .tbz...
		if tar:=this.tar {
			tarfile:=archive(tar,,,"tar")
			tarfile.keep:=this.keep
			tarfile.src:=this.src
			tarfile.Save(tarItems:=numItems)
			tarfile:=unset
			this.src:=this.Glob(,,tar)
			this.keep:=0
			numItems:=1
		}
	
		; set up temp file name if updating exiting archive
		if tmp:=FileExist(fn) && this.tmp {
			old:=fn, tmp:=StrReplace(this.tmp,"$","$$")	; handle $ for regexreplace
			if InStr(tmp,"\")	; if tmp directory
				fn:=RegExReplace(fn,"(.*\\)?([^\\]+)$", tmp "$2")
			else fn:=RegExReplace(fn,"[^\\]+$", tmp "$0")
		}

		pending:=[], pos:=0, ref:=1
		if volsize:=this.volsize {
			if f:=RegExMatch(fn,".*\.\K001\b")
				pre:=SubStr(fn,1,f-1) "{:03}" SubStr(fn,f+3)
			else pre:=fn ".{:03}", this.fn := fn .= ".001"
			
			if RegExMatch(volsize,"(\d+)(.)",&n)	; volume size suffix
				volsize:=n.1 * 1024 ** InStr("kmgt",n.2)
			avail:=volsize, sizes:=[0], vol:=1
		}

		if tmp 
			h:=DllCall('CreateFile','ptr',strptr(fn),'uint',0x40000000,'uint',7,'ptr',0,'uint',2,'uint',0,'ptr',0,'ptr')
		else h:=DllCall('CreateFile','ptr',strptr(fn),'uint',0x40000000,'uint',7,'ptr',0,'uint',4,'uint',0,'ptr',0,'ptr') 
		output:=vt(QueryInterface, AddRef, Release, Write, Seek, SetSize)
		ComCall(3,this.writer,"Ptr",output,"int",numItems,"Ptr",this.IArchiveUpdateCallback)
		; UpdateItems(ISequentialOutStream *outStream, UInt32 numItems, IArchiveUpdateCallback *updateCallback))
		; This actually writes a new archive. To write to existing archive, there are two options
		; 1) Write to tmp file then rename back, this is the default (safest)
		; 2) Delay write until archive has been read, but risky, can damage existing archive
		ComCall(4,this.reader)	; close reader
		this.readpos:=unset
		for b in pending {	; option 2, delay write
			Seek(0,b.pos,0,0)
			Write(0,b.ptr,b.size,0)
		}
		DllCall("CloseHandle","Ptr",h)
		if tmp {	; option 1, rename tmp
			if volsize	{	; multi-volume rename
				if p:=RegExMatch(old,".*\.\K001\b")
					pre2:=SubStr(old,1,p-1) "{:03}" SubStr(old,p+3)
				else pre2:=old ".{:03}"
				while FileExist(f:=Format(pre,A_Index))
					FileMove(f, Format(pre2,A_Index), 1)
			} else FileMove(fn, old, 1)
		} 
		if volsize && vol:=sizes.length { 
			while FileExist(n:=Format(pre,++vol))
				FileDelete(n)
		}
		if tar {
			FileDelete(tar)
			return tarItems
		}
		return numItems
	
		QueryInterface(p, riid, ppvObject) {
			; {23170F69-40C1-278A-0000-000300040000} IOutStream
			if NumGet(riid,13,"Char")=4 { 
				NumPut("Ptr",p,ppvObject)
				ref++
				return 0
			}
			return 0x80004002	; E_NOINTERFACE
		}
		
		AddRef(this) => ++ref
		Release(this) => --ref
	
		; Write(const void *data, UInt32 size, UInt32 *processedSize)
		Write(p, data, size, processed) {
			if !tmp && this.HasOwnProp("readpos") && (pos+size > this.readpos) {
			; if not using tmp & writing beyond current read then push data to write later
				DllCall("RtlMoveMemory","Ptr",b:=Buffer(size),"Ptr",data,"UInt",size)
				b.pos:=pos
				Seek(p, size, 1, 0)
				if processed
					NumPut("int",size,processed)
				pending.push(b)
				return 0
			}
			if IsSet(vol) {	; if multi-volume
				procd:=0, r:=1, done:=0
				while (size>avail) && (!avail || r:=DllCall("WriteFile","Ptr",h,"Ptr",data,"UInt",avail,"Int*",&done,"Ptr",0)) {
					DllCall("CloseHandle","Ptr",h)
					size-=done, data+=done, pos+=done, procd+=done, vol++, sizes[-1]:=pos, sizes.push(0), avail:=volsize
					f:=Format(pre,vol)
					h:=DllCall('CreateFile','ptr',strptr(f),'uint',0x40000000,'uint',7,'ptr',0,'uint',2,'uint',0,'ptr',0,'ptr') ; CREATE_ALWAYS=2
				}
				if size && r && r:=DllCall("WriteFile","Ptr",h,"Ptr",data,"UInt",size,"Int*",&done,"Ptr",0) 
					avail-=done, pos+=done, procd+=done
				if r {
					sizes[-1]:=pos
					if processed
						NumPut("int",procd,processed)
					return 0
				}
			} else if DllCall("WriteFile","Ptr",h,"Ptr",data,"UInt",size,"Ptr",processed,"Ptr",0) {
				pos+=size
				return 0
			}
			MsgBox "Write error with " fn ", size: " size " " OsError().Message
			return 0x80004005	; E_FAIL
		}
	
		; Seek(Int64 offset, UInt32 seekOrigin, UInt64 *newPosition)
		Seek(p, offset, origin, newpos) {
			if IsSet(vol) { ; multivolume seek, convert to absolute offset 
				if origin=1 	; current
					offset += pos
				else if origin=2	; end
					offset += sizes[-1]
				if offset=pos {
					if newpos 
						NumPut("Int64",pos,newpos)
					return 0
				}
				newvol := max(1,ceil(offset / volsize)) ; seek to new volume, minimum vol 1
				Loop newvol - vol { ; if seeking beyond last volume
					DllCall("SetFileInformationByHandle","Ptr",h,"UInt",6,"Int64*",&sz:=volSize,"UInt",8) 
					DllCall("CloseHandle","Ptr",h)
					sizes[-1]:=vol*volsize, sizes.push(offset)
					f:=Format(pre,++vol)
					h:=DllCall('CreateFile','ptr',strptr(f),'uint',0x40000000,'uint',7,'ptr',0,'uint',4,'uint',0,'ptr',0,'ptr')
				}
				if vol!=newvol {	; if seeking to prev volume
					DllCall("CloseHandle","Ptr",h)
					f:=Format(pre,vol:=newvol)	; set vol to newvol and get filename
					h:=DllCall('CreateFile','ptr',strptr(f),'uint',0x40000000,'uint',7,'ptr',0,'uint',4,'uint',0,'ptr',0,'ptr') ; OPEN_ALWAYS=4
				}
				r:=DllCall("SetFilePointerEx","Ptr",h,"Int64",vol=1 ? offset : offset-sizes[vol-1],"Int64*",0,"UInt",0) 
				pos:=offset
			} else r:=DllCall("SetFilePointerEx","Ptr",h,"Int64",offset,"Int64*",&pos,"UInt",origin) 
			if r {
				if newpos 
					NumPut("Int64",pos,newpos)
				return 0
			}
			o:=["FILE_BEGIN","FILE_CURRENT","FILE_END"]
			MsgBox "Save: Seek error with " fn ", offset: " offset ", origin: " o[origin+1] " " OsError().Message
			return 0x80004005	; E_FAIL
		}
	
		; SetSize(this, UInt64 newSize)
		SetSize(p, newSize) {
			if IsSet(vol) {
				Seek(p, newSize, 0, 0)
				Loop sizes.length - vol 
					FileDelete(Format(pre,vol+A_Index))
				sizes.length := vol
				sizes[-1]:=newSize
				if !DllCall("SetEndOfFile","Ptr",h) 
					return 0
			} else if !DllCall("SetFileInformationByHandle","Ptr",h,"UInt",6,"Int64*",&sz:=newSize,"UInt",8) 
				return 0
			MsgBox "SetSize error with " fn " failed " OsError().Message
			return 0x80004005	; E_FAIL
		}
	}

	; ISetProperties {23170F69-40C1-278A-0000-000600030000}
	SetProperties(arg*) {
		static ISetProperties:=ComObjQuery(this.writer,"{23170F69-40C1-278A-0000-000600030000}")
	; e.g. SetProperties("x",9,"m","PPMd") means -mx9 -mm=PPMd
	;	Numput("Int64", 0x278A40C123170F69, "Int64", 0x30006000000, riid:=buffer(16))	
	;	ComCall(0,arc,"Ptr",riid,"Ptr*",&ISetProperties:=0)	
	;  x(SetProperties(const wchar_t * const * names, const PROPVARIANT *values, UInt32 numProps))
	;  PROPVARIANT values[i].vt:
	;	 VT_EMPTY
	;	 VT_BOOL
	;	 VT_UI4   - if 32-bit number 0x13
	;	 VT_UI8   - if 64-bit number 0x15
	;	 VT_BSTR
	; This method takes three arguments: a pointer to the array containing string identifiers of
	; properties, a pointer to the array of their values (one value is one PropVariant object) and a
	; uint number of properties e.g.
	;	names[0] = "x"
	;	values[0] = 9
	;	numProperties = 1;
	; String array is an array of string pointers
		n:=arg.length//2, sz := (A_PtrSize*3+8)*n 
		Loop n	; calculate length of strings
			sz += strlen(arg[A_Index*2-1])*2 + 2

		values:=Buffer(sz), pv:=values.ptr
		pn:=names:=(A_PtrSize*2+8)*n+pv	; to store name pointers
		ps:=pn+A_PtrSize*n	; to store name strings

		for v in arg {
			if A_Index & 1
				pn:=NumPut('ptr',ps,pn), ps+=StrPut(v, ps, "UTF-16")
			else if v is Integer	; need fixing, some options need VT_BOOL rather than VT_UI4
				pv:=NumPut("Int64",19,"Ptr",v,"Ptr",0,pv)
			else if v is String
				pv:=NumPut("Int64",8,"Ptr",DllCall('oleaut32\SysAllocString','Ptr',strptr(v),'Ptr'),"Ptr",0,pv)
			else MsgBox "Unknown:" v	
		}
		ComCall(3,ISetProperties,"Ptr",names,"Ptr",values,"UInt",n)
		DllCall("ole32\FreePropVariantArray","UInt",n,"Ptr",values)
	}

	; Basic support for **\ which match 0 or any directory
	; ? Alternative for full RegEx: Find all folders and apply RegExMatch 
	; breadth-first approach is used
	; HANDLE FindFirstFileExW(lpFileName, fInfoLevelId, lpFindFileData, fSearchOp, lpSearchFilter, dwAdditionalFlags)
	; FindExInfoBasic=1
	;	FindFirstFileEx does not query the short file name, improving overall enumeration speed.
	;	Data is returned in a WIN32_FIND_DATA structure, and cAlternateFileName is always NULL.
	; WIN32_FIND_DATA ; 320 if Ansi, 592 if unicode
	; 0 	DWORD	 dwFileAttributes;
	; 4 	FILETIME ftCreationTime;
	; 12	FILETIME ftLastAccessTime;
	; 20	FILETIME ftLastWriteTime;
	; 28	DWORD	 nFileSizeHigh, nFileSizeLow;
	;		DWORD	 dwReserved0, dwReserved1;
	; 44	CHAR	 cFileName[MAX_PATH];	// 260 * 2 if unicode
	;		CHAR	 cAlternateFileName[14];
	;		DWORD	 dwFileType; // Obsolete. Do not use.
	;		DWORD	 dwCreatorType; // Obsolete. Do not use
	;		WORD	 wFinderFlags; // Obsolete. Do not use
	; enum _FINDEX_SEARCH_OPS 
	;	FindExSearchNameMatch,
	;	FindExSearchLimitToDirectories=1 (advisory flag, may not be supported),
	;	FindExSearchLimitToDevices,
	;	FindExSearchMaxSearchOp
	; dwAdditionalFlags
	;	FIND_FIRST_EX_CASE_SENSITIVE 1	Searches are case-sensitive.
	;	FIND_FIRST_EX_LARGE_FETCH 2	Uses larger buffer, which can increase performance
	;	FIND_FIRST_EX_ON_DISK_ENTRIES_ONLY 4 Limits results to files that are physically on disk.
	;	Only relevant when a file virtualization filter is present.
	; BOOL FindNextFileW(HANDLE hFindFile, LPWIN32_FIND_DATAW lpFindFileData)
	Glob(old?,items?,spec*) { 
		static fd:=Buffer(592,0)
		dirs:=[]
		if !spec.length
			spec:=["*.*"]
		for s in spec {
			; divide s into segments of wildcard directories
			pos:=1, q:=[""]
			if s="**"
				s:="**\*.*"
			while RegExMatch(s,"[^*?]*[*?]+[^\\]*\\",&w,pos) {
				pos:=w.pos+w.len, seg:=SubStr(w[],1,w.len-1) ; excl terminating \
				if seg="**" { ; globstar
					for d in q {	; Add subdirs to queue (breadth-first search)
						globstar .= d "`n" ; save folders for filtering later
						if h:=DllCall("FindFirstFileExW","Ptr",strptr(d "*"),"Int",1,"Ptr",fd,"Int",1,"Ptr",0,"Int",2,"Ptr")
							Loop {
								if NumGet(fd,"UInt")&0x10 { ; FILE_ATTRIBUTE_DIRECTORY 0x10
									n := StrGet(fd.ptr+44)	; Filename
									if n!="." && n!=".."
										q.push(d n "\") ; add new item subdir
								} 
							} until !DllCall("FindNextFileW","Ptr",h,"Ptr",fd,"Ptr")
						DllCall("FindClose","Ptr",h)
					}
					if RegExMatch(s,".+\\",&w,pos) {	; directories after ** are filters
						pos:=w.pos+w.len	; update pos for tail later
						filter:=StrReplace("\Q" w[] "\E","*","\E[^\\]*\Q")	; convert * to .* excl dir
						filter:=StrReplace(filter,"[^\\]*\Q\E[^\\]*",".*")	; convert ** to .* (incl dir)
						filter:=StrReplace(filter,"?","\E[^\\]\Q")	; convert ? to single char excl dir
						globstar := RegExReplace(globstar,"im).*" filter "$",">$0") ; mark matching lines 
						globstar := RegExReplace(globstar,"m)^[^>].+\R|^>") ; remove lines without mark and remove marker
						q := StrSplit(SubStr(globstar,1,-1),"`n")	; save results, excl terminating `n
					}
					break	
				} else {
					new := []
					for d in q {	; Replace queue with subdirs
						if h:=DllCall("FindFirstFileExW","Ptr",strptr(d seg),"Int",1,"Ptr",fd,"Int",1,"Ptr",0,"Int",2,"Ptr")
							Loop {
								if NumGet(fd,"UInt")&0x10 { ; FILE_ATTRIBUTE_DIRECTORY 0x10
									n := StrGet(fd.ptr+44)	; Filename
									if n!="." && n!=".."
										new.push(d n "\") ; add new item subdir
								} 
							} until !DllCall("FindNextFileW","Ptr",h,"Ptr",fd,"Ptr")
						DllCall("FindClose","Ptr",h)
					}
					q:=new
				}
			}
			tail := SubStr(s,pos)
			for p in q
				dirs.push(p tail)
		}
		src:=[], got:=map(), got.CaseSense:=0
		for f in dirs {	; actual file search
			pre := RegExReplace(f,"[^\\]+$") 
			if h:=DllCall("FindFirstFileExW","Ptr",strptr(f),"Int",1,"Ptr",fd,"Int",0,"Ptr",0,"Int",2,"Ptr")
				Loop {
					if !(NumGet(fd,"UInt")&0x10) {	; FILE_ATTRIBUTE_DIRECTORY 0x10
						n := pre StrGet(fd.ptr+44)
						if (n!=this.fn) && (substr(n,-1)!="\") && !got.has(n) {
							if isSet(old) && old.Has(n) {	; compare last modified filetime
								if NumGet(fd,20,"Int64") <= items[old[n]]
									continue
								items[old[n]]:=-1	; mark item for deletion
								old.delete(n)
							}
							got[n]:=1	; add file to map
							sz:=strlen(n)*2
							p := NumPut("UInt",NumGet(fd,32,"UInt"),"UInt",NumGet(fd,28,"UInt")
								,"UInt",NumGet(fd,4,"UInt"),"Int64",NumGet(fd,8,"Int64"),"Int64",NumGet(fd,16,"Int64")
								,"UInt",NumGet(fd,24,"UInt"),"UInt",NumGet(fd,"UInt"),"UInt",sz,b:=Buffer(40+sz+2))
							StrPut(n,p)
							src.push(b)	; save filesize, cTime, aTime, mTime, attrib, and string
						}
					}
				} until !DllCall("FindNextFileW","Ptr",h,"Ptr",fd,"Ptr")
			DllCall("FindClose","Ptr",h)
		}
		return src
	}
	
	Add(spec*) {
		if !this.writer
			throw "Archive creation for " this.fn " not supported"
		src:=this.Glob(,,spec*)
  		if src.length {
			this.src:=src
			if reader:=this.open() 
				ComCall(5,reader,"Int*",&keep:=0) ; GetNumberOfItems to keep
			else keep:=0
			this.keep:=keep
			this.Save(keep+src.length)
  		}
		return src.length
	}

	Update(spec*) {
		static pv:=Buffer(A_PtrSize*2+8,0), val:=pv.ptr+8
		if !FileExist(this.fn) 
			return this.Add(spec*)
		reader := this.open()
		ComCall(5,reader,"Int*",&numitems:=0) ; GetNumberOfItems 
		if !numitems
			return this.Add(spec*)
		old:=map(), old.CaseSense:=0, items:=[]
		Loop numitems {	; prepare a map of items in archive, and an array of archive items to keep
			index := A_Index-1
			ComCall(6,this.reader,"Int",index,"Int",3,"Ptr",pv) ; get file path from archive handler
			path := StrGet(NumGet(pv,8,"Ptr"))
			DllCall("ole32\PropVariantClear", "ptr", pv)
			ComCall(6,this.reader,"Int",index,"Int",12,"Ptr",pv) ; get modified filetime
			old[path]:=A_Index	; add path to map
			items.push(NumGet(pv,8,"Int64"))	; save modified filetime for comparison later
			DllCall("ole32\PropVariantClear", "ptr", pv)
		}
		src:=this.Glob(old,items,spec*)
		if src.length {	; if have items to update
			this.src:=src
			keep:=[]
			for i in items	; prepare array of items to keep, skipping deleted items 
				if i>=0
					keep.push(A_Index-1)
			this.keep:=keep
			this.Save(keep.length+src.length)
		}
		return src.length
	}
	
	Delete(spec*) {
		if !reader:=this.Open()
			return
		ComCall(5,reader,"Int*",&items:=0) ; GetNumberOfItems
		pv := Buffer(A_PtrSize*2+8,0), keep:=[]	; prepare array of which files to keep
		Loop items {
			index := A_Index-1
			ComCall(6,this.reader,"Int",index,"Int",3,"Ptr",pv) ; get file path from archive handler
			path := NumGet(pv,8,"Ptr")
			for s in spec {
				if DllCall("shlwapi\PathMatchSpec","Ptr",path,"Ptr",strptr(s)) {
					DllCall("ole32\PropVariantClear", "ptr", pv)
					continue 2
				}
			}
			DllCall("ole32\PropVariantClear", "ptr", pv)
			keep.push(index)		
		}
		this.keep := keep
		return this.Save(keep.length)	; ? delete archive if no files remain
	}
	
	List(spec:="",attr*) {
		static pv:=Buffer(A_PtrSize*2+8,0), val:=pv.ptr+8
		static id:=map("path",3,"name",4,"ext",5,"isdir",6,"size",7,"packsize",8,"attrib",9,"ctime",10,"atime",11,"mtime",12,"solid",13,"commented",14,"encrypted",15,"crc",19,"method",22,"comment",28)
		if !reader := this.Open()
			return
		if this.tar {
			lst:=archive(this.Read(0),,,"tar").list(spec,attr*)
			ComCall(4,reader)	; close
			return lst
		}
		ComCall(5,reader,"Int*",&items:=0) ; GetNumberOfItems
		if !attr.length
			attr:=[3,22,12,7]
		else Loop attr.length {
			k := attr[A_Index]
			if k is string
				attr[A_Index] := id[strlower(k)]
		}
		s:=StrPtr(spec), lst:=""
		Loop items {	; GetProperty	; see PropID.h
		; BOOL PathMatchSpecW(LPCWSTR pszFile, LPCWSTR pszSpec);
			index := A_Index-1	; save index to use in For Loop later
			if spec {
				ComCall(6,reader,"Int",index,"Int",3,"Ptr",pv) 
				match:=DllCall("shlwapi\PathMatchSpec","Ptr",NumGet(val,"Ptr"),"Ptr",s) 
				DllCall("ole32\PropVariantClear", "ptr", pv)
				if !match
					continue
			} 
			; lst .= A_Index ":" 
			for k in attr {
				ComCall(6,reader,"Int",index,"Int",k,"Ptr",pv)
				t := NumGet(pv,"Short"), v := NumGet(val,"Int64")
				if k=22	&& !v	; method
					lst .= "None" ; e.g. 0 byte file
				else if t=8 		; VT_BSTR
					lst .= StrGet(v)
				else if t=64	; FILETIME
					lst .= FormatTime(DateAdd(1601,v//10000000,"s"),this.timeformat)
				else if k=7	; filesize
					lst .= v " bytes"
				else lst .= v  
				if A_Index < attr.length
					lst .= "`t"
				DllCall("ole32\PropVariantClear", "ptr", pv)
			}
			lst .= "`n"
		}
		ComCall(4,reader)	; close
		return lst
	}

	; IArchiveExtractCallback {23170F69-40C1-278A-0000-000600200000}
	Extract(dest:=".",spec*) {	; to test use dest=""
		if reader := this.Open() {
			if this.tar {
				r:=archive(this.Read(0),,,"tar").extract(dest,spec*)
				ComCall(4,reader)	; close
				return r
			}
			this.dest := dest
			ComCall(5,reader,"Int*",&items:=0) ; GetNumberOfItems
			pv:=Buffer(A_PtrSize*2+8,0), val:=pv.ptr+8
			if spec.length {
				idx:=Buffer(items*4), i:=idx.ptr
				Loop items {
					index := A_Index-1	; save index to use in For Loop later
					ComCall(6,reader,"Int",index,"Int",3,"Ptr",pv) 
					pstr := NumGet(val,"Ptr")
					; BOOL PathMatchSpecW(LPCWSTR pszFile, LPCWSTR pszSpec);
					for s in spec
						if match:=DllCall("shlwapi\PathMatchSpec","Ptr",pstr,"Ptr",StrPtr(s)) {
							i:=NumPut("Int",index,i)
							break
						}
					DllCall("ole32\PropVariantClear", "ptr", pv)
				}
				r:=ComCall(7,Reader,"Ptr",idx,"Int",(i-idx.ptr)//4,"Int",!dest,"Ptr",this.IArchiveExtractCallback)
			} else r:=ComCall(7,reader,"Ptr",0,"Int",-1,"Int",!dest,"Ptr",this.IArchiveExtractCallback)	; extract all
			; Extract(const UInt32 *indices, UInt32 numItems, Int32 testMode, IArchiveExtractCallback *extractCallback)
			ComCall(4,reader)	; close reader
			return r
		}
	}

	Test(spec*) => this.Extract("",spec*)	; 0 = test ok, 1 = err

	Read(f:=0) {	; returns one specified file or index from archive into memory buffer 
		if reader:=this.Open() {
			pv:=Buffer(A_PtrSize*2+8,0), this.dest:=""
			if f is String {
				ComCall(5,reader,"Int*",&items:=0) ; GetNumberOfItems
				Loop items {	; GetProperty	; see PropID.h
					index := A_Index-1
					ComCall(6,reader,"Int",index,"Int",3,"Ptr",pv) ; get file path from archive handler
					path := StrGet(NumGet(pv,8,"Ptr"))
					DllCall("ole32\PropVariantClear", "ptr", pv)
					if path=f 
						break
					else if A_Index=index {		; not found
						ComCall(4,reader)	; close
						return
					}
				}	
			} else if f is Integer 
				index:=f
			else throw "Cannot read " type(f) 	
			ComCall(6,Reader,"Int",index,"Int",7,"Ptr",pv) ; get file size from archive handler
			this.dest := Buffer(NumGet(pv,8,"Int64"))	; Use Buffer for IOutStream
			NumPut("Int",index,idx:=Buffer(4))	; prepare array of indices to extract (only 1)
			ComCall(7,Reader,"Ptr",idx,"Int",1,"Int",0,"Ptr",this.IArchiveExtractCallback)
			ComCall(4,reader)	; close
			return this.dest
		}
	}

	; write buffer to archive specifying destination path and filetime
	Write(buf,path,ftime:=A_Now, attr:=0x2020) {	
		if !this.writer
			throw "Archive creation for " this.fn " not supported"
		this.src:=buf, this.attr:=attr, this.path:=path, this.ftime:=ftime
		if reader := this.Open() 
			ComCall(5,reader,"Int*",&keep:=0) ; GetNumberOfItems to keep
		else keep:=0
		this.keep:=keep
		this.Save(keep+1)
	}
}

; Helper function to create COM interface and virtual table
vt(methods*) {
	static interfaces:=[].DefineProp('__Delete', { call: __Delete })
	t:=Buffer(A_PtrSize*(methods.length+1))
	p:=NumPut("Ptr",t.ptr+A_PtrSize,t)
	for m in methods
		p:=NumPut("Ptr",CallbackCreate(m),p)
	interfaces.push(t)
	return t

	__Delete(i) {
		for k in i
			Loop (k.size // A_PtrSize)-1
				CallBackFree(NumGet(k,A_Index*A_PtrSize,"Ptr"))
	}
}

; IInStream {23170F69-40C1-278A-0000-000300030000}
; For reading from memory instead of file
IInBuf(buf) {
	pos:=0, ref:=1
	return vt(QueryInterface,AddRef,Release,Read,Seek)
	
	QueryInterface(p, riid, ppvObject) {
	; {23170F69-40C1-278A-0000-000300030000}	IInStream 
		if NumGet(riid,13,"Char")=3 { 
			NumPut("Ptr",p,ppvObject)
			ref++
			return 0
		}
		return 0x80004002	; E_NOINTERFACE
	}
	
	AddRef(this) => ++ref
	
	Release(this) {
		ref--
		; if !ref 
		;	buf:=unset
		return ref
	}

	; Read(void *data, UInt32 size, UInt32 *processedSize))
	Read(p, data, size, processed) {
		if avail := min(size,max(0,buf.size-pos)) {
			DllCall("RtlMoveMemory","Ptr",data,"Ptr",buf.ptr+pos,"UInt",avail)
			pos+=avail 
		}
		if processed
			NumPut("Ptr",avail,processed)
		return 0
	}
	
	; Seek(Int64 offset, UInt32 seekOrigin, UInt64 *newPosition)
	Seek(p, offset, origin, newpos) {
		if origin=0 ; FILE_BEGIN
			pos:=min(buf.size,offset)
		else if origin=1	; FILE_CURRENT
			pos:=min(buf.size,pos+offset)
		else pos:=min(buf.size,buf.size+offset)	; FILE_END
		if newpos
			NumPut("UPtr",pos,newpos)
		return 0
	}
}


; {23170F69-40C1-278A-0000-000300040000} IOutStream
; For writing to memory
IOutBuf(buf) {
	pos:=0, ref:=1
	return vt(QueryInterface,AddRef,Release,Write,SetSize)

	QueryInterface(p, riid, ppvObject) {
		if NumGet(riid,13,"Char")=4 { 
			NumPut("Ptr",p,ppvObject)
			ref++
			return 0
		}
		return 0x80004002	; E_NOINTERFACE
	}
	
	AddRef(this) => ++ref
	
	Release(this) => --ref
	
	; Write(const void *data, UInt32 size, UInt32 *processedSize)
	Write(p, data, size, processed) {
		if size > buf.size - pos 	; if size to write > remaining buffer 
			buf.size := size + pos	; expand buffer
		DllCall("RtlMoveMemory","Ptr",buf.ptr+pos,"Ptr",data,"UInt",size)
		pos += size
		if processed
			NumPut("Ptr",size,processed)
		return 0
	}
	; Seek(Int64 offset, UInt32 seekOrigin, UInt64 *newPosition)
	Seek(p, offset, origin, newpos) {
		if origin=0 ; FILE_BEGIN
			pos:=offset
		else if origin=1	; FILE_CURRENT
			pos+=offset
		else pos:=buf.size+offset ; FILE_END
		if pos > buf.size
			buf.size := pos
		if newpos
			NumPut("UPtr",pos,newpos)
		return 0
	}
	SetSize(p, newSize) {
		buf.size := newSize
		return 0
	}
}
; IInStream {23170F69-40C1-278A-0000-000300030000}
; For multithreaded read
; h:=DllCall('CreateFile', 'ptr', strptr(fn), 'uint', 0x80000000, 'uint', 7, 'ptr', 0, 'uint', 3, 'uint', 0, 'ptr', 0, 'ptr')
; dwDesiredAccess: GENERIC_WRITE 0x40000000, GENERIC_READ 0x80000000
; dwShareMode: FILE_SHARE_DELETE=4, FILE_SHARE_READ=1, FILE_SHARE_WRITE=7
; CREATE_NEW=1, CREATE_ALWAYS=2, OPEN_EXISTING=3, OPEN_ALWAYS=4, TRUNCATE_EXISTING=5
IInStream(fn) {
	static vtIStream:=Buffer(A_PtrSize*5), streams:=(Init(),[])
	h:=DllCall('CreateFile', 'ptr', strptr(fn), 'uint', 0x80000000, 'uint', 7, 'ptr', 0, 'uint', 3, 'uint', 0, 'ptr', 0, 'ptr')
	streams.push(IStream:=Buffer(A_PtrSize*7))
	; Create IInStream interface, including object reference count and file handle
	NumPut("Ptr",vtIStream.ptr,"Ptr",1,"Ptr",h,IStream)
	return IStream

	Init() {
		static mcode:=Buffer(32+16+48+64+64)
		DllCall('VirtualProtect', 'ptr', mcode, 'uint', mcode.size, 'uint', 0x40, 'uint*', 0)

		QueryInterface:=mcode.ptr	; ? functions should be 16 byte aligned
		AddRef:=QueryInterface+32
		Release:=AddRef+16
		Read:=Release+48
		Seek:=Read+64

		NumPut("Ptr",QueryInterface,"Ptr",AddRef,"Ptr",Release,"Ptr",Read,"Ptr",Seek,vtIStream)
		Kernel32:=DllCall('GetModuleHandle','str','Kernel32.dll','ptr')
		GetLastError:=DllCall('GetProcAddress','ptr',Kernel32,'astr','GetLastError','ptr')

		if A_PtrSize=8 {
			; QueryInterface(this,riid,ppvObj)
			NumPut( "Ptr",0x067403fa800d528a,"Ptr",0x8949c380004002b8,
					"Int",0x0841ff08,"Short",0xc031,"Char",0xc3, QueryInterface) ; 23 bytes
			;	mov dl,[rdx+13]
			;	cmp dl,3
			;	je p
			;	mov eax, 0x80004002
			;	ret
			;p: mov [r8], rcx
			;	inc dword [rcx+8]
			;	xor eax,eax
			;	ret
	
			NumPut("Ptr",0xc308418b0841ff,AddRef)	; 7 bytes
			; inc dword [rcx+8] 	; increment object count
			; mov eax,[rcx+8]
			; ret
	
			NumPut("Ptr",0x8418b04740849ff,
				  "Ptr",0x10498b28ec8348c3,
				  "Short",0xb848,
				  "Ptr",DllCall('GetProcAddress','ptr',Kernel32,'astr','CloseHandle','ptr'),
				  "Ptr",0xc03128c48348d0ff,
				  "Char",0xc3, Release) ; 35 bytes
			;	dec dword [rcx+8]	; decrement object count
			;	jz .z
			;	mov eax,[rcx+8] ; return object count
			;	ret
			;.z: sub rsp,40
			;	mov ecx,[rcx+16]	; retrieve file handle
			;	mov rax,CloseHandle
			;	call rax
			;	add rsp,40
			;	xor eax,eax 	; object count
			;	ret
	
			; Read(this, void *data, UInt32 size, UInt32 *processedSize))
			; DllCall("ReadFile","Ptr",h,"Ptr",data,"UInt",size,"Ptr",processed,"Ptr",0)
			NumPut("Ptr" , 0xb84820ec8348006a,
				"Ptr" , DllCall('GetProcAddress','ptr',Kernel32,'astr','ReadFile','ptr'),
				"Ptr" , 0x74c085d0ff10498b,
				"Ptr" , 0xc3c03128c4834807,
				"Short",0xb848,
				"Ptr" , GetLastError,
				"Ptr" , 0x480000ffff25d0ff,
				"Ptr" , 0x800700000d28c483,
				"Char", 0xc3, Read) ; 59 bytes
			;	push 0
			;	sub rsp,32
			;	mov rax,ReadFile
			;	mov ecx,[rcx+16]
			;	call rax
			;	test eax,eax
			;	jz .e
			;	add rsp,40
			;	xor eax,eax
			;	ret
			;	; HRESULT structure: 0x80000000 (severity bit) | FACILITY_WIN32 (0x00070000) | error code (low 16 bits)
			;.e: mov rax,GetLastError
			;	call rax
			;	and eax,0xFFFF
			;	add rsp,40
			;	or eax,0x80070000
			;	ret
	
			; Seek(this, Int64 offset, UInt32 seekOrigin, UInt64 *newPosition))
			; DllCall("SetFilePointerEx","Ptr",h,"Int64",offset,"Ptr",newpos,"UInt",origin)
			NumPut("Ptr" , 0xb84810498bc1874d,
				"Ptr" , DllCall('GetProcAddress','ptr',Kernel32,'astr','SetFilePointerEx','ptr'),
				"Ptr" , 0xc085d0ff28ec8348,
				"Ptr" , 0xc03128c483480774,
				"Short",0x48c3,
				"Char", 0xb8,
				"Ptr" , GetLastError,
				"Ptr" , 0x480000ffff25d0ff,
				"Ptr" , 0x800700000d28c483,
				"Char" , 0xc3, Seek) ; 60 bytes
			;	xchg r8,r9
			;	mov ecx,[rcx+16]
			;	mov rax,SetFilePointerEx
			;	sub rsp,40
			;	call rax
			;	test eax,eax
			;	jz .e
			;	add rsp,40
			;	xor eax,eax
			;	ret
			;.e: mov rax,GetLastError
			;	call rax
			;	and eax,0xFFFF
			;	add rsp,40
			;	or eax,0x80070000
			;	ret
		} else {
			; QueryInterface(this,riid,ppvObj)
			NumPut("Int64",0x030d7a800824548b,"Int64",0x8b0f7580004002b8,
				"Int64",0x890c24548b04244c,	"Int64" , 0xc3c0310441ff0a,	QueryInterface) ; 31 bytes
			;	mov edx, [esp+8]	; riid
			;	cmp byte [edx+13],3
			;	mov eax, 0x80004002
			;	jne .n
			;	mov ecx, [esp+4]	; this
			;	mov edx, [esp+12]	; ppvObj
			;	mov [edx], ecx
			;	inc dword [ecx+4]
			;	xor eax,eax
			;.n:	ret

			NumPut("Int64",0x8b0441ff04244c8b,"Int",0xc30441,AddRef)	; 11 bytes
			;	mov ecx, [esp+4]	; get this
			;	inc dword [ecx+4]	; increment [this+A_PtrSize]
			;	mov eax, [ecx+4]
			;	ret
			
			NumPut("Int64",0x740449ff04244c8b,"Int64",0x0871ffc304418b04,
				"Char", 0xb8,
				"Ptr",DllCall('GetProcAddress','ptr',Kernel32,'astr','CloseHandle','ptr'),
				"Int64",0xc3c031d0ff,Release) ; 26 bytes
			;	mov ecx,[esp+4]
			;	dec dword [ecx+4]
			;	jz .z
			;	mov eax,[ecx+4]
			;	ret
			;.z:
			;	push dword [ecx+8]
			;	mov eax,CloseHandle
			;	call eax
			;	xor eax,eax
			;	ret
				
			; Read(this, void *data, UInt32 size, UInt32 *processedSize))
			; DllCall("ReadFile","Ptr",h,"Ptr",data,"UInt",size,"Ptr",processed,"Ptr",0)
			NumPut("Int64",0x0c244c8b0824448b,
				"Int64",0x5152006a1024548b,
				"Int64",0x0871ff14244c8b50,
				"Char", 0xb8,
				"Ptr" , DllCall('GetProcAddress','ptr',Kernel32,'astr','ReadFile','ptr'),
				"Int64",0xc0310374c085d0ff,
				"Short",0xb8c3,
				"Ptr" , GetLastError,
				"Int64",0x0d0000ffff25d0ff,
				"Int64",0xc380070000,Read) ; 56 bytes
			;	mov eax,[esp+8] ; data
			;	mov ecx,[esp+12]	; size
			;	mov edx,[esp+16]	; processedSize
			;	push 0
			;	push edx
			;	push ecx
			;	push eax
			;	mov ecx,[esp+4+16]	; get this
			;	push dword [ecx+8]	; handle
			;	mov eax,ReadFile
			;	call eax		; win32 uses stdcall
			;	test eax,eax
			;	jz .e
			;	xor eax,eax
			;	ret 		; 7z is cdecl
			;.e: mov eax,GetLastError
			;	call eax
			;	and eax,0xFFFF
			;	or eax,0x80070000
			;	ret

			
			; Seek(this, Int64 offset, UInt32 seekOrigin, UInt64 *newPosition))
			; DllCall("SetFilePointerEx","Ptr",h,"Int64",offset,"Ptr",newpos,"UInt",origin)
			NumPut("Int64",0x14244c8b1024548b,
				"Int64",0x448b1424548b5152,
				"Int64",0x0c244c8b50521024,
				"Int"  ,0xb80871ff,
				"Ptr" , DllCall('GetProcAddress','ptr',Kernel32,'astr','SetFilePointerEx','ptr'),
				"Int64",0xc0310374c085d0ff,
				"Short",0xb8c3,
				"Ptr" , GetLastError,
				"Int64",0x0d0000ffff25d0ff,
				"Int64",0xc380070000,Seek) ; 59 bytes
			;	mov edx,[esp+16]	; origin
			;	mov ecx,[esp+20]	; newpos
			;	push edx		; push origin
			;	push ecx		; push new pos
			;	mov edx,[esp+12+8]	; offset high
			;	mov eax,[esp+8+8]	; offset low
			;	push edx		; push offset hi
			;	push eax		; push offset lo
			;	mov ecx,[esp+4+8]	; get this
			;	push dword [ecx+8]	; get handle
			;	mov eax,SetFilePointerEx
			;	call eax		; win32 uses stdcall
			;	test eax,eax
			;	jz .e
			;	xor eax,eax
			;	ret 		; 7z is cdecl
			;
			;.e: mov eax,GetLastError
			;	call eax
			;	and eax,0xFFFF
			;	or eax,0x80070000
			;	ret
		}
	}
}

; {23170F69-40C1-278A-0000-000300040000} IOutStream
; For multithreaded write
; dwDesiredAccess: GENERIC_WRITE 0x40000000, GENERIC_READ 0x80000000
; dwShareMode: FILE_SHARE_DELETE=4, FILE_SHARE_READ=1, FILE_SHARE_WRITE=7
; CREATE_NEW=1, CREATE_ALWAYS=2, OPEN_EXISTING=3, OPEN_ALWAYS=4, TRUNCATE_EXISTING=5
IOutStream(fn,creation:=2) {
	static vtout := Buffer(A_PtrSize*6), streams:=(Init(),[])
	streams.push(outstream:=Buffer(3*A_PtrSize))
	h:=DllCall('CreateFile','ptr',strptr(fn),'uint',0x40000000,'uint',7,'ptr',0,'uint',creation,'uint',0,'ptr',0,'ptr')
	NumPut("Ptr",vtout.ptr,"Ptr",1,"Ptr",h,outstream)
	return outstream

	Init() {
		static mcode:=Buffer(32+16+48+64+64+80)
		DllCall('VirtualProtect', 'ptr', mcode, 'uint', mcode.size, 'uint', 0x40, 'uint*', 0)
		
		QueryInterface:=mcode.ptr	; ? functions should be 16 byte aligned
		AddRef:=QueryInterface+32
		Release:=AddRef+16
		Write:=Release+48
		Seek:=Write+64
		SetSize:=Seek+64
		
		NumPut("Ptr",QueryInterface,"Ptr",AddRef,"Ptr",Release,"Ptr",Write,"Ptr",Seek,"Ptr",SetSize,vtout)
		Kernel32:=DllCall('GetModuleHandle','str','Kernel32.dll','ptr')
		GetLastError:=DllCall('GetProcAddress','ptr',Kernel32,'astr','GetLastError','ptr')
		SetFilePointerEx := DllCall('GetProcAddress','ptr',Kernel32,'astr','SetFilePointerEx','ptr')

		if A_PtrSize=8 {
			; HRESULT QueryInterface(this, REFIID riid, LPVOID* ppvObj);
			; {23170F69-40C1-278A-0000-000300040000} IOutStream
			NumPut("Ptr",0x004002b8040d7a80, "Ptr",0x41ff088949087580, "Int",0xc3c03108, QueryInterface) ; 20 bytes
			;	cmp byte [rdx+13],4
			;	mov eax, 0x80004002
			;	jne .n
			;	mov [r8], rcx
			;	inc dword [rcx+8]
			;	xor eax,eax
			;.n: ret

			NumPut("Ptr",0xc308418b0841ff,AddRef)	; 7 bytes
			; inc dword [rcx+8] 	; increment object count
			; mov eax,[rcx+8]
			; ret
				
			NumPut("Ptr",0x8418b04740849ff,
				  "Ptr",0x10498b28ec8348c3,
				  "Short",0xb848,
				  "Ptr",DllCall('GetProcAddress','ptr',Kernel32,'astr','CloseHandle','ptr'),
				  "Ptr",0xc03128c48348d0ff,
				  "Char",0xc3, Release) ; 35 bytes
			;	dec dword [rcx+8]	; decrement object count
			;	jz .z
			;	mov eax,[rcx+8] ; return object count
			;	ret
			;.z:	sub rsp,40
			;	mov ecx,[rcx+16]	; retrieve file handle
			;	mov rax,CloseHandle
			;	call rax
			;	add rsp,40
			;	xor eax,eax 	; object count
			;	ret
			
			; Write(const void *data, UInt32 size, UInt32 *processedSize)
			; DllCall("WriteFile","Ptr",h,"Ptr",data,"UInt",size,"Ptr",processed,"Ptr",0)
			NumPut("Ptr" , 0xb84820ec8348006a,
				"Ptr" , DllCall('GetProcAddress','ptr',Kernel32,'astr','WriteFile','ptr'),
				"Ptr" , 0x74c085d0ff10498b,
				"Ptr" , 0xc3c03128c4834807,
				"Short",0xb848,
				"Ptr" , GetLastError,
				"Ptr" , 0x480000ffff25d0ff,
				"Ptr" , 0x800700000d28c483,
				"Char", 0xc3, Write) ; 59 bytes
			;	push 0
			;	sub rsp,32
			;	mov rax,ReadFile
			;	mov ecx,[rcx+16]
			;	call rax
			;	test eax,eax
			;	jz .e
			;	add rsp,40
			;	xor eax,eax
			;	ret
			;; HRESULT structure: 0x80000000 (severity bit) | FACILITY_WIN32 (0x00070000) | error code (low 16 bits)
			;.e: mov rax,GetLastError
			;	call rax
			;	and eax,0xFFFF
			;	add rsp,40
			;	or eax,0x80070000
			;	ret

			; Seek(this, Int64 offset, UInt32 seekOrigin, UInt64 *newPosition))
			; DllCall("SetFilePointerEx","Ptr",h,"Int64",offset,"Ptr",newpos,"UInt",origin)
			NumPut("Ptr" , 0xb84810498bc1874d,
				"Ptr" , SetFilePointerEx,
				"Ptr" , 0xc085d0ff28ec8348,
				"Ptr" , 0xc03128c483480774,
				"Short",0x48c3,
				"Char", 0xb8,
				"Ptr" , GetLastError,
				"Ptr" , 0x480000ffff25d0ff,
				"Ptr" , 0x800700000d28c483,
				"Char" , 0xc3, Seek) ; 60 bytes
			;	xchg r8,r9
			;	mov ecx,[rcx+16]
			;	mov rax,SetFilePointerEx
			;	sub rsp,40
			;	call rax
			;	test eax,eax
			;	jz .e
			;	add rsp,40
			;	xor eax,eax
			;	ret
			;.e: mov rax,GetLastError
			;	call rax
			;	and eax,0xFFFF
			;	add rsp,40
			;	or eax,0x80070000
			;	ret

			; SetSize(this, UInt64 newSize)
			NumPut("Ptr" , 0x0008b941e0894952,
				"Ptr" , 0xb84820ec83480000,
				"Ptr" , DllCall('GetProcAddress','ptr',Kernel32,'astr','SetFileInformationByHandle','ptr'),
				"Ptr" , 0x10498b00000006ba,
				"Ptr" , 0x83480774c085d0ff,
				"Int" , 0xc03128c4,
				"Char", 0x48c3,
				"Short",0xb848,
				"Ptr" , GetLastError,
				"Ptr" , 0x480000ffff25d0ff,
				"Ptr" , 0x800700000d28c483,
				"Char", 0xc3, SetSize) ; 72 bytes
			; DllCall("SetFileInformationByHandle","Ptr",h,"UInt",6,"Int64*",&size,"UInt",8)
			;	push rdx	
			;	mov r8,rsp	
			;	mov r9d,8	
			;	sub rsp,32	
			;	mov rax,SetFileInformationByHandle
			;	mov edx,6	
			;	mov ecx,[rcx+16]	; handle
			;	call rax
			;	test eax,eax
			;	jz .e
			;	add rsp,40
			;	xor eax,eax
			;	ret
			;.e: mov rax,GetLastError
			;	call rax
			;	and eax,0xFFFF
			;	add rsp,40
			;	or eax,0x80070000
			;	ret
		} else {
			; QueryInterface(this,riid,ppvObj)
			NumPut("Int64",0x040d7a800824548b,"Int64",0x8b0f7580004002b8,
				"Int64",0x890c24548b04244c, "Int64" , 0xc3c0310441ff0a, QueryInterface) ; 31 bytes
			;	mov edx, [esp+8]	; riid
			;	cmp byte [edx+13],4
			;	mov eax, 0x80004002
			;	jne .n
			;	mov ecx, [esp+4]	; this
			;	mov edx, [esp+12]	; ppvObj
			;	mov [edx], ecx
			;	inc dword [ecx+4]
			;	xor eax,eax
			;.n:	ret
			
			NumPut("Int64",0x8b0441ff04244c8b,"Int",0xc30441,AddRef)	; 11 bytes
			;	mov ecx, [esp+4]	; get this
			;	inc dword [ecx+4]	; increment [this+A_PtrSize]
			;	mov eax, [ecx+4]
			;	ret
			
			NumPut("Int64",0x740449ff04244c8b,"Int64",0x0871ffc304418b04,"Char", 0xb8,
				"Ptr",DllCall('GetProcAddress','ptr',Kernel32,'astr','CloseHandle','ptr'),
				"Int64",0xc3c031d0ff,Release) ; 26 bytes
			;	mov ecx,[esp+4]
			;	dec dword [ecx+4]
			;	jz .z
			;	mov eax,[ecx+4]
			;	ret
			;.z:
			;	push dword [ecx+8]
			;	mov eax,CloseHandle
			;	call eax
			;	xor eax,eax
			;	ret
				
			; Write(const void *data, UInt32 size, UInt32 *processedSize)
			; DllCall("WriteFile","Ptr",h,"Ptr",data,"UInt",size,"Ptr",processed,"Ptr",0)
			NumPut("Int64",0x0c244c8b0824448b,
				"Int64",0x5152006a1024548b,
				"Int64",0x0871ff14244c8b50,
				"Char", 0xb8,
				"Ptr" , DllCall('GetProcAddress','ptr',Kernel32,'astr','WriteFile','ptr'),
				"Int64",0xc0310374c085d0ff,
				"Short",0xb8c3,
				"Ptr" , GetLastError,
				"Int64",0x0d0000ffff25d0ff,
				"Int64",0xc380070000,Write) ; 56 bytes
			;	mov eax,[esp+8] ; data
			;	mov ecx,[esp+12]	; size
			;	mov edx,[esp+16]	; processedSize
			;	push 0
			;	push edx
			;	push ecx
			;	push eax
			;	mov ecx,[esp+4+16]	; get this
			;	push dword [ecx+8]	; handle
			;	mov eax,WriteFile
			;	call eax		; win32 uses stdcall
			;	test eax,eax
			;	jz .e
			;	xor eax,eax
			;	ret 		; 7z is cdecl
			;.e: mov eax,GetLastError
			;	call eax
			;	and eax,0xFFFF
			;	or eax,0x80070000
			;	ret
			
			; Seek(this, Int64 offset, UInt32 seekOrigin, UInt64 *newPosition))
			; DllCall("SetFilePointerEx","Ptr",h,"Int64",offset,"Ptr",newpos,"UInt",origin)
			NumPut("Int64",0x14244c8b1024548b,
				"Int64",0x448b1424548b5152,
				"Int64",0x0c244c8b50521024,
				"Int"  ,0xb80871ff,
				"Ptr" , SetFilePointerEx,
				"Int64",0xc0310374c085d0ff,
				"Short",0xb8c3,
				"Ptr" , GetLastError,
				"Int64",0x0d0000ffff25d0ff,
				"Int64",0xc380070000,Seek) ; 59 bytes
			;	mov edx,[esp+16]	; origin
			;	mov ecx,[esp+20]	; newpos
			;	push edx		; push origin
			;	push ecx		; push new pos
			;	mov edx,[esp+12+8]	; offset high
			;	mov eax,[esp+8+8]	; offset low
			;	push edx		; push offset hi
			;	push eax		; push offset lo
			;	mov ecx,[esp+4+8]	; get this
			;	push dword [ecx+8]	; get handle
			;	mov eax,SetFilePointerEx
			;	call eax		; win32 uses stdcall
			;	test eax,eax
			;	jz .e
			;	xor eax,eax
			;	ret 		; 7z is cdecl
			;
			;.e: mov eax,GetLastError
			;	call eax
			;	and eax,0xFFFF
			;	or eax,0x80070000
			;	ret

			; SetSize(this, UInt64 newSize)
			; DllCall("SetFileInformationByHandle","Ptr",h,"UInt",6,"Int64*",&size,"UInt",8)
			NumPut("Int64",0x0824548d04244c8b,
				"Int",0xb852086a,
				"Ptr",DllCall('GetProcAddress','ptr',Kernel32,'astr','SetFileInformationByHandle','ptr'),
				"Int64",0x85d0ff0871ff066a,
				"Int",0x310374c0,
				"Short",0xc3c0,
				"Char",0xb8
				"Ptr"  ,GetLastError
				"Int64",0x0d0000ffff25d0ff,
				"Int64",0xc380070000,SetSize) ; 48 bytes
			;	mov ecx,[esp+4] 	; this
			;	lea edx,[esp+8] 	; newSize 
			;	push 8
			;	push edx
			;	mov eax,SetFileInformationByHandle
			;	push 6
			;	push dword [ecx+8]	; push handle for SetFilePointerEx
			;	call eax		; win32 uses stdcall
			;	test eax,eax
			;	jz .e
			;	xor eax,eax
			;	ret 		; 7z is cdecl
			; HRESULT structure: 0x80000000 (severity bit) | FACILITY_WIN32 (0x00070000) | error code (low 16 bits)
			;.e: mov eax,GetLastError
			;	call eax
			;	and eax,0xFFFF
			;	or eax,0x80070000
			;	ret
		}
	}
}
; [/Codebox]

