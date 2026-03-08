7-zip is an open source archiver that supports multiple archive formats.
Usage of 7z.dll requires custom COM interfaces (see implementations below).
Mcode is used where 7z uses multithreading (e.g. to read files).
Mcode only tested for 64 bit AHK (32 bit Mcode not tested).

; To create or open archive:
arc := archive("test.7z")

; To set password:
arc.pwd := "Password"

; To set compression options:
arc.SetProperties("x",9,"m","PPMd")
; compression options are in pairs
; above means x9 (maximum compression), mPPMd (method PPMd)

; To add a file to archive:
arc.add(A_ScriptName)
; Note: 7z allows the same file to be added multiple times to an archive.

; To add multiple files:
arc.add("file1","file2","file3")

; To add multiple files using wildcards:
arc.add("*.*")

; To add multiple files with recursion (**\ means any directory level, similar to unix globbing)
arc.add("**\*.*")

; To add a memory buffer as a file:
arc.write(buffer,"destination_name")

; To list files in archive
arc.list()

; To extract files
arc.extract("destination_path")

; To extract a single file to a memory buffer
buf := arc.read("7z.ahk")

Includes support for multivolume archives and tar 
