' develop support script to replace all faults in XML docs (event properties)
Set fso = CreateObject("Scripting.FileSystemObject")
Set ifile = fso.OpenTextFile("bin\Release\ScriptAddin.xml", 1)
wscript.Echo "reading bin\Release\ScriptAddin.xml"
theText = ifile.readAll()
Set regEx = New RegExp
regEx.Global = True
regEx.IgnoreCase = True
regEx.Pattern = "F:ScriptAddin.AddInEvents._Application"
changedText = regEx.Replace(theText, "P:ScriptAddin.AddInEvents.Application")

ifile.Close
Set ifile = Nothing
wscript.Echo "writing bin\Release\ScriptAddin.xml"
Set ofile = fso.CreateTextFile("bin\Release\ScriptAddin.xml", True)
ofile.write(changedText) 
ofile.Close
Set ofile = Nothing
Set fso = Nothing

