' https://isvbscriptdead.com/vbs-obfuscator/
Option Explicit

Sub Fail(message)
	WScript.StdErr.WriteLine message
	WScript.Quit 1
End Sub

Sub RejectWrapper(fileName)
	Fail "Invalid or unsupported classic wrapper: " & fileName
End Sub

Function ReadWrapper(fso, fileName)
	Const ForReading = 1
	Dim stream, lineText, banner, extraLines
	Set stream = fso.OpenTextFile(fileName, ForReading)
	If Not stream.AtEndOfStream Then lineText = stream.ReadLine
	If Not stream.AtEndOfStream Then
		' Older captures made without //nologo include the CScript banner.
		Set banner = New RegExp
		banner.Pattern = "^Microsoft \(R\) Windows Script Host Version [0-9]+\.[0-9]+$"
		If Not banner.Test(lineText) Then RejectWrapper fileName
		If stream.ReadLine <> "Copyright (C) Microsoft Corporation. All rights reserved." Then RejectWrapper fileName
		If stream.ReadLine <> "" Then RejectWrapper fileName
		lineText = stream.ReadLine
	End If
	extraLines = Not stream.AtEndOfStream
	stream.Close
	If extraLines Then RejectWrapper fileName
	ReadWrapper = lineText
End Function

Function DecodeCharacter(fields, fileName)
	Dim code, divisor
	Select Case fields(1)
		Case "+"
			code = CLng(fields(0)) + CLng("&H" & fields(2))
		Case "/"
			divisor = CLng("&H" & fields(2))
			If divisor = 0 Then RejectWrapper fileName
			code = CLng(fields(0)) / divisor
		Case Else
			code = CLng("&H" & fields(3)) - CLng(fields(4))
	End Select
	If code < 0 Or code > 255 Or code <> Fix(code) Then RejectWrapper fileName
	DecodeCharacter = Chr(code)
End Function

Function DecodeWrapper(text, termPattern, fileName)
	Const Prefix = "Execute "
	Dim terms, term, chars(), offset, i
	If StrComp(Left(text, Len(Prefix)), Prefix, vbTextCompare) <> 0 Then RejectWrapper fileName

	Set terms = termPattern.Execute(text)
	ReDim chars(terms.Count)
	offset = Len(Prefix)
	i = 0
	For Each term In terms
		' A global regex can skip unknown text. Require every term to be adjacent.
		If term.FirstIndex <> offset Then RejectWrapper fileName
		chars(i) = DecodeCharacter(term.SubMatches, fileName)
		offset = offset + term.Length
		i = i + 1
	Next
	If StrComp(Mid(text, offset + 1), "vbCrLf", vbTextCompare) <> 0 Then RejectWrapper fileName
	chars(i) = vbCrLf
	DecodeWrapper = Join(chars, "")
End Function

If WScript.Arguments.Count = 0 Then
	Fail "Usage: cscript.exe //nologo vbs_defuscator.vbs <wrapper.vbs> [...]"
End If

Dim termPattern
Set termPattern = New RegExp
termPattern.Global = True
termPattern.IgnoreCase = True
termPattern.Pattern = "Chr\((?:" & _
	"(-?[0-9]{1,7})([+/])CLng\(&H([0-9A-F]{1,4})\)" & _
	"|CLng\(&H([0-9A-F]{1,4})\)-([0-9]{1,5})" & _
	")\)&"

Dim fso, fileName, text
Set fso = CreateObject("Scripting.FileSystemObject")
For Each fileName In WScript.Arguments
	' CScript can report file errors with a successful process exit code.
	On Error Resume Next
	text = ReadWrapper(fso, fileName)
	If Err.Number <> 0 Then Fail "Cannot read " & fileName & ": " & Err.Description
	On Error GoTo 0

	WScript.Echo DecodeWrapper(text, termPattern, fileName)
Next
