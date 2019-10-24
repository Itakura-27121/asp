<%@ Language=VBScript %>
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
</HEAD>
<BODY>

<%
on error resume next

Response.Write ("アプリケーション変数一覧" & "<BR>")
idx = 0
for each name in Application.Contents
	idx = idx + 1
	Response.Write("[" & idx & "] " & name & " = [" & Application.Contents(name) & "]" & "<BR>")
next

Response.Write ("セッション変数一覧" & "<BR>")
idx = 0
for each name in Session.Contents
	idx = idx + 1
	Response.Write("[" & idx & "] " & name & " = [" & Session.Contents(name) & "]" & "<BR>")
	
next

%>

</BODY>
</HTML>
