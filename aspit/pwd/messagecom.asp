<%@ LANGUAGE = VBSCRIPT %>
<% Response.Buffer = True %>


<html>
<head>
<meta http-equiv="Content-Type" content="text/html; charset=shift_jis">
<meta name="GENERATOR" content="UNISYS ExtranetBuilder 1.0">
<link REL="stylesheet" TYPE="text/css" HREF="../Ichiran.css">
<title>メッセージ画面</title>
</head>
<body>
<%
	on error resume next

	'==============
	' 初期値設定
	'==============
	MyAppSubID = Session("AppSubID")
	MyAppDirectory = Session("AppDirectory")

%>
<tr><td align="left">
	<table width="750">
		<tr>
		<form action="<%= Application("portal") %>" method="post">
		<td align="left">
			<input type="image" src="../Image/button/top-go.gif" WIDTH="85" HEIGHT="27">
		</td>
		</form>
		</tr>
	</table>
</td></tr>
<tr><td>
	<table width="750">
	<!--FORM action="./<%= MyAppDirectory %>/<%= MyAppSubID %>Ichiran.asp?AddPage=<%= Session("IchiranPageNow") %>" method="post"-->
	<tr><td align="center">
	<br>
	<br>
	<%
		if Session("MessageFLG") = "DEL" then
			Response.Write "本データは既に削除されています。"
		elseif session("MessageFLG") = "UPD" then
			Response.Write "本データは既に削除されています。"
		elseif session("MessageFLG") = "ITI" then
			Response.Write "選択したデータは既に削除されています。"
		elseif session("MessageFLG") = "SYU" then
			Response.Write "書き込もうとしているデータは既に削除されています。"
		elseif session("MessageFLG") = "KOUKAI" then
			Response.Write "本データは既に公開されています。"
		elseif session("MessageFLG") = "KENGEN" then
			Response.Write "参照する権限がありません。"
		elseif session("MessageFLG") = "KBN" then
			Response.Write "利用者区分がありません。"
		elseif session("MessageFLG") = "USER" then
			Response.Write "ユーザーデータがありません。"
		end if
	%>
	<br>
	<br>
	</td></tr>
	</table>
</td></tr>
<!-- %CUSTOMIZE 2(1)% --><!-- %CUSTOMIZE 2(2)% --><!-- %CUSTOMIZE 2(3)% -->
<tr><td>
	<table width="750">
	<tr>
	<form action="<%= Application(MyAppSubID & "EnqueteURL") %>" method="post" name="form1">
	<td align="center">
		<input type="image" src="../Image/button/back.gif" name="OK" value="ＯＫ" WIDTH="85" HEIGHT="27">
	</td>
	</form>
	</tr>
	</table>
</td></tr>
</body>
</html>
