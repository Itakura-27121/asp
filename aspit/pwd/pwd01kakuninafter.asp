<%@ LANGUAGE = VBSCRIPT %>
<% Response.Buffer = True %>

<!-- #include file="./InitProc.inc" -->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="UNISYS Bizaction 3.0">
<title>会員情報</title>
<link REL="stylesheet" TYPE="text/css" HREF="../enquete.css">
</head>
<body>
		
<%
	'on error resume next

	MyAppSubID = MyAppID & "01"	'ｺﾝﾃﾝﾂID

	' 戻るﾎﾞﾀﾝがｸﾘｯｸされた時
	'%CUSTOMIZE Kakunin 3(1)②↓%
	if Request.Form("Return.X") <> "" then
			' ｱﾝｹｰﾄ入力画面へ移動
		Response.Redirect(Application(MyAppID & "EnqueteURL"))
	end if

	' ｴﾗｰID設定
	ErrDBUpdate = "E02002"					' DB更新ｴﾗｰ

	'==========
	' 更新処理
	'==========
	if Session("sql_update") <> "" then
		' ﾄﾗﾝｻﾞｸｼｮﾝ開始
		Session(MyAppID & "UDbConnection").BeginTrans

		' ﾃｰﾌﾞﾙ更新
		Session(MyAppID & "UDbConnection").Execute Session("sql_update")

		' 更新ｴﾗｰﾁｪｯｸ
		if err.Number <> 0 then
			Session("ErrorNumber") = err.Number
			Session("ErrorDescription") = err.Description
			Session("ErrorSQL") = Session("sql_update")
			Session("ErrorID") = ErrDBUpdate
			Session(MyAppID & "UDbConnection").RollbackTrans
			Response.Redirect ("./errors.asp" & "?AppID=" & MyAppID)
		else
			Session(MyAppID & "UDbConnection").CommitTrans
		end if
	end if

	Session("InitFlg") = 0

	' 登録終了画面へ移動
	Response.Redirect(Application(MyAppID & "EndURL"))
%>
	<tr><td>
	<table cellspacing="0" cellpadding="0" border="0" width="750">
		<tr>
		<td align="center">
			<img src="../Image/header/ALL-TN.gif">
		</td>
		</tr>
	</table>	
	</td></tr>
</body>
</html>
