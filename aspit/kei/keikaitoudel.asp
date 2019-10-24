<%@ LANGUAGE = VBSCRIPT %>
<% Response.Buffer = True %>
<%
'-------------------------------------------------------------------------------
' タイトル  ：回答の削除（掲示板）
' ファイル名：KEIKaitouDel.asp
' 処理内容  ：回答の削除を行う
' 備考      ： 
' 著作権    ：All Rights Reserved. Copyright (C) 2001 日本ユニシス株式会社
'-------------------------------------------------------------------------------
%>

<!-- #include file="./Adovbs.inc" -->

<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META name="GENERATOR" content="UNISYS Bizaction 2.11">
<TITLE><%= Session("LinkType") %></TITLE>
<LINK REL=stylesheet TYPE="text/css" HREF="../Ichiran.css">
</HEAD>

<BODY>
<%	
	on error resume next

	'==============
	' 初期値設定
	'==============	
	MyAppID = "KEI"
	MyAppSubID = "KEI"
	Session("AppSubID") = MyAppSubID

	ErrDBConnection = "E001007"			'DBｱｸｾｽｴﾗｰ

	' 連番の取得
    wRenban = Request.QueryString("Renban")

	'==============
	' 削除チェック
	'==============	
	' 削除するデータが存在するかチェック
	sql = "select * from " & Application(MyAppSubID & "ChildDataTableName") & _
		  " where " & Application(MyAppSubID & "DataTableKey") & " = '" & Session("ShosaiItemKey") & "'" & _
		  " and 連番 = '" & wRenban & "'"

	set rs = server.createobject("adodb.recordset")
	rs.open sql,Session(MyAppID & "UDbConnection"),1,3

	if rs.EOF then
		rs.close
		set rs = nothing
		Session("MessageFLG") = "DEL"
		Response.Redirect "../MessageCom.asp"
	else
		rs.close
		set rs = nothing
	end if

	'==============
	' 削除を実行
	'==============

	' ﾄﾗﾝｻﾞｸｼｮﾝ開始
	Session(MyAppID & "UDbConnection").BeginTrans

	' 回答ﾃﾞｰﾀ削除
	sql = "delete " & Application(MyAppSubID & "ChildDataTableName") & _
		  " where " & Application(MyAppSubID & "DataTableKey") & " = '" & Session("ShosaiItemKey") & "'" & _
		  " and 連番 = '" & wRenban & "'"

	Session(MyAppID & "UDbConnection").Execute sql

	if err.Number <> 0 then
		Session(MyAppID & "UDbConnection").RollbackTrans
		Session("ErrorID") = ErrDBConnection
		Response.Redirect ("./errors.asp" & "?AppID=" & MyAppID)
	end if

	Session(MyAppID & "UDbConnection").CommitTrans

	' 一覧表示画面に戻る
	Response.Redirect(Application(MyAppSubID & "ShosaiURL"))
%>
</CENTER>
</BODY>
</HTML>
