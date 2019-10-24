<%@ LANGUAGE = VBSCRIPT %>
<% Response.Buffer = True %>
<%
'-------------------------------------------------------------------------------
' タイトル  ：初期化（掲示板）
' ファイル名：KEI01Shusei.asp
' 処理内容  ：修正を行うために初期化を行う
' 備考      ： 
' 著作権    ：All Rights Reserved. Copyright (C) 2001 日本ユニシス株式会社
'-------------------------------------------------------------------------------
%>
<!-- #include file="./Adovbs.inc" -->
<!-- #include file="./InitProc.inc" -->

<%
	Session("ENQID") = "KEI"				'XXXに機能ＩＤをセット
	MyAppSubID = "KEI"           'XXXに機能ＩＤをセット
	Session("AppSubID") = MyAppSubID
%>
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META name="GENERATOR" content="UNISYS Bizaction 2.11">
</HEAD>
<BODY>
<%
	on error resume next

	'---------------------------------
	' TempFile内のﾌｧｲﾙをすべて削除する
	'---------------------------------
	Set objfs = CreateObject("Scripting.FileSystemObject")
	objfs.DeleteFile Server.MapPath("/Aspit") & "\Tmpfile\" & session("TempFolderName") & "\" & "*.*"
	set objfs = nothing

	
	'エラーの初期化
	Session("MaxLenFlag") = "OK"
	Session("DateFlag") = "OK"
	Session("HisuuFlag") = "OK"
	Session("NumericFlag") = "OK"

	Session("Upload1") = "OK"
	
	'-------------
	' ｴﾗｰ番号設定
	'-------------
	ErrDBConnection = "E001007"			'DBｱｸｾｽｴﾗｰ

	'-------------
	' SQL文の作成
	'-------------

	sql = "select * from " & Application(MyAppSubID & "DataTableName") & _
		  " where " & Application(MyAppSubID & "DataTableKey") & " = '" & Session("ShosaiItemKey") & "'"

	set rs = server.createobject("adodb.recordset")
	rs.open sql,Session(MyAppID & "UDbConnection"),adOpenStatic,adLockReadOnly

	if err.Number <> 0 then
		rs.close
		set rs = nothing
		Session("ErrorID") = ErrDBConnection
		Response.Redirect ("./errors.asp" & "?AppID=" & MyAppID)
	end if
	
	rs.MoveFirst
	if rs.EOF then
		rs.close
		set rs = nothing
		Session("MessageFLG") = "UPD"
		Response.Redirect "../MessageCom.asp"

	else
		' 取得した値をｾｯｼｮﾝ変数に設定
		Session("Toukousha") = trim(rs.fields("投稿者名称"))
		Session("text1") = trim(rs.fields("ﾀｲﾄﾙ"))
		Session("textarea1") = trim(rs.fields("内容"))
        Session("text3") = trim(rs.Fields("ﾒｰﾙｱﾄﾞﾚｽ"))
		Session("radiobtn1") = trim(rs.Fields("閲覧ﾌﾗｸﾞ"))
	  if ((Session("ComType") = 1 or Session("ComType") = 3) and Session("LinkType") = "取引先様への問い合わせ") or ((Session("ComType") = 1 or Session("ComType") = 2) and Session("LinkType") = "外食企業様へのお知らせ") then
			Session("dropdown1") = rs.Fields("対象企業CD")
	  end if
		' ﾌｫｰﾏｯﾄ変換
		wValue = rs.fields("回答期限日")
		set objFormat = Server.CreateObject("EBCheck.EBComFormat")
		objFormat.Value = wValue
		objFormat.VarType = VarType(wValue)
		objFormat.FormatJoken = "YYYY/MM/DD"		
	
		ValueChange = ""
		ValueChange = objFormat.FormatChange
		set objFormat = nothing
	
		Session("text2") = ValueChange
		Session("KigenNen") = cint(left(ValueChange,4))
		Session("KigenTuki") = cint(mid(ValueChange,6,2))
		Session("KigenHi") = cint(mid(ValueChange,9,2))
		
		if Session("dropdown1") <> "" then
			Session("dropdown1") = cint(Session("dropdown1"))
		end if			
		
		'添付ファイル１
		Session("file1") = trim(rs.fields("ﾌｧｲﾙ名1K"))
		Session("FileMei1") = trim(rs.fields("ﾌｧｲﾙ名1"))
		Session("DatabaseFILE1") = trim(rs.fields("ﾌｧｲﾙ名1K"))	
	end if
	
	rs.close
	set rs = nothing
	
	' 投稿入力画面へ移動する
	Response.Redirect "KEI02Enquete.asp"
%>
</BODY>
</HTML>
<%
'================
' ｶﾝﾏ挿入処理
'================
function funAddKanma(Moji)

	strlen = len(Moji)
	
	if instr(Moji,".") > 0 then
		strFirst = left(Moji,instr(Moji,".") - 1)
		strLast = right(Moji,strlen - instr(Moji,"."))
	else
		strFirst = Moji
		strLast = ""					
	end if

	idx = 1
	strFirstLen = len(strFirst) 	
	strkanmatuki = ""
	
	if strFirstLen > 3 then
		do while strFirstLen >= 1
			strkanmatuki = strkanmatuki & mid(strFirst,idx,1)
			if ((strFirstLen mod 3) = 1) and (strFirstLen > 3) then
				strkanmatuki = strkanmatuki & ","
			end if
			idx = idx + 1
			strFirstLen = strFirstLen - 1
		loop
		strFirst = strkanmatuki
	end if
	
	if instr(Moji,".") > 0 then
		strFirst = strFirst & "."
	end if
	
	funAddKanma = strFirst & strLast
	
end function
%>