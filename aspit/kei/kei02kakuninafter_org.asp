<%@ LANGUAGE = VBSCRIPT %>
<% Response.Buffer = True %>
<%
'-------------------------------------------------------------------------------
' タイトル  ：DB登録（掲示板）
' ファイル名：KEI01KakuninAfter.asp
' 処理内容  ：投稿内容をDBに登録する
' 備考      ： 
' 著作権    ：All Rights Reserved. Copyright (C) 2001 日本ユニシス株式会社
'-------------------------------------------------------------------------------
%>

<!-- #include file="./InitProc.inc" -->

<%
	' ｺﾝﾃﾝﾂID設定
	MyContentID = "KEI"				'XXXに機能ＩＤをセット
	MyAppSubID = "KEI"					'XXXに機能ＩＤをセット
	MyAppDirectory = "KEI"		'XXXに一覧表示があるディレクトリをセット
	Session("AppSubID") = MyAppSubID
	Session("AppDirectory") = MyAppDirectory
%>
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META name="GENERATOR" content="UNISYS Bizaction 2.11">
</HEAD>
<BODY>
<%
	on error resume next
 
	' 戻るﾎﾞﾀﾝがｸﾘｯｸされた時
	'%CUSTOMIZE Kakunin 3(1)②↓%
	if Request.Form("Return.X") <> "" then
			' ｱﾝｹｰﾄ入力画面へ移動
		Response.Redirect(Application(Session("ENQID") & "SEnqueteURL"))
	end if

	' ｴﾗｰID設定
	ErrDBConnection = "E00T001"				' DBｱｸｾｽｴﾗｰ
	ErrNoRecord = "E00T002"					' ﾃﾞｰﾀ存在ｴﾗｰ(0件)
	ErrDBUpdate = "E00T003"					' DB更新ｴﾗｰ
	ErrMaxBangou = "E00T005"				' 最新番号最大値ｴﾗｰ

	'==============
	' 更新チェック
	'==============	
	' 更新するデータが存在するかチェック
	sql = "select * from " & Application(Session("ENQID") & "STableID") & _
		  " where 投稿番号 = '" & Session("ShosaiItemKey") & "'"

	set rs = server.createobject("adodb.recordset")
	rs.open sql,Session(MyAppID & "UDbConnection"),1,3

	if rs.EOF then
		rs.close
		set rs = nothing
		Session("MessageFLG") = "SYU"
		Response.Redirect "../MessageCom.asp"
	else
		rs.close
		set rs = nothing
	end if
'!
	'-----------------------------------
	' アップロードファイルがある場合記述
	'   ﾌｧｲﾙのｺﾋﾟｰ・削除
	'-----------------------------------
	'-----------------------------------
	' ﾌｧｲﾙのｺﾋﾟｰ・削除
	'-----------------------------------

	' 一意の番号を取得する
	Temp = Hour(Now) * 10000 + Minute(Now) * 100 + Second(Now)
	FNNumber = Session.SessionID & Temp
	FN = ""
	for iIndex = 0 to 9

		base = 36^(9-iIndex)

		sho = FNNumber / base
		sho = Fix(sho)
		FNNumber = FNNumber - sho * base

		if sho < 10 then
			FN = FN & sho
		else
			FN = FN & Chr(sho+87)
		end if
	next

	Set objfs = CreateObject("Scripting.FileSystemObject")

	for i = 1 to 1
		if Session("file" & i ) = "" then
			' 対応するﾌｧｲﾙを削除する
			if Session("FileMei" & i ) <> "" then
				FilePath = Server.MapPath("/Aspit") & "\" & MyAppSubID & "\FILE\" & Session("FileMei" & i )
				if objfs.FileExists(FilePath) = true then
					objfs.DeleteFile FilePath
				end if
			end if
		else
			' ﾃﾞｰﾀﾍﾞｰｽに登録されたﾌｧｲﾙ名との比較
			if (Session("file" & i ) = Session("DatabaseFILE" & i )) then
				' TempFile内にﾌｧｲﾙが存在するか確認する
				ExitPath = Server.MapPath("/Aspit") & "\Tmpfile\" & Session("TempFolderName") & "\" & Session("file" & i )
				
				' ﾌｧｲﾙが存在すれば、TempFile内にあるﾌｧｲﾙを名前を一意にしてｺﾋﾟｰする
				if objfs.FileExists(ExitPath) = true then

					' ﾌｧｲﾙを削除
					if Session("DatabaseFILE" & i ) <> "" then
						DeleteFileName = Session("ShosaiItemKey") & "0" & i
						DeleteFilePath = Server.MapPath("/Aspit") & "\" & MyAppSubID & "\FILE\" & DeleteFileName & "*.*"
						objfs.DeleteFile DeleteFilePath
					end if

					' TempFile内にあるﾌｧｲﾙを名前を一意にしてｺﾋﾟｰする
					FromPath = Server.MapPath("/Aspit") & "\TempFile\" & Session("TempFolderName") & "\" & Session("file" & i )
			        Kakuchoushi = objfs.GetExtensionName(Session("file" & i ))

					FileName = Session("ShosaiItemKey") & "0" & i & FN & "." & Kakuchoushi
					ToPath = Server.MapPath("/Aspit") & "\" & MyAppSubID & "\FILE\" & FileName

					' ﾌｧｲﾙのｺﾋﾟｰ
					objfs.CopyFile FromPath,ToPath
				
					Session("DBUploadFile" & i ) = FileName
				else
					Session("DBUploadFile" & i ) = Session("FileMei" & i )
				end if
			else
				' ﾌｧｲﾙを削除
				if Session("DatabaseFILE" & i ) <> "" then
					DeleteFileName = Session("ShosaiItemKey") & "0" & i
					DeleteFilePath = Server.MapPath("/Aspit") & "\" & MyAppSubID & "\FILE\" & DeleteFileName & "*.*"
					objfs.DeleteFile DeleteFilePath
				end if
				
				' TempFile内にあるﾌｧｲﾙを名前を一意にしてｺﾋﾟｰする
				FromPath = Server.MapPath("/Aspit") & "\Tmpfile\" & Session("TempFolderName") & "\" & Session("file" & i )
			    Kakuchoushi = objfs.GetExtensionName(Session("file" & i ))

				FileName = Session("ShosaiItemKey") & "0" & i & FN & "." & Kakuchoushi
				ToPath = Server.MapPath("/Aspit") & "\" & MyAppSubID & "\FILE\" & FileName

				' ﾌｧｲﾙのｺﾋﾟｰ
				objfs.CopyFile FromPath,ToPath
				
				Session("DBUploadFile" & i ) = FileName
			end if
		end if	
	next

	' SQL文の作成
	for i = 1 to 1
		if Session("file" & i) = "" then
			Session("sql_set") = Session("sql_set") & "," & "ﾌｧｲﾙ名" & i & " = ''"
		else
			Session("sql_set") = Session("sql_set") & "," & "ﾌｧｲﾙ名" & i & " = '" & Session("DBUploadFile" & i ) & "'"	
		end if
	next	

	'---------------------------------
	' TempFile内のﾌｧｲﾙをすべて削除する
	'---------------------------------
	objfs.DeleteFile Server.MapPath("/Aspit") & "\Tmpfile\" & Session("TempFolderName") & "\" & "*.*"
	set objfs = nothing
'!
	'==========
	' 更新処理
	'==========
	' ﾄﾗﾝｻﾞｸｼｮﾝ開始

	Session(MyAppID & "UDbConnection").BeginTrans

    nowValue = now
	' sql文の作成(UPDATE)
	sql = "update " & Application(Session("ENQID") & "STableID") & _
	      " set " & Session("sql_set") & ",更新日付 = " & "'" & nowValue & "'" &  _
	      " where 投稿番号 = '" & Session("ShosaiItemKey") & "'"

	' 更新
	Session(MyAppID & "UDbConnection").Execute sql
	
	if err.Number <> 0 then
		Session("UDbConnection").RollbackTrans
		Session("ErrorID") = ErrDBUpdate
		Session("ErrorNumber") = err.Number
		Session("ErrorDescription") = err.Description
		Session("ErrorSQL") = sql
		Response.Redirect ("./errors.asp" & "?AppID=" & MyAppID)
	else
		Session(MyAppID & "UDbConnection").CommitTrans
	end if

	' 登録終了画面へ移動
	Response.Redirect(Application(Session("ENQID") & "SEndURL"))

%>
</BODY>
</HTML>
