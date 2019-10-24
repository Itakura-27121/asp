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
	' ネットワークドライブ接続　追加　2003/03/04  S

Dim WshNetwork		'ネットワークドライブオブジェクト
Dim agstrDriveName
'CONST LOAD_DRIVE = "O:"
'CONST LOAD_NETWORKPATH = "\\fs1\ftpdata"
'CONST LOAD_USER = "f-aspit\administrator"
'CONST LOAD_PASSWORD = "aspitadmin"
CONST LOAD_DRIVE = "O:"
CONST LOAD_NETWORKPATH = "\\tohosv\ftpdata"
CONST LOAD_USER = "tohosv\administrator"
CONST LOAD_PASSWORD = "aspit"

	Session("UploadFileSavePath") = "O:\KEI\FILE"
'	Session("UploadFileSavePath") = "O:\test\KEI\FILE"
	
	if BuildTestDirectory = true then 
		'call asDisplayMsg("送信に失敗しました")
		'call asDisplayMsg(err.description)			'デバッグ用メッセージ(上行と入れ替え) 
	end if
	
	' ネットワークドライブ接続　追加　2003/03/04  E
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
	
	'ネットワークドライブドライブを削除　追加　2003/03/04 S
	WshNetwork.RemoveNetworkDrive agstrDriveName
	Set WshNetwork = Nothing
	'ネットワークドライブドライブを削除　追加　2003/03/04 S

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

	' ネットワークドライブ接続　追加　2003/03/04  S
'--			    FilePath = Server.MapPath("/Aspit") & "\" & MyAppSubID & "\FILE\" & Session("FileMei" & i )
'--		    	if objfs.FileExists(FilePath) = true then
'--	    			objfs.DeleteFile FilePath
'--   			end if
				FilePath = PlusYen(Session("UploadFileSavePath")) & Session("FileMei" & i )
				if objfs.FileExists(FilePath) = true then
					objfs.DeleteFile FilePath
				end if

	' ネットワークドライブ接続　追加　2003/03/04  E
	
			end if
		else
			' ﾃﾞｰﾀﾍﾞｰｽに登録されたﾌｧｲﾙ名との比較
			if (Session("file" & i ) = Session("DatabaseFILE" & i )) then
				' TempFile内にﾌｧｲﾙが存在するか確認する
				ExitPath = Server.MapPath("/Aspit") & "\Tmpfile\" & Session("TempFolderName") & "\" & Session("file" & i )
'				ExitPath = Server.MapPath("/Aspit_test") & "\Tmpfile\" & Session("TempFolderName") & "\" & Session("file" & i )
				
				' ﾌｧｲﾙが存在すれば、TempFile内にあるﾌｧｲﾙを名前を一意にしてｺﾋﾟｰする
				if objfs.FileExists(ExitPath) = true then

					' ﾌｧｲﾙを削除
					if Session("DatabaseFILE" & i ) <> "" then
						DeleteFileName = Session("ShosaiItemKey") & "0" & i

	' ネットワークドライブ接続　追加　2003/03/04  S
'--						DeleteFilePath = Server.MapPath("/Aspit") & "\" & MyAppSubID & "\FILE\" & DeleteFileName & "*.*"
'--						objfs.DeleteFile DeleteFilePath
						DeleteFilePath = PlusYen(Session("UploadFileSavePath"))  & DeleteFileName & "*.*"
						objfs.DeleteFile DeleteFilePath
	' ネットワークドライブ接続　追加　2003/03/04  E

					end if

					' TempFile内にあるﾌｧｲﾙを名前を一意にしてｺﾋﾟｰする
					FromPath = Server.MapPath("/Aspit") & "\TmpFile\" & Session("TempFolderName") & "\" & Session("file" & i )
'					FromPath = Server.MapPath("/Aspit_test") & "\TmpFile\" & Session("TempFolderName") & "\" & Session("file" & i )
			        Kakuchoushi = objfs.GetExtensionName(Session("file" & i ))

					FileName = Session("ShosaiItemKey") & "0" & i & FN & "." & Kakuchoushi

	' ネットワークドライブ接続　追加　2003/03/04  S
'--					ToPath = Server.MapPath("/Aspit") & "\" & MyAppSubID & "\FILE\" & FileName

					' ﾌｧｲﾙのｺﾋﾟｰ
'--					objfs.CopyFile FromPath,ToPath
	
				    ToPath = PlusYen(Session("UploadFileSavePath")) & FileName

	    ' ﾌｧｲﾙのｺﾋﾟｰ
				    objfs.CopyFile FromPath,ToPath

	' ネットワークドライブ接続　追加　2003/03/04  E
				
					Session("DBUploadFile" & i ) = FileName
				else
					Session("DBUploadFile" & i ) = Session("FileMei" & i )
				end if
			else
				' ﾌｧｲﾙを削除
				if Session("DatabaseFILE" & i ) <> "" then
					DeleteFileName = Session("ShosaiItemKey") & "0" & i

	' ネットワークドライブ接続　追加　2003/03/04  S
'--					DeleteFilePath = Server.MapPath("/Aspit") & "\" & MyAppSubID & "\FILE\" & DeleteFileName & "*.*"
'--					objfs.DeleteFile DeleteFilePath
					DeleteFilePath = PlusYen(Session("UploadFileSavePath")) & DeleteFileName & "*.*"
					objfs.DeleteFile DeleteFilePath
	' ネットワークドライブ接続　追加　2003/03/04  E

				end if
				
				' TempFile内にあるﾌｧｲﾙを名前を一意にしてｺﾋﾟｰする
				FromPath = Server.MapPath("/Aspit") & "\Tmpfile\" & Session("TempFolderName") & "\" & Session("file" & i )
'				FromPath = Server.MapPath("/Aspit_test") & "\Tmpfile\" & Session("TempFolderName") & "\" & Session("file" & i )
			    Kakuchoushi = objfs.GetExtensionName(Session("file" & i ))

				FileName = Session("ShosaiItemKey") & "0" & i & FN & "." & Kakuchoushi

	' ネットワークドライブ接続　追加　2003/03/04  S
'--				ToPath = Server.MapPath("/Aspit") & "\" & MyAppSubID & "\FILE\" & FileName

				' ﾌｧｲﾙのｺﾋﾟｰ
'--				objfs.CopyFile FromPath,ToPath
	
				ToPath = PlusYen(Session("UploadFileSavePath")) & FileName

	    ' ﾌｧｲﾙのｺﾋﾟｰ
				 objfs.CopyFile FromPath,ToPath

	' ネットワークドライブ接続　追加　2003/03/04  E
				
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
'	objfs.DeleteFile Server.MapPath("/Aspit_test") & "\Tmpfile\" & Session("TempFolderName") & "\" & "*.*"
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
	
	'ネットワークドライブドライブを削除　追加　2003/03/04 S
	WshNetwork.RemoveNetworkDrive agstrDriveName
	Set WshNetwork = Nothing
	'ネットワークドライブドライブを削除　追加　2003/03/04 S

		Session(MyAppID & "UDbConnection").RollbackTrans
		Session("ErrorID") = ErrDBUpdate
		Session("ErrorNumber") = err.Number
		Session("ErrorDescription") = err.Description
		Session("ErrorSQL") = sql
		Response.Redirect ("./errors.asp" & "?AppID=" & MyAppID)
	else
		Session(MyAppID & "UDbConnection").CommitTrans
	end if
	
	'ネットワークドライブドライブを削除　追加　2003/03/04 S
	WshNetwork.RemoveNetworkDrive agstrDriveName
	Set WshNetwork = Nothing
	'ネットワークドライブドライブを削除　追加　2003/03/04 S

	' 登録終了画面へ移動
	Response.Redirect(Application(Session("ENQID") & "SEndURL"))

%>
</BODY>
</HTML>
<%

	'  ネットワークドライブ接続用　追加　2003/03/04

function BuildTestDirectory()
'************************************************************************
'*  関数名　　: BuildTestDirectory 
'*  版数　　　: 001
'*  機能概要　: ディレクトリのチェック
'*  引数　　　: 無し
'*  戻り値　　: True:成功  False:失敗
'*  備考　　　:
'*  更新履歴　: 2001/06/29 Ver 001 版数を001とする  by 志藤
'************************************************************************
dim FSO
dim xPath
dim xCreatePath
dim i
Dim xTimeFlg		'ネットワークドライブ作成成功フラグ
Dim xTime			'時間カウント変数
Dim xCnt			'トライ回数カウント変数
Dim xSec			'ネットワークドライブ接続トライ間隔(秒)
Dim xTryCnt			'ネットワークドライブ接続トライ回数
Dim xChkFlg

	BuildTestDirectory = False
	
	On Error Resume Next
	
	'ネットワークドライブの作成
	Set WshNetwork = CreateObject("WScript.Network")
	xTimeFlg = false
	xCnt = 0
	xTime = Now	
	xSec = 10
	xTryCnt = 3
	do
		err.clear
		if cdate(xTime) =< cdate(now) then
			xTime = dateadd("s",xSec,Now)			'xSec秒おきにトライ
			If GetUnusedDrive(LOAD_DRIVE, agstrDriveName) = True Then
				'共有ドライブ作成
				WshNetwork.MapNetworkDrive agstrDriveName,LOAD_NETWORKPATH,,LOAD_USER,LOAD_PASSWORD
				if err=0 then
				'作成成功
					xTimeFlg = true
				end if
			else
				if cint(xCnt) = cint(xTryCnt) then		'計xTryCnt回しても駄目な時はエラー
'					call asDisplayMsg ("只今サーバーが込み合っています。しばらくしてからもう一度行ってください。")
					exit function
				end if
				xCnt = xCnt + 1
			end if
		end if
	loop while xTimeFlg = false
	Set FSO = Server.CreateObject("Scripting.FileSystemObject")
	xPath = Session("UploadFileSavePath")
	xPath = PlusYen(xPath)

	'指定フォルダの存在チェック(なければ作成)
	if not FSO.FolderExists(xPath) then
		xCreatePath = ""
		xCnt = 0
		xChkFlg = false
		for i=1 to len(xPath)
			if mid(xPath,i,2) = "\\" then
				xCnt = xCnt + 1
				xChkFlg = true
			end if
			if xChkFlg = true then
				if xCnt = 1 then
				'ドライブチェック
					if not FSO.DriveExists(xCreatePath) then
'						call asDisplayMsg ("サーバーに指定ドライブが用意されていません。<br>システム管理者にご連絡下さい。")
						set FSO = nothing
						exit function
					end if
				else
				'フォルダチェック。なければ作成
					if not FSO.FolderExists(xCreatePath) then 
						FSO.CreateFolder(xCreatePath)	'指定ディレクトリの作成
					end if
				end if
				xChkFlg = false
			end if
			xCreatePath = xCreatePath & mid(xPath,i,1)
		next
	end if

	if err.number <> 0 then
		call asDisplayMsg(err.description)
		set FSO = nothing
		exit function
	end if
	
	set FSO = nothing
	BuildTestDirectory = True	
end function
%>

<%
function PlusYen(xPath)
'************************************************************************
'*  関数名　　: function PlusYen(xPath)
'*  版数　　　: 001
'*  機能概要　: \を\\に変える
'*  引数　　　: xPath:パス
'*  戻り値　　: 変換後パス
'*  備考　　　:
'*  更新履歴　: 2001/09/28 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim i
Dim xTemp

	PlusYen = ""
	if right(xPath,1) <> "\" then
		xPath = xPath & "\"
	end if
	xTemp = ""
	for i=1 to len(xPath)
		if mid(xPath,i,1) = "\" then
			xTemp = xTemp & mid(xPath,i,1) & "\"
		else
			xTemp = xTemp & mid(xPath,i,1)
		end if
	next
	PlusYen = xTemp
end function
%>

<%
Function GetUnusedDrive(xChoseDrive,xResultDrive)
'************************************************************************
'*  関数名　　: Function GetUnusedDrive() 
'*  版数　　　: 001
'*  機能概要　: 空きドライブを取得
'*  引数　　　: xChoseDrive 初回検索時指定ドライブ("X:")
'*  　　　　　: xResultDrive 検索結果ドライブ("X:")
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　: xChoseDriveは空文字でも可
'*  更新履歴　:
'************************************************************************
Dim FS               'FileSystemObject
Dim i
Dim xDrive(20)

    GetUnusedDrive = False
    xResultDrive = ""
    Set FS = Server.CreateObject("Scripting.FileSystemObject")
    
    If xChoseDrive <> "" And Len(xChoseDrive) = 2 Then
    '指定ドライブを検索
        If Not FS.DriveExists(xChoseDrive) Then
            xResultDrive = xChoseDrive
            Set FS = Nothing
            GetUnusedDrive = True
            Exit Function
        End If
    End If
    
    xDrive(0) = "O:"
    xDrive(1) = "P:"
    xDrive(2) = "Q:"
    xDrive(3) = "R:"
    xDrive(4) = "S:"
    xDrive(5) = "T:"
    xDrive(6) = "U:"
    xDrive(7) = "V:"
    xDrive(8) = "W:"
    xDrive(9) = "X:"
    xDrive(10) = "Y:"
    xDrive(11) = "Z:"
    xDrive(12) = "F:"
    xDrive(13) = "G:"
    xDrive(14) = "H:"
    xDrive(15) = "I:"
    xDrive(16) = "J:"
    xDrive(17) = "K:"
    xDrive(18) = "L:"
    xDrive(19) = "M:"
    xDrive(20) = "N:"

    For i = 0 To UBound(xDrive, 1)
        If Not FS.DriveExists(xDrive(i)) Then
            xResultDrive = xDrive(i)
            Set FS = Nothing
            GetUnusedDrive = True
            err.clear
            Exit Function
        End If
    Next
    Set FS = Nothing
End Function
%>