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

<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META name="GENERATOR" content="UNISYS Bizaction 2.11">
<TITLE><%= Session("LinkType") %></TITLE>
<LINK REL=stylesheet TYPE="text/css" HREF="../enquete.css">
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
CONST LOAD_NETWORKPATH = "\\aspitq2\ftpdata"
CONST LOAD_USER = "administrator"
CONST LOAD_PASSWORD = "aspit2006"

	Session("UploadFileSavePath") = "O:\KEI\FILE"
'	Session("UploadFileSavePath") = "O:\test\KEI\FILE"
	
	if BuildTestDirectory = true then 
		'call asDisplayMsg("送信に失敗しました")
		'call asDisplayMsg(err.description)			'デバッグ用メッセージ(上行と入れ替え) 
	end if
	
	' ネットワークドライブ接続　追加　2003/03/04  E
	
	on error resume next

	MyAppSubID = MyAppID	'ｺﾝﾃﾝﾂID
    MyContentID = "KEI"
    MyAppDirectory = "KEI"
 	Session("AppSubID") = MyAppSubID
	Session("AppDirectory") = MyAppDirectory

	' 戻るﾎﾞﾀﾝがｸﾘｯｸされた時
	'%CUSTOMIZE Kakunin 3(1)②↓%
	if Request.Form("Return.X") <> "" then
			' ｱﾝｹｰﾄ入力画面へ移動
		Response.Redirect(Application(MyContentID & "EnqueteURL"))
	end if

	' ｴﾗｰID設定
	ErrDBUpdate = "E02002"					' DB更新ｴﾗｰ

    'ﾃｰﾌﾞﾙ名設定
    SaibanTable = "M_投稿用採番"       '投稿用採番ﾃｰﾌﾞﾙ

	'==========
	' 更新処理
	'==========
	if Session("sql_insert") <> "" then

		' ﾄﾗﾝｻﾞｸｼｮﾝ開始
		Session(MyAppID & "UDbConnection").BeginTrans

	   '----------------------------
	   ' 採番処理(投稿用採番テーブル)
	   '----------------------------
	   ' sql文の作成
	   sql = "select * from " & SaibanTable & _
		     " where ｺﾝﾃﾝﾂID = '" & MyContentID & "';"

	   ' 投稿用採番ﾃｰﾌﾞﾙの抽出
	   set rs = Session(MyAppID & "UDbConnection").Execute(sql)

       if rs.BOF or rs.EOF then
		  ' ﾃﾞｰﾀが存在しない時
			rs.close
			set rs = nothing
	
	'ネットワークドライブドライブを削除　追加　2003/03/04 S
	WshNetwork.RemoveNetworkDrive agstrDriveName
	Set WshNetwork = Nothing
	'ネットワークドライブドライブを削除　追加　2003/03/04 S

			Session(MyAppID & "UDbConnection").RollbackTrans
			Session("ErrorID") = ErrDBConnection
			Response.Redirect ("./errors.asp" & "?AppID=" & MyAppID)
	   else  
		  ' 最新番号編集処理
			wBangou = trim(rs.fields("最新番号"))
			Bangoulen = len(wBangou)
			Bangouend = ""
			
			for i = 1 to Bangoulen
				Bangouend = Bangouend & "9"
			next
			if wBangou = Bangouend then
				' 最新番号がENDに達した場合
				rs.close
				set rs = nothing
				Session(MyAppID & "UDbConnection").RollbackTrans
				Session("ErrorID") = ErrDBConnection
				Response.Redirect ("./errors.asp" & "?AppID=" & MyAppID)
			else
				wBangou = wBangou + 1
			end if 

			' 最新番号の0埋め処理
			Bangou = ""
			for i = 1 to Bangoulen - len(wBangou)
				Bangou = Bangou & "0"
			next
			Bangou = Bangou & wBangou

            NowValue = now
			' sql文の作成
			sql = "update " & SaibanTable & " set 最新番号 = '" & Bangou & "', 更新日付 = '" & NowValue & "'" & _
				  " where ｺﾝﾃﾝﾂID = '" & MyContentID & "'"

			' 採番ﾃｰﾌﾞﾙの更新
			Session(MyAppID & "UDbConnection").Execute sql
			
			rs.close
			set rs = nothing
		end if

        '---------------------------
        'ｱｯﾌﾟﾛｰﾄﾞﾌｧｲﾙのｺﾋﾟｰ・削除
        '---------------------------
        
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

    if Session("file1") <> "" then
    
        strFromPath1 = Server.MapPath("/Aspit") & "\Tmpfile\" & Session("TempFolderName") & "\" & Session("file1")
'        strFromPath1 = Server.MapPath("/Aspit_test") & "\Tmpfile\" & Session("TempFolderName") & "\" & Session("file1")
        Kakuchoushi1 = objfs.GetExtensionName(Session("file1"))
        FileName1 = MyContentID & Bangou & "01" & FN & "." & Kakuchoushi1
               

	' ネットワークドライブ接続　追加　2003/03/04  S
	
'--	       strToPath1 = Server.MapPath("/Aspit") & "\" & MyContentID & "\FILE\" & FileName1

	    ' ﾌｧｲﾙのｺﾋﾟｰ
'-- 	   objfs.CopyFile strFromPath1,strToPath1
	    
	    strToPath1 = PlusYen(Session("UploadFileSavePath")) & FileName1

	    ' ﾌｧｲﾙのｺﾋﾟｰ
	    objfs.CopyFile strFromPath1,strToPath1

	' ネットワークドライブ接続　追加　2003/03/04  E

		' ﾃｰﾌﾞﾙ項目名の設定
		Session("wTableItem") = "ﾌｧｲﾙ名1," & Session("wTableItem")

		' 項目値の設定
		Session("wTableValue") = "'" & FileName1 & "'," & Session("wTableValue")

		' ﾌｧｲﾙの削除
		objfs.DeleteFile Server.MapPath("/Aspit") & "\Tmpfile\" & Session("TempFolderName") & "\" & Session("file1")
'		objfs.DeleteFile Server.MapPath("/Aspit_test") & "\Tmpfile\" & Session("TempFolderName") & "\" & Session("file1")
	end if 
	
	'-----------------------------------
	' TempFile内のﾌｧｲﾙをすべて削除する
	'-----------------------------------
	objfs.DeleteFile Server.MapPath("/Aspit") & "\TmpFile\" & Session("TempFolderName") & "\" & "*.*"
'	objfs.DeleteFile Server.MapPath("/Aspit_test") & "\TmpFile\" & Session("TempFolderName") & "\" & "*.*"
	
	set objfs = nothing
	
	'-----------------------------------
	' 掲示板ﾃｰﾌﾞﾙ追加処理
	'-----------------------------------
	
		NowValue = now
		Bangou = MyContentID & Bangou
		
    	' ﾃｰﾌﾞﾙ項目の設定
    	
    	wTableItem = "投稿番号," & Session("wTableItem") & ",投稿日,更新日付"
        wTableValue = "'" & Bangou & "'," & Session("wTableValue") & ",'" & NowValue & "','" & NowValue & "'"

	    ' sql文の作成
	    sql_insert = "insert into " & Application(MyAppSubID & "TableID") & " (" & wTableItem & ") values (" & wTableValue & ")"

		' ﾃｰﾌﾞﾙ更新
		Session(MyAppID & "UDbConnection").Execute sql_insert

		' 更新ｴﾗｰﾁｪｯｸ
		if err.Number <> 0 then
	
	'ネットワークドライブドライブを削除　追加　2003/03/04 S
	WshNetwork.RemoveNetworkDrive agstrDriveName
	Set WshNetwork = Nothing
	'ネットワークドライブドライブを削除　追加　2003/03/04 S

			Session("ErrorNumber") = err.Number
			Session("ErrorDescription") = err.Description
			Session("ErrorSQL") = sql_insert
			Session("ErrorID") = ErrDBUpdate
			Session(MyAppID & "UDbConnection").RollbackTrans
			Response.Redirect ("./errors.asp" & "?AppID=" & MyAppID)
		else
			Session(MyAppID & "UDbConnection").CommitTrans
		end if
	end if	
	
	'ネットワークドライブドライブを削除　追加　2003/03/04 S
	WshNetwork.RemoveNetworkDrive agstrDriveName
	Set WshNetwork = Nothing
	'ネットワークドライブドライブを削除　追加　2003/03/04 S

	' 登録終了画面へ移動
	Response.Redirect(Application(MyAppSubID & "EndURL"))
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
