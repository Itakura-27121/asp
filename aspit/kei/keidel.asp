<%@ LANGUAGE = VBSCRIPT %>
<% Response.Buffer = True %>
<%
'-------------------------------------------------------------------------------
' タイトル  ：削除（掲示板）
' ファイル名：KEIDel.asp
' 処理内容  ：投稿を削除する
' 備考      ： 
' 著作権    ：All Rights Reserved. Copyright (C) 2001 日本ユニシス株式会社
'-------------------------------------------------------------------------------
%>


<!-- #include file="./Adovbs.inc" -->

<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META name="GENERATOR" content="UNISYS Bizaction 2.11">
<SCRIPT LANGUAGE="JavaScript">
<!--
// 削除確認
function del_kakunin() {
	flag = confirm("削除してもよろしいですか？");
	if (flag == true){
		alert("削除");
	}
}
-->
</SCRIPT>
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
CONST LOAD_NETWORKPATH = "\\testq\ftp_data"
CONST LOAD_USER = "testq\administrator"
CONST LOAD_PASSWORD = "ROOT"

	Session("UploadFileSavePath") = "O:\KEI\FILE"
'	Session("UploadFileSavePath") = "O:\test\KEI\FILE"
	
	if BuildTestDirectory = true then 
		'call asDisplayMsg("送信に失敗しました")
		'call asDisplayMsg(err.description)			'デバッグ用メッセージ(上行と入れ替え) 
	end if
	
	' ネットワークドライブ接続　追加　2003/03/04  E
	on error resume next
	'==============
	' 初期値設定
	'==============	
	MyAppID = "KEI"
	MyAppSubID = "KEI"		'XXXに機能ＩＤをセット
	MyAppDirectory = "KEI"		'XXXに一覧表示があるディレクトリをセット
	Session("AppSubID") = MyAppSubID
	Session("AppDirectory") = MyAppDirectory

	ErrDBConnection = "E001007"			'DBｱｸｾｽｴﾗｰ

	updateTitle = "削除されています"
	updateNaiyou = ""
	updateMailAddress = ""
	updateDelFlg = "1"
	
	'==============
	' 削除チェック
	'==============	
	' 削除するデータが存在するかチェック
	sql = "select * from " & Application(MyAppSubID & "DataTableName") & _
		  " where " & Application(MyAppSubID & "DataTableKey") & " = '" & Session("ShosaiItemKey") & "'"

	set rs = server.createobject("adodb.recordset")
	rs.open sql,Session(MyAppID & "UDbConnection"),1,3

	if rs.EOF then
		rs.close
		set rs = nothing
	
	'ネットワークドライブドライブを削除　追加　2003/03/04 S
	WshNetwork.RemoveNetworkDrive agstrDriveName
	Set WshNetwork = Nothing
	'ネットワークドライブドライブを削除　追加　2003/03/04 S

		Session("MessageFLG") = "DEL"
		Response.Redirect "../MessageCom.asp"
	else
		'添付ファイルがある場合はセットする
		file1 = Trim(rs("ﾌｧｲﾙ名1"))
		rs.close
		set rs = nothing
	end if

	'==============
	' 削除を実行
	'==============
	' 添付ﾌｧｲﾙの削除
	Set objfs = CreateObject("Scripting.FileSystemObject")
	
	if (file1 <> "") and (not isNull(file1)) then
		
	' ネットワークドライブ接続　追加　2003/03/04  S
'--		DeleteFilePath = Server.MapPath("/Aspit_test") & "\KEI\FILE\" & file1
'--		if objfs.FileExists(DeleteFilePath) = true then
'--			objfs.DeleteFile DeleteFilePath
'--		end if
		DeleteFilePath = PlusYen(Session("UploadFileSavePath")) & file1
		if objfs.FileExists(DeleteFilePath) = true then
			objfs.DeleteFile DeleteFilePath
		end if
	' ネットワークドライブ接続　追加　2003/03/04  E
	
	end if	

	set objfs = nothing
	
	' ﾄﾗﾝｻﾞｸｼｮﾝ開始
	Session(MyAppID & "UDbConnection").BeginTrans

	'投稿データ削除
	sql = "delete " & Application(MyAppSubID & "DataTableName") & _
	      " where " & Application(MyAppSubID & "DataTableKey") & " = '" & Session("ShosaiItemKey") & "'"

	Session(MyAppID & "UDbConnection").Execute sql

	if err.Number <> 0 then
	
	'ネットワークドライブドライブを削除　追加　2003/03/04 S
	WshNetwork.RemoveNetworkDrive agstrDriveName
	Set WshNetwork = Nothing
	'ネットワークドライブドライブを削除　追加　2003/03/04 S

		Session(MyAppID & "UDbConnection").RollbackTrans
		Session("ErrorID") = ErrDBConnection
		Response.Redirect ("./errors.asp" & "?AppID=" & MyAppID)
	end if

    '回答データ削除
    sql = "delete " & Application(MyAppSubID & "ChildDataTableName") & " where 投稿番号 = '" & Session("ShosaiItemKey") & "'"
	Session(MyAppID & "UDbConnection").Execute sql

	if err.Number <> 0 then
	
	'ネットワークドライブドライブを削除　追加　2003/03/04 S
	WshNetwork.RemoveNetworkDrive agstrDriveName
	Set WshNetwork = Nothing
	'ネットワークドライブドライブを削除　追加　2003/03/04 S

		Session("UDbConnection").RollbackTrans
		Session("ErrorID") = ErrDBConnection
		Response.Redirect ("./errors.asp" & "?AppID=" & MyAppID)
	end if
	
	Session(MyAppID & "UDbConnection").CommitTrans
	
	'ネットワークドライブドライブを削除　追加　2003/03/04 S
	WshNetwork.RemoveNetworkDrive agstrDriveName
	Set WshNetwork = Nothing
	'ネットワークドライブドライブを削除　追加　2003/03/04 S

	'一覧表示画面に戻る
	Response.Redirect("../" & MyAppDirectory & "/" & Application(MyAppSubID & "IchiranURL") & "?AddPage=" & Session("IchiranPageNow"))
%>
</CENTER>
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