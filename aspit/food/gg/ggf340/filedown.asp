<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<% 
'************************************************************************
'*  ファイル名　  : sousin1.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 送信（Ｗｅｂサーバ）画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2009/06/26 Rev.9.6.26 新規登録 by M.Iiduka
'*          　　　: 2009/07/29 Rev.9.7.29 Master.cabをZMaster.cabに変更 by 鈴木
'*                : 2009/11/26 Rev.9.11.26 ネットワークドライブ⇒COMオブジェクトへ変更 by M.Iiduka
'************************************************************************
%>
<%
	'----------------- add-start Rev.9.7.29 By 鈴木 Master.cabをZMaster.cabに変更
	Const P_CON_FNAME_MASTER       = "ZMaster.cab"
	Const P_CON_FNAME_PROGRAM      = "Aspit.cab"
	Const P_CON_FNAME_BKUP_MASTER  = "ZMaster_bak.cab"
	Const P_CON_FNAME_BKUP_PROGRAM = "Aspit_bak.cab"
	'----------------- add-end   Rev.9.7.29 By 鈴木
	
	Dim agstrDriveName
	Dim agstrCreateDate

	'セッションチェック
	if cfSessionChk then 	
		'DB接続
		if (cfConnectDatabase()) then
			call Main()
			'DB切断
			call cfCloseDatabase
		end if
	end if

Sub Main
'************************************************************************
'*  関数名　　: Sub MAIN() 
'*  版数　　　: 001
'*  機能概要　: データ送信のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/06/26 Rev.9.6.26 新規登録 by M.Iiduka
'*  更新履歴　: 2009/11/26 Rev.9.11.26 ネットワークドライブ⇒COMオブジェクトへ変更 by M.Iiduka
'************************************************************************
Dim ReadDirectory	'読み込みファイル格納ディレクトリ
Dim FileNm			'ダウンロード対象ファイル名
Dim objBASP
Dim Buffer
Dim FSO				'FileSystemObject
Dim strByRefVal     '一時ファイル配置結果
Dim xSql
Dim FS
Dim xResultDrive
Dim WshNetwork
	
On Error Resume Next
	
	'読み込みファイルがあるディレクトリの指定
	ReadDirectory = Request("TargetDir")
	
	select case cint(Request("hidFileNo"))
	case 0
		FileNm = P_CON_FNAME_MASTER
	case 1
		FileNm = P_CON_FNAME_PROGRAM
	case 2
		FileNm = P_CON_FNAME_BKUP_MASTER
	case 3
		FileNm = P_CON_FNAME_BKUP_PROGRAM
	end select

	Set objBASP = Server.CreateObject("BASP21")
	Buffer = objBASP.BinaryRead(ReadDirectory & FileNm)
	
	Response.Buffer = TRUE
	Response.Clear
	If InStr(Request.ServerVariables("HTTP_USER_AGENT"), " MSIE 5.5;") > 0 Then
	'IE 5.5 の場合の回避策
		Response.ContentType = "application/octet-stream-dummy"
	Else
	'その他のブラウザ
		Response.ContentType = "application/octet-stream"
	End If
	Response.AddHeader "content-disposition", "inline;filename="& FileNm
	Response.BinaryWrite Buffer

	Set objBASP = Nothing
	Response.Flush 

	'ネットワークドライブ（M：）に接続
	xResultDrive = "M:"
	Set FS = CreateObject("Scripting.FileSystemObject")
	If Not FS.DriveExists(xResultDrive) Then
		Set WshNetwork = CreateObject("WScript.Network")
		WshNetwork.MapNetworkDrive xResultDrive,LOAD_NETWORKPATH,,LOAD_USER,LOAD_PASSWORD
		Set WshNetwork = Nothing
	end if
	Set FS = Nothing
		
	'作業オブジェクト作成
	Set FSO = Server.CreateObject("ByRefProj.ByRefObj")
    
	'システム管理者の場合、世代管理しない
	if Session("ComType") <> 1 then
		
		select case cint(Request("hidFileNo"))
		case 0 '最新マスタ
			'前回マスタリネーム("ZMaster_bak.cab"⇒"2ZMaster_bak.cab")
			strByRefVal = FSO.comRename(ReadDirectory & P_CON_FNAME_BKUP_MASTER,ReadDirectory & "2" & P_CON_FNAME_BKUP_MASTER)
			if Len(strByRefVal) > 1 then
				call asErrorHTML(99) 'エラー発生
				call csOutputLogTxt(err.number, "Main(filedown.asp) [vb]前回マスタリネーム失敗:" & strByRefVal, "Error","ggf340")
				exit sub
			end if
			'最新マスタリネーム("ZMaster.cab"⇒"ZMaster_bak.cab")
			strByRefVal = FSO.comRename(ReadDirectory & P_CON_FNAME_MASTER,ReadDirectory & P_CON_FNAME_BKUP_MASTER)
			if Len(strByRefVal) > 1 then
				call asErrorHTML(99) 'エラー発生
				call csOutputLogTxt(err.number, "Main(filedown.asp) [vb]最新マスタリネーム失敗:" & strByRefVal, "Error","ggf340")
				exit sub
			end if
			'前回マスタ削除("2ZMaster_bak.cab")
			strByRefVal = FSO.comDelete(ReadDirectory & "2" & P_CON_FNAME_BKUP_MASTER)
			if Len(strByRefVal) > 1 then
				call asErrorHTML(99) 'エラー発生
				call csOutputLogTxt(err.number, "Main(filedown.asp) [vb]前回マスタ削除:" & strByRefVal, "Error","ggf340")
				exit sub
			end if
		case 1 '最新EXE
			'前回EXEリネーム("Aspit_bak.cab"⇒"2Aspit_bak.cab")
			strByRefVal = FSO.comRename(ReadDirectory & P_CON_FNAME_BKUP_PROGRAM,ReadDirectory & "2" & P_CON_FNAME_BKUP_PROGRAM)
			'最新EXEリネーム("Aspit.cab"⇒"Aspit_bak.cab")
			strByRefVal = FSO.comRename(ReadDirectory & P_CON_FNAME_PROGRAM,ReadDirectory & P_CON_FNAME_BKUP_PROGRAM)
			'前回EXE削除("2Aspit_bak.cab")
			strByRefVal = FSO.comDelete(ReadDirectory & "2" & P_CON_FNAME_BKUP_PROGRAM)
		end select
		
	end if

	Set FSO = Nothing
	
End Sub
%>

<%
Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/06/26 Rev.9.6.26 新規登録 by M.Iiduka
'************************************************************************
Dim xMsg  'エラーメッセージ
		
	'エラー分別
	select case apintError
	case 3
		xMsg = "サーバーが混雑しています。<br>時間をおいて再度実行してください"
	case else
		xMsg = "ダウンロード処理でエラーが起こりました"
	end select
	
	'HTML作成
%>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">
<head>
<body>

	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center" height="100%">
		<td nowrap align="center" width="100%">
			<font color="red" ><strong><% = xMsg%><strong></font></td></tr>
	</table>

</body>
</html>

<%
End Sub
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
'*  更新履歴　: 2009/06/26 Rev.9.6.26 新規登録 by M.Iiduka
'*  更新履歴　: 2009/11/26 Rev.9.11.26 [廃止]ネットワークドライブ⇒COMオブジェクトへ変更 by M.Iiduka
'************************************************************************
Dim FS               'FileSystemObject
Dim i
Dim xDrive(20)

on error resume next

    GetUnusedDrive = False
    xResultDrive = ""
    Set FS = CreateObject("Scripting.FileSystemObject")
    
	'【ネットワークドライブログ】
	call csOutputLogTxt(err.number, "[ggf340]GetUnusedDrive(filedown.asp) [2]空きドライブ取得開始  Error:" & err.Description, "Debug","networkdrive")
	
    If xChoseDrive <> "" And Len(xChoseDrive) = 2 Then
    
		'指定ドライブを検索
        If Not FS.DriveExists(xChoseDrive) Then

			'【ネットワークドライブログ】
			call csOutputLogTxt(err.number, "[ggf340]GetUnusedDrive(filedown.asp) [3]選択ドライブ  Drive:" & xChoseDrive & "  Error:" & err.Description, "Debug","networkdrive")
	
            xResultDrive = xChoseDrive
            Set FS = Nothing
            GetUnusedDrive = True
            
			'【ネットワークドライブログ】
			call csOutputLogTxt(err.number, "[ggf340]GetUnusedDrive(filedown.asp) [4]空きドライブ取得終了  Error:" & err.Description, "Debug","networkdrive")

            Exit Function
        End If
    End If
    
    xDrive(0) = "Z:"
    xDrive(1) = "Y:"
    xDrive(2) = "X:"
    xDrive(3) = "W:"
    xDrive(4) = "V:"
    xDrive(5) = "U:"
    xDrive(6) = "T:"
    xDrive(7) = "S:"
    xDrive(8) = "R:"
    xDrive(9) = "Q:"
    xDrive(10) = "P:"
    xDrive(11) = "O:"
    xDrive(12) = "N:"
    xDrive(13) = "M:"
    xDrive(14) = "L:"
    xDrive(15) = "K:"
    xDrive(16) = "J:"
    xDrive(17) = "I:"
    xDrive(18) = "H:"
    xDrive(19) = "G:"
    xDrive(20) = "F:"
    
	'【ネットワークドライブログ】
	call csOutputLogTxt(err.number, "[ggf340]GetUnusedDrive(filedown.asp) [2']空きドライブ取得開始2  Error:" & err.Description, "Debug","networkdrive")

    For i = 0 To UBound(xDrive, 1)
        If Not FS.DriveExists(xDrive(i)) Then
        
			'【ネットワークドライブログ】
			call csOutputLogTxt(err.number, "[ggf340]GetUnusedDrive(filedown.asp) [3']選択ドライブ  Drive:" & xDrive(i) & "  Error:" & err.Description, "Debug","networkdrive")

            xResultDrive = xDrive(i)
            Set FS = Nothing
            GetUnusedDrive = True
            
			'【ネットワークドライブログ】
			call csOutputLogTxt(err.number, "[ggf340]GetUnusedDrive(filedown.asp) [4']空きドライブ取得終了2  Error:" & err.Description, "Debug","networkdrive")

            err.clear
            Exit Function
        End If
    Next
    Set FS = Nothing
    
End Function
%>