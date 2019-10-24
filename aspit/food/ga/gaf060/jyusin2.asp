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
'*  更新履歴　　　: 2001/08/10 Ver 1.0.0 版数を001とする  by 志藤
'*  　　　　　　　: 2004/12/02 Ver 4.12.2 システム管理者はDL世代管理しない  by toho大森
'*  更新履歴　　　: 2006/04/13 Rev 6.4.13 新規作成(移植) by 山村
'*  更新履歴　    : 2009/11/26 Rev.9.11.26 ネットワークドライブログ追加 by M.Iiduka
'*                : 2010/05/21 Rev 10.5.21 2003サーバ移行対応 by M.Iiduka
'************************************************************************
%>
<%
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
'*  更新履歴　: 2001/08/10 Ver 1.0.0 版数を001とする  by 志藤
'*  更新履歴　: 2009/11/26 Rev.9.11.26 ネットワークドライブログ追加 by M.Iiduka
'*            : 2010/05/21 Rev 10.5.21 2003サーバ移行対応 by M.Iiduka
'************************************************************************
Dim ReadDirectory	'読み込みファイル格納ディレクトリ
Dim FileNm			'ダウンロード対象ファイル名
Dim objBASP
Dim Buffer
Dim FSO				'FileSystemObject
Dim xSql
	
On Error Resume Next
	
	'読み込みファイルがあるディレクトリの指定
	ReadDirectory = Request("TargetDir")
	
	select case cint(Request("hidFileNo"))
	case 0
		FileNm = "Master.cab"
	case 1
		FileNm = "Aspit.cab"
	case 2
		FileNm = "Master_bak.cab"
	case 3
		FileNm = "Aspit_bak.cab"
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
	IF ERR.NUMBER <> 0 THEN
		call asErrorHTML(9)
		EXIT SUB
	END IF
	
	'システム管理者の場合、世代管理しない
	if Session("ComType") <> 1 then
		'最新をダウンロードしたときのみファイルの世代管理
		Set FSO = CreateObject("Scripting.FileSystemObject")
		if FileNm = "Master.cab" then
			FSO.deleteFile ReadDirectory & "Master_bak.cab"
			FSO.copyFile ReadDirectory & "Master.cab",ReadDirectory & "Master_bak.cab" 
			FSO.deleteFile ReadDirectory & "Master.cab"
		end if
		if FileNm = "Aspit.cab" then
			FSO.deleteFile ReadDirectory & "Aspit_bak.cab"
			FSO.copyFile ReadDirectory & "Aspit.cab",ReadDirectory & "Aspit_bak.cab" 
			FSO.deleteFile ReadDirectory & "Aspit.cab"
		end if
		Set FSO = Nothing
	end if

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
'*  更新履歴　: 2001/07/25 Ver 001 版数を001とする  by 志藤
'*  更新履歴　: 2006/04/13 Ver 001 全面改版  by 山村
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
'*  更新履歴　: 2009/11/26 Rev.9.11.26 ネットワークドライブログ追加 by M.Iiduka
'************************************************************************
Dim FS               'FileSystemObject
Dim i
Dim xDrive(20)

on error resume next

    GetUnusedDrive = False
    xResultDrive = ""
    Set FS = CreateObject("Scripting.FileSystemObject")

	'【ネットワークドライブログ】
	call csOutputLogTxt(err.number, "[gaf060]GetUnusedDrive(jyusin2.asp) [2]空きドライブ取得開始  Error:" & err.Description, "Debug","networkdrive")

    If xChoseDrive <> "" And Len(xChoseDrive) = 2 Then
    
		'【ネットワークドライブログ】
		call csOutputLogTxt(err.number, "[gaf060]GetUnusedDrive(jyusin2.asp) [3]選択ドライブ  Drive:" & xChoseDrive & "  Error:" & err.Description, "Debug","networkdrive")

		'指定ドライブを検索
        If Not FS.DriveExists(xChoseDrive) Then
            xResultDrive = xChoseDrive
            Set FS = Nothing
            GetUnusedDrive = True
            
			'【ネットワークドライブログ】
			call csOutputLogTxt(err.number, "[gaf060]GetUnusedDrive(jyusin2.asp) [4]空きドライブ取得終了  Error:" & err.Description, "Debug","networkdrive")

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
	call csOutputLogTxt(err.number, "[gaf060]GetUnusedDrive(jyusin2.asp) [2']空きドライブ取得開始2  Error:" & err.Description, "Debug","networkdrive")

    For i = 0 To UBound(xDrive, 1)
        If Not FS.DriveExists(xDrive(i)) Then
        
 			'【ネットワークドライブログ】
			call csOutputLogTxt(err.number, "[gaf060]GetUnusedDrive(jyusin2.asp) [3']選択ドライブ  Drive:" & xDrive(i) & "  Error:" & err.Description, "Debug","networkdrive")

            xResultDrive = xDrive(i)
            Set FS = Nothing
            GetUnusedDrive = True
            
			'【ネットワークドライブログ】
			call csOutputLogTxt(err.number, "[gaf060]GetUnusedDrive(jyusin2.asp) [4']空きドライブ取得終了2  Error:" & err.Description, "Debug","networkdrive")

            err.clear
            Exit Function
        End If
    Next
    Set FS = Nothing
    
End Function
%>