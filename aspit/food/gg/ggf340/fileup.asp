<%@ Language=VBScript %>
<% Option Explicit %>
<% Response.Buffer = True%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : fileup.asp
'*  版数　　　　　: 002
'*  機能概要　　　: ﾌｧｲﾙのｱｯﾌﾟﾛｰﾄﾞ
'*  備考　　　　　:
'*  更新履歴　　　: 2009/06/26 Rev.9.6.26  新規登録 by M.Iiduka
'*          　　　: 2010/02/10 Rev.10.2.10 バッチを即時起動するように変更 by 鈴木
'************************************************************************
	'変数宣言
	Dim apstrFolderNm	'ﾌｧｲﾙ出力ﾌｫﾙﾀﾞ
	Dim apstrFileNm		'出力ﾌｧｲﾙ名
	
	'ｸｯｷｰ処理
	Call csSetCookie
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">
<script language="JavaScript">
<!--
	history.forward();		//ブラウザの戻るボタンを無効化
//-->
</script>
</head>
<%
	'主処理
	Call asMain
%>

<%
Sub asMain()
'************************************************************************
'*  ファイル名　  : asMain
'*  版数　　　　　: 002
'*  機能概要　　　: ﾒｲﾝ処理
'*  備考　　　　　:
'*  更新履歴　　　: 2009/06/26 Rev.9.6.26 新規登録 by M.Iiduka
'*          　　　: 2010/02/10 Rev.10.2.10 バッチ起動処理の追加 by 鈴木
'************************************************************************
	Dim xMsg
	Dim xOnload

On Error Resume Next
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'送信画面で指定されたﾌｧｲﾙを生成
	If Not afOutputSendFile() Then
		Call asMsgHTML(99)
		Exit Sub
	End If
	
	'バッチ起動の実行
	If Not afStartBatchExe() Then
		Call asMsgHTML(99)
		Exit Sub
	End If
	
	'ﾒｯｾｰｼﾞ画面表示
	Call asMsgHTML(0)
		
End Sub
%>


<%
Function afOutputSendFile()
'************************************************************************
'*  関数名　　: Function afOutputSendFile()
'*  版数　　　: 001
'*  機能概要　: 送信ﾌｧｲﾙの出力を行う
'*  引数　　　: 無し
'*  戻り値　　: True:成功  False:失敗
'*  備考　　　:
'*  更新履歴　: 2010/02/10 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xstrTemp1
	Dim xstrTemp2
	Dim xobjBasp	'BASPｵﾌﾞｼﾞｪｸﾄ
	Dim xobjFso		'ﾌｧｲﾙｼｽﾃﾑｵﾌﾞｼﾞｪｸﾄ
	Dim xBarry		'送信画面のﾌｫｰﾑ内容
	
	afOutputSendFile = False
	
On Error Resume Next
	
	xstrTemp1 = cfSetDatetime()
	xstrTemp2 = Left(xstrTemp1,4) & Mid(xstrTemp1,6,2) & Mid(xstrTemp1,9,2) & Mid(xstrTemp1,12,2) & Mid(xstrTemp1,15,2) & Right(xstrTemp1,2)
	'出力ﾌｫﾙﾀﾞ名の設定
	apstrFolderNm = ""
	apstrFolderNm = apstrFolderNm & Server.MapPath(LOAD_MAPPATH)
	apstrFolderNm = apstrFolderNm & "\Tmpfile\apzaiko"
	apstrFolderNm = apstrFolderNm & Right("00000000" & CStr(Session("wk_ComCd")), 8)  
	apstrFolderNm = apstrFolderNm & Right("0000" & CStr(Session("wk_BrcCd")), 4)
	apstrFolderNm = apstrFolderNm & xstrTemp2
	apstrFolderNm = apstrFolderNm & Session("ComType")
	apstrFolderNm = apstrFolderNm & ASPIT_TYPE
	'出力ﾌｧｲﾙ名の設定
	apstrFileNm = apstrFileNm & "zaikodata" & xstrTemp2 & ".cab"
	
	'ｵﾌﾞｼﾞｪｸﾄ取得
	Set xobjFso = Server.CreateObject("Scripting.FileSystemObject")
	Set xobjBasp = Server.CreateObject("BASP21")
	
    '配置先ﾌｫﾙﾀﾞの作成
    If xobjFso.FolderExists(apstrFolderNm) = False Then
        xobjFso.CreateFolder(apstrFolderNm)
    End If
	
	'ﾌｧｲﾙ出力処理を実行
	xBarry = Request.BinaryRead(Request.TotalBytes)
	If xobjBasp.FormSaveAs(xBarry, "uploadFile1", apstrFolderNm & "\" & apstrFileNm) < 0 Then
		'ﾌｧｲﾙ出力ｴﾗｰ
		Call csOutputLogTxt(err.number, "afOutputSendFile(fileup.asp):ﾌｧｲﾙ出力ｴﾗｰ(" & err.Description & ")", "Error","ggf340")
		Set xobjFso = Nothing
		Set xobjBasp = Nothing
		Exit Function
	End If
	
	'ｵﾌﾞｼﾞｪｸﾄの解放
	Set xobjFso = Nothing
	Set xobjBasp = Nothing
	
	'正常終了
	afOutputSendFile = True
End Function
%>


<%
Function afStartBatchExe()
'************************************************************************
'*  関数名　　: Function afStartBatchExe()
'*  版数　　　: 001
'*  機能概要　: 送信データ取込用のバッチを起動する
'*  引数　　　: 無し
'*  戻り値　　: True:成功  False:失敗
'*  備考　　　:
'*  更新履歴　: 2010/02/10 Ver 001 版数を001とする by 鈴木
'*          　: 2010/06/22 Rev 10.6.22 メール送信先変更対応 by 田坂
'*          　: 2011/07/06 Rev 11.7.6  ｾｯｼｮﾝIDを引数に追加　by　高木
'************************************************************************
	Dim xobjWsh
	Dim xstrCmd
	afStartBatchExe = False
	
On Error Resume Next
	
	'コマンド文字列の生成
	xstrCmd = ""
	xstrCmd = xstrCmd & "ggp330.exe"
	xstrCmd = xstrCmd & " " & Session("wk_ComCd")
	xstrCmd = xstrCmd & "," & Session("wk_BrcCd")
	xstrCmd = xstrCmd & "," & apstrFolderNm & "\" & apstrFileNm
	xstrCmd = xstrCmd & "," & ASPIT_TYPE
	xstrCmd = xstrCmd & "," & Session("LogonID")
	xstrCmd = xstrCmd & "," & session.SessionID
	
	'コマンド実行
	Set xobjWsh = Server.CreateObject("WScript.Shell")
	xobjWsh.Run SERVER_EXEPATH & xstrCmd
	Set xobjWsh=Nothing
	
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afStartBatchExe(fileup.asp):ﾊﾞｯﾁ起動ｴﾗｰ(" & err.Description & ")", "Error","ggf340")
		Exit Function
	End If
	
	'正常終了
	afStartBatchExe = True
End Function
%>


<%
Sub asMsgHTML(vMsgCd)
'************************************************************************
'*  関数名　　: Sub asMsgHTML()
'*  版数　　　: 001
'*  機能概要　: メッセージ表示画面の出力
'*  引数　　　: vMsgCd:メッセージコード
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/02/10 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xMsg
	
	'表示ﾒｯｾｰｼﾞ設定
	Select Case vMsgCd
		Case 0
			xMsg="正常に送信されました<br><br>注)&nbsp;在庫データの反映にはサーバーの混雑状況により多少時間がかかる場合があります<br>帳票等でデータが反映されていない場合はしばらくしてから再度確認してください"
		Case Else
			xMsg="送信に失敗しました"
	End Select
	
	'HTML出力
%>
<%If vMsgCd = 0 Then%>
<body onload="csSetCookie('', '<%= Format(Now,"yyyymmdd")%><%= Format(now,"hhnnss")%>')">
<%Else%>
<body>
<%End If%>
<table border="0" cellspacing="0" cellpadding="0" align="center" width="100%" height="100%">
<tr>
	<td align="center" valign="center">
		<font color="red"><strong><%=xMsg%></strong></font>
	</td>
</tr>
</table>
</body>
</html>
<%
End Sub
%>