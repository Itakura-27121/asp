<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : popDownloadHistory.asp
'*  版数　　　　　: 002
'*  機能概要　　　: ダウンロード履歴表示ポップアップウィンドウ
'*  備考　　　　　: 
'*  更新履歴　    : 2009/11/09 Rev 9.11.09 新規作成  by 鈴木 
'*			      : 2014/06/30 Rev 14.6.30 DL履歴は過去２か月分を表示 by 樋野
'************************************************************************


	'定数宣言
	Const P_CON_WIDTH_TABLE  = 650	'履歴明細表示表の横幅
	Const P_CON_WIDTH_DATE   = 22	'項目:日時の横幅(%)
	Const P_CON_WIDTH_OUTKBN = 10	'項目:出力方法の横幅(%)
	Const P_CON_WIDTH_DOWN   = 10	'項目:ダウンロードの横幅(%)
	Const P_CON_RETRY_CNT    = 3	'ネットワークドライブ接続の最大リトライ数
	Const P_CON_RETRY_SEC    = 10	'ネットワークドライブ接続のリトライ数間隔(秒)
	
	'変数宣言
	Dim apintMode			'モード変数(0:初期表時 1:ダウンロード 2:キャンセル)
	Dim apintErrCd			'エラーコード
	Dim apintHistoryCnt		'履歴情報件数
	Dim aparrHistoryTbl()	'履歴情報配列
	Dim apstrDriveName		'ネットワークドライブ名
	Dim apstrCreateDate		'ネットワークドライブ接続日時
	
	Call asMain	
	
Sub asMain

	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'----------------------------------------------
	'　引数取得
	'----------------------------------------------
	apintMode = 0
	If Trim(CStr(Request("hidMode"))) <> "" Then
		apintMode = CInt(Request("hidMode"))
	End If
	
	'----------------------------------------------
	'　DB接続
	'----------------------------------------------
	If cfConnectDatabase() = False Then
		'エラー
		Call csOutputLogTxt(err.number, "asMain(popDownloadHistory.asp):DB接続エラー(" & err.Description & ")", "Error","fmf050")
		apintErrCd = 99
		Call asErr_HTML()
		Exit Sub
	End If
	
	'----------------------------------------------
	'　モード別処理
	'----------------------------------------------
	Select Case apintMode
		Case 0
			'★☆★ 初期表示 ★☆★
			
			'ダウンロード履歴一覧取得
			If Not afSelectDownloadHistoryList() Then
				'エラー
				Call cfCloseDatabase
				Call asErr_HTML()
				Exit Sub
			End If
	
			'HTML作成
			Call asCreate_HTML
			
			
		Case 1
			'★☆★ ダウンロード ★☆★
			
			'ネットワークドライブの接続
			If Not afNetworkDriveConnect() Then
				'エラー
				Call cfCloseDatabase
				Call asErr_HTML()
				Exit Sub
			End If
		
			'ファイルダウンロード
			If Not afDownload(Trim(CStr(Request("hidFilePath")))) Then
				'エラー
				Call afNetworkDriveDisConnect()
				Call cfCloseDatabase
				Call asErr_HTML()
				Exit Sub
			End If
			
			'ネットワークドライブの切断
			Call afNetworkDriveDisConnect()
			
			
		Case 2
			'★☆★ ダウンロード ★☆★
			
			'パターンワークデータを削除
			If Not afDeletePatternWkData() Then
				Call cfCloseDatabase
				Call asErr_HTML()
				Exit Sub
			End If
			
			'メッセージ表示
			apintErrCd = 100
			Call asErr_HTML()
			
			
	End Select
	
	'DBクローズ
	Call cfCloseDatabase
	
End Sub
%>


<%
Function afSelectDownloadHistoryList()
'************************************************************************
'*  関数名		: afSelectDownloadHistoryList() 
'*  版数		: 003
'*  機能概要	: ダウンロード履歴一覧取得
'*  引数		: 無し
'*  戻り値		: True:処理成功 False:処理失敗
'*  備考		:
'*  更新履歴	: 2009/11/09 Ver 001 新規作成  by 鈴木
'*				: 2010/11/11 Ver 002 店舗ユーザの場合、手動DL以外は非表示とするように修正 by 鈴木
'*			    : 2014/06/30 Ver 003 DL履歴は過去２か月分を表示 by 樋野
'************************************************************************
	Dim xSql
	Dim xintComType
	Dim xSysDate
	Dim xSysDate_Before2Month
	
	afSelectDownloadHistoryList = False
	
	'企業区分を取得
'	If Trim(CStr(Session("wk_ComType"))) <> "4" Then
'		xintComType = CInt(Session("wk_ComType"))
'	Else
'		xintComType = 3
'	End If
	xintComType = CInt(Session("wk_ComType"))
	
	'システム日時－２ヶ月を取得
	xSysDate =  Format(now,"yyyy/mm/dd")
	xSysDate_Before2Month = Format(DateAdd("m", -2, xSysDate),"YYYY/MM/DD") & " 00:00:00"
	
	'ﾀﾞｳﾝﾛｰﾄﾞ履歴情報を取得
	xSql = ""
	xSql = xSql & "SELECT 出力日時"
	xSql = xSql & "     , 出力形式"
	xSql = xSql & "     , ﾊﾟﾀｰﾝ名"
	xSql = xSql & "     , 出力ﾌｧｲﾙ名"
	xSql = xSql & "     , 1 AS 実行済みﾌﾗｸﾞ"
	xSql = xSql & "     , 出力指示日時"
	xSql = xSql & "     , '' AS SESSIONID"
	xSql = xSql & "     , '' AS 作成日時"
	xSql = xSql & "  FROM FD_FDB商品情報ﾀﾞｳﾝﾛｰﾄﾞ履歴 WITH(NOLOCK)"
	xSql = xSql & " WHERE 企業区分  =  " & xintComType
	xSql = xSql & "   AND 企業CD    =  " & Session("wk_ComCd")
	xSql = xSql & "   AND 出力日時 >= '" & xSysDate_Before2Month &"'"
	If Trim(CStr(Session("wk_ComType"))) = "4" Then
		'店舗ユーザの場合、手動DLのみ表示
		xSql = xSql & "   AND 出力形式 = 0"
	Else
		'                     定期出力以外の場合、ユーザIDも検索条件に含める
		xSql = xSql & "   AND (   (    出力形式 <> 2"
		xSql = xSql & "            AND ﾕｰｻﾞID   = '" & Session("LogonID") & "'"
		xSql = xSql & "           )"
		xSql = xSql & "        OR 出力形式 = 2"
		xSql = xSql & "       )"
		'本部ユーザの場合、実行前の自動出力も表示
		xSql = xSql & " UNION ALL "
		xSql = xSql & "SELECT '' AS 出力日時"
		xSql = xSql & "     , 出力形式"
		xSql = xSql & "     , ﾊﾟﾀｰﾝ名"
		xSql = xSql & "     , '' AS 出力ﾌｧｲﾙ名"
		xSql = xSql & "     , 0 AS 実行済みﾌﾗｸﾞ"
		xSql = xSql & "     , '' AS 出力指示日時"
		xSql = xSql & "     , SESSIONID"
		xSql = xSql & "     , 作成日時"
		xSql = xSql & "  FROM WM_商品情報出力処理対象 WITH(NOLOCK)"
		xSql = xSql & " WHERE DL者企業区分 =  " & Session("wk_ComType")
		xSql = xSql & "   AND DL者企業CD   =  " & Session("wk_ComCd")
		xSql = xSql & "   AND 出力形式     = 1"
		xSql = xSql & "   AND 作成日時    >= '" & xSysDate_Before2Month & "'"
	End If
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       実行済みﾌﾗｸﾞ"
	xSql = xSql & "     , 出力日時 DESC"
	xSql = xSql & "     , 出力指示日時 DESC"
	Select Case cfMkArraySearchData(xSql, apintHistoryCnt, aparrHistoryTbl, False)
		Case SQL_NG
			'エラー
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "afSelectDownloadHistoryList(popDonwloadHistory.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
			Exit Function
	End Select
	
	'正常終了
	afSelectDownloadHistoryList = True
End Function
%>


<%
Function afDeletePatternWkData()
'************************************************************************
'*  関数名　　: afDeletePatternWkData() 
'*  版数　　　: 001
'*  機能概要　: WM_商品情報出力処理対象から指定ﾃﾞｰﾀを削除
'*  引数　　　: 無し
'*  戻り値　　: True:処理成功 False:処理失敗
'*  備考　　　:
'*  更新履歴　: 2009/11/09 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xSql
	Dim xintComType
	
	afDeletePatternWkData = False
	
	xSql = ""
	xSql = xSql & "DELETE "
	xSql = xSql & "  FROM WM_商品情報出力処理対象"
	xSql = xSql & " WHERE SESSIONID = '" & Request("hidSessionId") & "'"
	xSql = xSql & "   AND 作成日時  = '" & Request("hidCreateDate") & "'"
	'SQL実行
	objConn.EXECUTE xSql
	If err <> 0 Then
		'エラー
	    apintErrCd = 99
		Call csOutputLogTxt(err.number, "afDeletePatternWkData(popDownloadHistory.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
		Exit Function
	End If
	
	'正常終了
	afDeletePatternWkData = True
End Function
%>


<%
Sub asCreate_HTML()
'************************************************************************
'*  関数名　　: asCreate_HTML() 
'*  版数　　　: 002
'*  機能概要　: 画面表示
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/11/09 Ver 001 新規作成  by 鈴木
'*			  : 2014/06/30 Ver 002 DL履歴は過去２か月分を表示 by 樋野
'************************************************************************
	Dim xIdx
	Dim xstrBgColor
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta HTTP-EQUIV="PRAGMA" Content="NO-CACHE">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
<base target="_top">
<title>ダウンロード履歴</title>
</head>
<script language="JavaScript">
<!--

function winClose()
{
	top.window.close();
}

//DLボタン押下時処理
function asOnClickDownload(vstrFilePath)
{
	//押下ファイルパスを保存してフォームを実行
	document.frmDonwload.hidFilePath.value = vstrFilePath
	document.frmDonwload.submit();
}

//解除ボタン押下時処理
function asOnClickCancel(vstrSessionId, vstrCreateDate)
{
	//押下パターンワークデータのキーを保存してフォームを実行
	document.frmCancel.hidSessionId.value  = vstrSessionId
	document.frmCancel.hidCreateDate.value = vstrCreateDate
	document.frmCancel.submit();
}

//-->
</script>
<body style="text-align:center;">
<div id="divAll" style="width:<%= P_CON_WIDTH_TABLE%>px; height:100%; overflow-y:hidden; overflow-x:auto;">
	<table align="center" width="<%= (P_CON_WIDTH_TABLE - 15)%>px" height="100%" border="0" cellspacing="0" cellpadding="0">
	<%'******** ヘッダ ********%>
	<tr height="23px">
		<td>
			<div id="divTop" style="width:<%= (P_CON_WIDTH_TABLE - 35)%>px; height:100%;">
				<table align="left" width="100%" border="1" cellspacing="1" cellpadding="1" bordercolor="black">
				<div align="right">※過去２ヶ月分のみ表示<br></div>
				<tr>
					<td nowrap colspan="4" align="center" class="tdHead">
						<font class="font01">ダウンロード履歴</font>
					</td>
				</tr>
				<tr>
					<td nowrap align="center" class="tdHead" width="<%= P_CON_WIDTH_DATE%>%"><font color="white">日時</font></td>
					<td nowrap align="center" class="tdHead" width="<%= P_CON_WIDTH_OUTKBN%>%"><font color="white">出力方法</font></td>
					<td nowrap align="center" class="tdHead" width="*"><font color="white">パターン名</font></td>
					<td nowrap align="center" class="tdHead" width="<%= P_CON_WIDTH_DOWN%>%"><font color="white">ﾀﾞｳﾝﾛｰﾄﾞ</font></td>
				</tr>
				</table>
			</div>
		</td>
	</tr>
	<%'******** 明細部 ********%>
	<tr>
		<td>
			<div id="divBottom" style="width:100%; height:100%; overflow:auto; overflow-x:hidden;">
				<table width="<%= (P_CON_WIDTH_TABLE - 35)%>px" cellspacing="1" cellpadding="1" border="1" bordercolor="black">
				<%If apintHistoryCnt > 0 Then%>
				<%For xIdx = 0 To apintHistoryCnt - 1%>
				<%
				'未実行の自動DLﾊﾟﾀｰﾝは背景色を変更する
				xstrBgColor = ""
				If Trim(CStr(aparrHistoryTbl(4, xIdx))) = "0" Then
					xstrBgColor = "bgcolor=""gainsboro"""
				End If
				%>
				<tr height="27px">
					<%'日時%>
					<td nowrap align="left" width="<%= P_CON_WIDTH_DATE%>%" <%= xstrBgColor%>>
						<%= aparrHistoryTbl(0, xIdx)%>&nbsp;
					</td>
					<%'出力方法%>
					<td nowrap align="left" width="<%= P_CON_WIDTH_OUTKBN%>%" <%= xstrBgColor%>>
						<%
						Select Case Trim(CStr(aparrHistoryTbl(1, xIdx)))
							Case "0"
								Response.Write("手動")
							Case "1"
								Response.Write("自動")
							Case "2"
								Response.Write("定期")
						End Select
						%>&nbsp;
					</td>
					<%'パターン名%>
					<td align="left" width="*" style="word-break:break-all;" <%= xstrBgColor%>>
						<%= aparrHistoryTbl(2, xIdx)%>&nbsp;
					</td>
					<%'解除・ダウンロード%>
					<td nowrap align="left" width="<%= P_CON_WIDTH_DOWN%>%" <%= xstrBgColor%>>
						<%If Trim(CStr(aparrHistoryTbl(4, xIdx))) = "0" Then%>
						<input type="button" value="Cancel" style="width:100%;height:23px;background-color:tomato;color:white;" onclick="asOnClickCancel('<%= Trim(CStr(aparrHistoryTbl(6, xIdx)))%>','<%= Trim(CStr(aparrHistoryTbl(7, xIdx)))%>');">
						<%ElseIf Trim(CStr(aparrHistoryTbl(1, xIdx))) <> "0" Then%>
						<input type="button" value="DL" style="width:100%;height:23px;background-color:tomato;color:white;" onclick="asOnClickDownload('<%= Replace(Trim(CStr(aparrHistoryTbl(3, xIdx))),"\","\\")%>');">
						<%Else%>
						&nbsp;
						<%End If%>
					</td>
				</tr>
				<%Next%>
				<%End If%>
				</table>
			</div>
		</td>
	</tr>
	<tr height="50px">
		<td style="text-align:center; vertical-align:middle;">
			<input type="button" value="閉じる" style="width:120px;height:23px;background-color:tomato;color:white;" onclick="winClose();">
		</td>
	</tr>
	</table>
	<%'******** ダウンロード押下時実行フォーム ********%>
	<form action="popDownloadHistory.asp" method="POST" name="frmDonwload" target="_self">
		<input type="hidden" name="hidMode"       value="1">
		<input type="hidden" name="hidFilePath"   value="">
	</form>
	<%'******** キャンセル押下時実行フォーム ********%>
	<form action="popDownloadHistory.asp" method="POST" name="frmCancel" target="_self">
		<input type="hidden" name="hidMode"       value="2">
		<input type="hidden" name="hidSessionId"  value="">
		<input type="hidden" name="hidCreateDate" value="">
	</form>
</div>
</body>
</html>
<%
End Sub
%>

<%
Sub asErr_HTML()
'************************************************************************
'*  関数名　　: asErr_HTML() 
'*  版数　　　: 001
'*  機能概要　: エラーメッセージ表示用HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/11/09 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xstrMsg	'ﾒｯｾｰｼﾞ

	Select Case apintErrCd
		Case 10
			xstrMsg = "ネットワークドライブの接続に失敗しました。"
		Case 20
			xstrMsg = "ファイルが存在しません。"
		Case 99
			xstrMsg = "データベースエラー(管理者に問い合わせてください)"
		Case 100
			xstrMsg = "自動DLをキャンセルしました。"
	End Select	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
<base target="_top">
<title>ダウンロード履歴</title>
</head>
<script language="JavaScript">
<!--
function winClose()
{
	top.window.close();
}
//-->
</script>
<body>
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
<tr align="center" height="60%">
	<td nowrap align="center">
		<center>
		<font color="red"><strong><%=xstrMsg%></strong></font></center>
	</td>
</tr>
<tr height="*">
	<td style="text-align:center; vertical-align:middle;">
		<input type="button" value="閉じる" style="width:120px;height:23px;background-color:tomato;color:white;" onclick="winClose();">
	</td>
</tr>
</table>
</body>
</html>
<% 
End Sub
%>



<%
Function afNetworkDriveConnect()
'************************************************************************
'*  関数名      : afNetworkDriveConnect()
'*  版数        : 001
'*  機能概要    : ネットワークドライブ接続
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : 2009/11/09 Ver 001 新規作成 By 鈴木
'************************************************************************
	Dim WshNetwork		'ネットワークドライブオブジェクト
	Dim xintRetryCnt	'リトライ回数カウンタ
	Dim xtimeNextRetry	'次回接続実行時間
	Dim xSql			'SQL文
	
On Error Resume Next
	
	afNetworkDriveConnect = False
	
	'ネットワークドライブの作成
	Set WshNetwork = CreateObject("WScript.Network")
	xintRetryCnt   = 0
	xtimeNextRetry = Now()
	Do
		err.clear
		'接続実行時間に達した場合、接続処理実行
		If CDate(xtimeNextRetry) =< CDate(Now()) Then
			Call asGetUnusedDrive(LOAD_DRIVE, apstrDriveName)
			'ネットワークドライブ接続
			WshNetwork.MapNetworkDrive apstrDriveName,LOAD_NETWORKPATH,,LOAD_USER,LOAD_PASSWORD
			If err = 0 Then
				'接続成功
				Exit Do
			Else
				'接続失敗
				If xintRetryCnt >= P_CON_RETRY_CNT Then
					'リトライ最大数に達した場合はエラー
					apintErrCd = 10
					Exit Function
				End If
				'リトライ数カウントアップ
				xintRetryCnt = xintRetryCnt + 1
			End If
			'次回接続実行時間の設定
			xtimeNextRetry = DateAdd("s", P_CON_RETRY_SEC, Now())
		End If
	Loop
	
	'ネットワークドライブ接続時間を保存
	apstrCreateDate = cfSetDatetime()
	
	'ネットワークドライブ接続情報を登録
	xSql = "INSERT INTO WN_ﾈｯﾄﾜｰｸﾄﾞﾗｲﾌﾞ管理 ("
	xSql = xSql & " SESSIONID,作成日時,ﾄﾞﾗｲﾌﾞ,ｻｰﾊﾞｰ名,接続日時,ﾕｰｻﾞID,ProgramID) VALUES ("
	xSql = xSql & "'" & Session.SessionID & "','" & apstrCreateDate & "'"
	xSql = xSql & ",'" & left(apstrDriveName,1) & "','" & WshNetwork.ComputerName & "','" & apstrCreateDate & "'"
	xSql = xSql & ",'" & Session("LogonID") & "','" & SESSION("PROCID") & "')"
	objConn.execute xSql
	
	'正常終了
	afNetworkDriveConnect = True
End Function
%>


<%
Sub afNetworkDriveDisConnect()
'************************************************************************
'*  関数名      : asNetworkDriveDisConnect()
'*  版数        : 001
'*  機能概要    : ネットワークドライブ切断
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : 2009/11/09 Ver 001 新規作成 By 鈴木
'************************************************************************
	Dim WshNetwork		'ネットワークドライブオブジェクト
	Dim xSql			'SQL文
	
On Error Resume Next
	
	Set WshNetwork = CreateObject("WScript.Network")
	
	'ネットワークドライブを削除
	WshNetwork.RemoveNetworkDrive apstrDriveName
	Set WshNetwork = Nothing
	xSql = "UPDATE WN_ﾈｯﾄﾜｰｸﾄﾞﾗｲﾌﾞ管理 SET"
	xSql = xSql & " 切断日時='" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "'"
	xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
	xSql = xSql & " AND 作成日時='" & xstrCreateDate & "'"
	objConn.execute xSql
	
End Sub
%>


<%
Sub asGetUnusedDrive(xChoseDrive,xResultDrive)
'************************************************************************
'*  関数名      : Sub asGetUnusedDrive()
'*  版数        : 001
'*  機能概要    : 空きドライブを取得
'*  引数        : xChoseDrive 初回検索時指定ドライブ("X:")
'*              : xResultDrive 検索結果ドライブ("X:")
'*  戻り値      : True:成功 False:失敗
'*  備考        : xChoseDriveは空文字でも可
'*  更新履歴    : 2009/11/09 Ver 9.11.9 新規作成 by 鈴木
'************************************************************************
	Dim FS				 'FileSystemObject
	Dim i
	
On Error Resume Next
	
	xResultDrive = ""
	Set FS = Server.CreateObject("Scripting.FileSystemObject")
	
	If xChoseDrive <> "" And Len(xChoseDrive) = 2 Then
		'初回検索ドライブの指定がある場合、指定ドライブを検索
		If Not FS.DriveExists(xChoseDrive) Then
			'指定ドライブが空いている場合
			xResultDrive = xChoseDrive
			Set FS = Nothing
			Exit Sub
		End If
	End If
	
	'検索ドライブ名の配列を作成
	Dim xDrive(20)
	xDrive(0)  = "O:"
	xDrive(1)  = "P:"
	xDrive(2)  = "Q:"
	xDrive(3)  = "R:"
	xDrive(4)  = "S:"
	xDrive(5)  = "T:"
	xDrive(6)  = "U:"
	xDrive(7)  = "V:"
	xDrive(8)  = "W:"
	xDrive(9)  = "X:"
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
	
	'検索ドライブの中で空きドライブを順次検索
	For i = 0 To UBound(xDrive)
		If Not FS.DriveExists(xDrive(i)) Then
			xResultDrive = xDrive(i)
			Exit For
		End If
	Next
	Set FS = Nothing
	
End Sub
%>

<%
Function afDownload(vstrFilePath)
'************************************************************************
'*  関数名　　: afDownload() 
'*  機能概要　: 指定ファイルのダウンロードを実行する
'*  引数　　　: vstrFilePath  : ファイル保存フルパス
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/11/09 Ver 001 新規作成 by 鈴木
'************************************************************************
	Dim xobjBASP
	Dim xBuffer
	Dim xstrFilePath
	Dim xstrFileName
	Dim xFSO

On Error Resume Next
	
	afDownload = False
	
	'ファイルパス名の設定
	xstrFilePath = vstrFilePath
	xstrFilePath = Replace(xstrFilePath, "M:", apstrDriveName)
	xstrFileName = Trim(Split(vstrFilePath, "\")(UBound(Split(vstrFilePath, "\"))))
	
	'ファイル存在チェック
	Set xFSO = CreateObject("Scripting.FileSystemObject")
	If Not xFSO.FileExists(xstrFilePath) Then
		apintErrCd = 20
		Exit Function
	End If
	
	'ファイルダウンロード処理
	Response.Expires = 0
	Response.Buffer = True
	Response.Clear
	
	Set xobjBASP = Server.CreateObject("BASP21")
	xBuffer = xobjBASP.BinaryRead(xstrFilePath)
	
	If InStr(Request.ServerVariables("HTTP_USER_AGENT"), " MSIE 5.5;") > 0 Then
		'IE 5.5 の場合の回避策
		Response.ContentType = "application/octet-stream-dummy"
	Else
		'その他のブラウザ
		Response.ContentType = "application/octet-stream"
	End If
	Response.AddHeader "content-disposition", "inline;filename="& xstrFileName
	Response.BinaryWrite xBuffer

	Set xobjBASP = Nothing
	Response.Flush
	
	'正常終了
	afDownload = True
End Function
%>

