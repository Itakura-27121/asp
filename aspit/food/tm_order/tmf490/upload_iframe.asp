<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>

<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../tmf490/const.asp"-->
<!--#INCLUDE FILE="../tmf490/upload_iframe_js.asp"-->
<%
'************************************************************************
'*  ファイル名	: upload_iframe.asp
'*  機能概要	: 
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'*              : Rev 15.4.24  VB実行ファイル先パス変更 by 安田
'*  			: Rev 16.5.23  No.16_007 ホンダ開発(コードチェック対応) by 佐藤
'************************************************************************

	Dim apStrSyoriTime	'実行日時
	Dim apIntSyoriId	'処理ID
	Dim apIntErrCd
	Dim apstrTempPath
	Dim xFileName
	
	'主処理
	Call asMain


Sub asMain
	
	'引継値取得
	Dim xIsUploadMode
	xIsUploadMode = (Trim(request("hidPhase")) <> "0")
	apstrLogName  = "TMF490"
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	
	'--------------------------------------------------
	' 画面表示前処理 ※『送信』押下時処理
	'--------------------------------------------------
	If xIsUploadMode Then
		'現在日時を保存
		apStrSyoriTime = cfSetDatetime()
		
		'ファイルアップロード
		If Not asUploadSyori() Then
			Call cfCloseDatabase
			Call asErrorHtml()
			Exit Sub
		End IF
		
		'L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_業者食材登録
		If afInsULLog() = False Then
		    Call cfCloseDatabase
			Call asErrorHtml()
			Exit Sub
		End If
		
		'ﾊﾞｯﾁ起動
		If Not afExecuteBatch() Then
			Call cfCloseDatabase
			Call asErrorHtml()
			Exit Sub
		End IF
		
	End If
	
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------
	' 画面表示処理
	'--------------------------------------------------
	If xIsUploadMode then	
		'アップロード履歴ファイルへ遷移
		Call asSubmitHtml
	Else
		'初期表示
		Call asSyokiUploadHtml
	End If
	
	
End Sub


Sub asSyokiUploadHtml()
'************************************************************************
'*  関数名      : Sub asInitialize_Default() 
'*  機能概要    : 画面表示制御
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'*  			: Rev 16.5.23  No.16_007 ホンダ開発(コードチェック対応) by 佐藤
'************************************************************************	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta http-equiv="Pragma" content="no-cache">
<meta http-equiv="Cache-Control" content="no-cache">
<meta http-equiv="Expires" content="0">
<%
'CSS読み込み
Call csIncludeCommonCssHtmlHeader()
'Javascript読込
Call asCreateJavascriptHtml_UploadIframe
%>
<link rel="StyleSheet" type="text/css" href="<%= TM_CSS %>">
<link rel="StyleSheet" type="text/css" href="../tmf490/tmf490.css?20130823a">
<title><%= P_CON_TITLE_BROWSER%></title>
</head>
<body>

<form enctype="multipart/form-data" id="idUpLoad" name="frmUpLoad" action="upload_iframe.asp" method="post">
	<input type="hidden" name="hidPhase" id="hidPhase" value="1">
	<input type="hidden" name="hidReloadFlg" id="hidReloadFlg" value="0">
	<table width="90%" align="center">
	<tr>
		<td>
			<table width="100%" align="center">
			<tr>
				<td class="cell_header2 cell_center" style="width:120px;">
					送信ファイル
				</td>
				<td class="cell_field cell_left">
					<input type="file" name="uploadFile1" id="uploadFile1" style="width:340px; background-color:white;" onKeyPress="return submitStop(event);">
				</td>
			</tr>
			</table>
		</td>
	</tr>
	<tr>
		<td>
			<table align="right">
				<tr>
					<td style="height:35px; text-align:right; vertical-align:bottom;">
						<img src="<%= G_CON_IMG_BTN_SUB_TRANSMIT %>" class="divLinkClass" id="btnSendData" alt="送信" onclick="asChkTemp()">
					</td>
					<td width="20px;">&nbsp;</td>
					<td style="height:35px; text-align:right; vertical-align:bottom;">
						<img src="<%= G_CON_IMG_BTN_SUB_RESET %>" class="divLinkClass" id="btnReset" alt="入力リセット" onclick="reset()">
					</td>
				</tr>
			</table>
		</td>
	</tr>
	</table>
</form>

</body>
</html>
<%
End Sub


Function afInsULLog
'************************************************************************
'*	ファイル名	: function afInsULLog
'*	版数		: 001
'*	機能概要	: L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_企業食材登録
'*	備考		:
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xCnt

On Error Resume Next
	
	afInsULLog = False
	apstrLogName = "tmf490"
	
	'SQL文生成
	Set xParameterList = New ParameterList	
	xSql = ""
	xSql = xSql & "INSERT INTO L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_業者食材 "
	xSql = xSql & "( 実行日時"
	xSql = xSql & ", 実行ﾕｰｻﾞID"
	xSql = xSql & ", 仕入先CD"
	xSql = xSql & ", 処理ｽﾃｰﾀｽ"
	xSql = xSql & ", 処理対象ﾌｧｲﾙ名"
	xSql = xSql & ")"
	xSql = xSql & " VALUES "
	xSql = xSql & "( ?"
	Call xParameterList.AddVarchar(apStrSyoriTime, 19)
	xSql = xSql & ", ?"
	If Session("ComType") = 1 Then
		Call xParameterList.AddVarchar("ASPIT", 8)
	Else
		Call xParameterList.AddVarchar(CStr(Session("LogonID")), 8)
	End If
	xSql = xSql & ", ?"
	Call xParameterList.AddNumeric(CStr(Session("wk_ComCD")), 8, 0)
	xSql = xSql & ", ?"
	Call xParameterList.AddNumeric(0, 3, 0)
	xSql = xSql & ", ?"
	Call xParameterList.AddVarchar(CStr(xFileName), 200)	
	xSql = xSql & ")"
	'SQL実行
	If xSql <> "" Then
		If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afInsULLog(upload_iframe.asp):insert", apstrLogName, apblnConst_DebugMode)) Then
			Set xParameterList = Nothing
			Exit Function
		End If
	End If
	
	'オートインクリメントで割り振られたIDを確認
	xSql = ""
	Set xParameterList = Nothing
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & " SELECT @@IDENTITY FROM L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_業者食材 "
	'SQL実行
	Select Case cfGetSearchData_Param(xSql, Nothing,apIntSyoriId,"afInsULLog(upload_iframe.asp):select", apstrLogName, apblnConst_DebugMode)
		Case SQL_NG
			apIntErrCd = 99
			Set xParameterList = Nothing
			Exit function
		Case SQL_DATA_NONE
			apIntErrCd = 99
			Set xParameterList = Nothing
			Exit function
	End Select
	Set xParameterList = Nothing
	
	'正常終了
	afInsULLog = True
	
End Function


Function asUploadSyori
'************************************************************************
'*	ファイル名	: Sub asUploadSyori
'*	版数		: 001
'*	機能概要	: アップロード処理
'*	備考		:
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'************************************************************************
    asUploadSyori = False
    
	'■変数宣言
	Dim objFso
	Dim objBASP
	Dim xTmpDate
	Dim xFolderName
	'Dim apstrTempPath
	Dim xBinaryData
	Dim xWriteLengh
	Dim xShoriId
	Dim xExe
	Dim xWshShell
	
	xTmpDate = cfSetDatetime()
	xFolderName = "apcsv"
	xFolderName = xFolderName & RIGHT("00000000" & cstr(session("wk_comcd")),8)
	xFolderName = xFolderName & RIGHT("0000" & cstr(session("wk_brccd")),4)
	xFolderName = xFolderName & Left(xTmpDate,4) & Mid(xTmpDate,6,2) & Mid(xTmpDate,9,2) & Mid(xTmpDate,12,2) & Mid(xTmpDate,15,2) & right(xTmpDate,2)
	apstrTempPath = Server.MapPath(LOAD_MAPPATH) & "\Tmpfile\" & xFolderName & "\"
	
On Error Resume Next
	'****************
	' ﾌｧｲﾙのｱｯﾌﾟﾛｰﾄﾞ
	'****************
	Set objFso = Server.CreateObject("Scripting.FileSystemObject")
	'保存先フォルダ作成
	If Not(objFso.FolderExists(apstrTempPath)) Then
		objFso.CreateFolder(apstrTempPath)
	End If
	Set objFso = Nothing
	
	'ファイル名取得
	xBinaryData = Request.BinaryRead(Request.TotalBytes)
	Set objBASP = Server.CreateObject("BASP21")
	xFileName = objBASP.FormFileName(xBinaryData,"uploadFile1")
	If xFileName <> "" Then
		If InstrRev(xFileName, "\") <> 0 Then
			If xFileName <> Mid(xFileName, InstrRev(xFileName, "\")) Then
				xFileName = Mid(xFileName, InstrRev(xFileName, "\") + 1)
			End If
		End If
		'エラー検出
		If err <> 0 Then
			Set objBASP = Nothing
			Call csOutputLogTxt(Err.Number, "asUploadSyori(upload_iframe.asp):ファイルアップロードに失敗:" & Err.Description, "Error", "Test_UploadLogic")
			Response.End
		Else
			xWriteLengh = objBASP.FormSaveAs(xBinaryData, "uploadFile1", apstrTempPath & xFileName)
		End If
	Else
	    Set objBASP = Nothing
		Call csOutputLogTxt(err.number, "asUploadSyori(upload_iframe.asp):ファイルアップロードに失敗:" & err.Description, "Error",apstrLogName)
		Exit Function
	End If
	Set objBASP = Nothing

	'エラー検出
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "asUploadSyori(upload_iframe.asp):ファイルアップロードに失敗:" & err.Description, "Error",apstrLogName)
		Exit Function
	End If
    
    '正常終了
	asUploadSyori = True
On Error GoTo 0	
    
End Function


Sub asSubmitHtml()
'************************************************************************
'*  関数名　　: asSubmitHtml 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ文作成
'*  引数　　　: apstrMsg:ﾒｯｾｰｼﾞ文
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'************************************************************************
	'Javascript読込
	Call asCreateJavascriptHtml_UploadIframe
%>
<form id="idUpLoadProgress" name="frmUpLoadProgress" action="meisai_ajax_search.asp" method="post" target="_self">
	<input type="hidden" name="hidPhase"     id="hidPhase"     		value="1">
	<input type="hidden" name="hidLogName"   id="hidAttacheLogName" value="<%=apstrLogName%>">
	<input type="hidden" name="hidSyoriMode" id="hidSyoriMode" 		value="1">
	<input type="hidden" name="intSyoriId"   id="intSyoriId"   		value="<%=apIntSyoriId%>">
	<input type="hidden" name="strSyoriTime" id="strSyoriTime" 		value="<%=apStrSyoriTime%>">
<script Language="JavaScript">
<!--
    asIframeUploadHistory();
-->
</script>
</form>
<%
End Sub



Function afExecuteBatch()
'************************************************************************
'*	関数名			: Function afExecuteBatch
'*	機能概要		: バッチ処理を実行する
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴        : Rev 13.12.26 新規作成 by 原田
'*                  : Rev 15.4.24  VB実行ファイル先パス変更 by 安田
'************************************************************************
 
	Dim xWshShell
	Dim xExe
	
On Error Resume Next

	afExecuteBatch = False

	'--------------------------------------------------
	' バッチ処理EXEを実行
	'   引数１．指定ﾌｧｲﾙﾊﾟｽ
	'   引数２．処理ID
	'   引数３．ﾕｰｻﾞID
	'   引数４．企業CD
	'--------------------------------------------------
	xExe = ""
	xExe = xExe & SERVER_EXEPATH & "BATCH\TMP530\TMP530.exe"

	xExe = xExe & " """ & apstrTempPath & "\" & xFileName & """"
	xExe = xExe & " """ & apIntSyoriId & """"
	xExe = xExe & " """ & CStr(Session("LogonID")) & """"
    xExe = xExe & " """ & aplngLogonShiiresakiCd & """"


	'EXE実行
	Set xWshShell = Server.CreateObject("WScript.Shell")
	xWshShell.Run xExe
	Set xWshShell = Nothing
	If err <> 0 Then
		apstrMessage = MSG_ERR001
		apstrDetail = "afExecuteBatch(upload.asp):" & err.Description
		Call csOutputLogTxt(err.number, "afExecuteBatch(upload_iframe.asp):バッチ起動に失敗:" & apstrDetail, "Error",apstrLogName)
		Exit Function
	End If
	
	'正常終了
	afExecuteBatch = True
	
End Function


Sub asErrorHtml()
'************************************************************************
'*  関数名      : Sub asErrorHtml() 
'*  機能概要    : エラーメッセージ表示
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'************************************************************************	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta http-equiv="Pragma" content="no-cache">
<meta http-equiv="Cache-Control" content="no-cache">
<meta http-equiv="Expires" content="0">
<%
'CSS読み込み
Call csIncludeCommonCssHtmlHeader()
'Javascript読込
Call asCreateJavascriptHtml_UploadIframe
%>
<link rel="StyleSheet" type="text/css" href="<%= TA_CSS%>">
<link rel="StyleSheet" type="text/css" href="tmf490.css?20130531a">
<title><%= P_CON_TITLE_BROWSER%></title>
</head>
<body>

<table width="100%" height="70%">
<tr>
	<td class="forMessage cell_center">
		<%= MSG_ERR040%>
	</td>
</tr>
</table>

</body>
</html>
<%
End Sub
%>