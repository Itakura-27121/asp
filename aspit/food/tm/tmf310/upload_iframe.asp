<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>

<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../tmf310/const.asp"-->
<!--#INCLUDE FILE="../tmf310/upload_iframe_js.asp"-->
<%
'************************************************************************
'*  ファイル名  : upload_iframe.asp
'*  機能概要    : 
'*  備考        : 
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*              : Rev 16.2.25  No.15_082 新レシピアップロード食材コード括弧付対応（個別フォルダ対応） by 高木
'*              : Rev 22.1.20  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
	Dim apstrLogName	'ログ出力用名称
	Dim apStrSyoriTime	'実行日時
	Dim apIntSyoriId	'L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_ﾚｼﾋﾟ 処理ID
	Dim apIntErrCd
	Dim apstrFileName
	Dim apstrTempPath
	
	'主処理
	Call asMain


Sub asMain
	
	'引継値取得
	Dim xIsUploadMode
	xIsUploadMode = (Trim(request("hidPhase")) <> "0")
	apstrLogName  = cfRequestToCStr("hidLogName")
	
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
		
		'L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_ﾚｼﾋﾟ登録
		If afInsRecipeULLog() = False Then
			Call asErrorHtml()
			Exit Sub
		End If
		
		'ﾊﾞｯﾁ起動
		Call afExecuteBatch
		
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
'*  関数名      : Sub asSyokiUploadHtml()
'*  機能概要    : 画面表示制御
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*              : Rev 22.1.20  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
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
<link rel="StyleSheet" type="text/css" href="tmf310.css?Rev=22.1.20">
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
			<colgroup>
				<col width="120px">
				<col width="*">
			</colgroup>
			<tr>
				<td class="upload_header cell_center">
					送信ファイル
				</td>
				<td class="cell_field cell_left">
					<input type="file" name="uploadFile1" id="uploadFile1" style="width:300px;" onKeyPress="return submitStop(event);">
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


Function afInsRecipeULLog
'************************************************************************
'*	ファイル名	: function afInsRecipeULLog
'*	版数		: 001
'*	機能概要	: L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_ﾚｼﾋﾟ 登録
'*	備考		:
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xCnt
	Dim xUser

On Error Resume Next
	
	afInsRecipeULLog = False
	
	'SQL文生成
	Set xParameterList = New ParameterList	
	xSql = ""
	xSql = xSql & "INSERT INTO L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_ﾚｼﾋﾟ "
	xSql = xSql & "( 実行日時"
	xSql = xSql & ", 企業CD"
	xSql = xSql & ", ﾕｰｻﾞID"
	xSql = xSql & ", 送信ﾌｧｲﾙ名"
	xSql = xSql & ", 処理ｽﾃｰﾀｽ"
	xSql = xSql & ")"
	xSql = xSql & " VALUES "
	xSql = xSql & "( ?"
	Call xParameterList.AddVarchar(apStrSyoriTime, 19)
	xSql = xSql & ", ?"
	Call xParameterList.AddNumeric(CStr(Session("wk_ComCD")), 8, 0)
	xSql = xSql & ", ?"
	If Session("ComType") = 1 Then
		Call xParameterList.AddVarchar("ASPIT", 8)
	Else
		Call xParameterList.AddVarchar(CStr(Session("LogonID")), 8)
	End If
	xSql = xSql & ", ?"
	Call xParameterList.AddVarchar(CStr(apstrFileName), 200)
	xSql = xSql & ", ?"
	Call xParameterList.AddNumeric(0, 3, 0)	
	xSql = xSql & ")"
	'SQL実行
	If xSql <> "" Then
		If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afInsRecipeULLog(upload_iframe.asp):insert", apstrLogName, apblnConst_DebugMode)) Then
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
	xSql = xSql & " SELECT @@IDENTITY FROM L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_ﾚｼﾋﾟ "
	'SQL実行
	Select Case cfGetSearchData_Param(xSql, Nothing,apIntSyoriId,"afInsRecipeULLog(upload_iframe.asp):select", apstrLogName, apblnConst_DebugMode)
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
	afInsRecipeULLog = True
	
End Function


Function asUploadSyori
'************************************************************************
'*	ファイル名	: Sub asUploadSyori
'*	版数		: 001
'*	機能概要	: アップロード処理
'*	備考		:
'*  更新履歴　　: Rev 12.10.22  新規作成 by tamura
'************************************************************************
	Dim objNTFile
	Dim objfs
	Dim strFromPath1
	Dim strToPath1
	Dim afFileDateNm
	Dim bary
	Dim rc
	Dim cFso
	Dim xFolderNm
	Dim xFileSize

	asUploadSyori = False
		
	xFolderNm   = cfSetDatetime()
	afFileDateNm = Left(xFolderNm,4) & Mid(xFolderNm,6,2) & Mid(xFolderNm,9,2) & Mid(xFolderNm,12,2) & Mid(xFolderNm,15,2) & Right(xFolderNm,2)

	xFolderNm = Right("00000000" & CStr(session("wk_comcd")),8)
	xFolderNm = xFolderNm & Right("0000" & CStr(session("wk_brccd")),4) & afFileDateNm & Session("ComType") & ASPIT_TYPE
	xFolderNm = "apcsv" & xFolderNm

	'****************
	' ﾌｧｲﾙのｱｯﾌﾟﾛｰﾄﾞ
	'****************
	Set cFso  = Server.CreateObject("Scripting.FileSystemObject")
	apstrTempPath = Server.MapPath(LOAD_MAPPATH) & "\Tmpfile\" & xFolderNm
	'保存先フォルダ作成
	If cFso.FolderExists(apstrTempPath) = False Then
		cFso.CreateFolder(apstrTempPath)
	End If
	
	bary = Request.BinaryRead(Request.TotalBytes)
	Set objNTFile = Server.CreateObject("BASP21")
	'ファイルサイズチェック
	xFileSize = objNTFile.FormFileSize(bary,"uploadFile1")
	If xFileSize = 0 Then
		Call csOutputLogTxt(err.number, "asUploadSyori(upload_iframe.asp):ファイルアップロードに失敗:空ファイル", "Error",apstrLogName)
		Set objNTFile = Nothing
		Exit Function
	End If
	'ファイル名取得
	apstrFileName = objNTFile.FormFileName(bary,"uploadFile1")
	If apstrFileName <> "" Then
		If InstrRev(apstrFileName, "\") <> 0 Then
			If apstrFileName <> Mid(apstrFileName, InstrRev(apstrFileName, "\")) Then
				apstrFileName = Mid(apstrFileName, InstrRev(apstrFileName, "\") + 1)
			End If
		End If
		'エラー検出
		If err <> 0 Then
			Call csOutputLogTxt(err.number, "asUploadSyori(upload_iframe.asp):ファイルアップロードに失敗:" & err.Description, "Error",apstrLogName)
			Set objNTFile = Nothing
			Exit Function
		End If
		rc = objNTFile.FormSaveAs(bary,"uploadFile1", Server.MapPath(LOAD_MAPPATH) & "\Tmpfile\" & xFolderNm & "\" & apstrFileName)
	End If

	Set objNTFile = Nothing

	'---------------------------
	'ｱｯﾌﾟﾛｰﾄﾞﾌｧｲﾙのｺﾋﾟｰ・削除
	'---------------------------
	Set objfs = Server.CreateObject("Scripting.FileSystemObject")
	If apstrFileName <> "" Then
		'一時ﾌｧｲﾙ指定
		strFromPath1 = Server.MapPath(LOAD_MAPPATH) & "\Tmpfile\" & xFolderNm & "\" & apstrFileName
	Else
		asUploadSyori = False
		Set objfs = Nothing
		Exit Function
	End If

	Set objfs = Nothing

	
	'エラー検出
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "asUploadSyori(upload_iframe.asp):ファイルアップロードに失敗:" & err.Description, "Error",apstrLogName)
		Exit Function
	End If
	
	'正常終了
	asUploadSyori = True
	
End Function


Sub asSubmitHtml()
'************************************************************************
'*  関数名　　: asSubmitHtml 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ文作成
'*  引数　　　: apstrMsg:ﾒｯｾｰｼﾞ文
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : Rev 13.5.30 新規作成 by tamura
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
'*  更新履歴		: Rev 13.5.30  新規作成 by tamura
'*                  : Rev 16.2.25  No.15_082 新レシピアップロード食材コード括弧付対応（個別フォルダ対応） by 高木
'************************************************************************
	Dim xSql
	Dim xWshShell
	Dim xExe
	
On Error Resume Next
	
	afExecuteBatch = False
		
	'--------------------------------------------------
	' バッチ処理EXEを実行
	'   引数１．フォルダ名
	'   引数２．企業CD
	'   引数３．ﾕｰｻﾞID
	'   引数４．処理ID
	'   引数５．セッションID
	'   引数６．ユーザ区分（管理者:1、ユーザ(本部)：3）
	'--------------------------------------------------
	xExe = ""
	xExe = xExe & SERVER_EXEPATH & "BATCH\TMP310\TMP310.exe"
	xExe = xExe & " """ & apstrTempPath & """"
	xExe = xExe & " """ & CStr(Session("wk_ComCD")) & """"
	xExe = xExe & " """ & CStr(Session("LogonID")) & """"
	xExe = xExe & " """ & apIntSyoriId & """"
	xExe = xExe & " """ & Session.SessionID & """"	
	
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
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*              : Rev 22.1.20  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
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
<link rel="StyleSheet" type="text/css" href="tmf310.css?Rev=22.1.20">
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