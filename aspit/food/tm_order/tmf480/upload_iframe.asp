<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>

<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->		    <% '共通HTML定義ファイル %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->  <% 'VBScript標準関数ファイル（任意追加機能） %>
<!--#INCLUDE FILE="../tmf480/const.asp"-->
<!--#INCLUDE FILE="../tmf480/upload_iframe_js.asp"-->
<%
'************************************************************************
'*  ファイル名	: upload_iframe.asp
'*  機能概要	: 
'*  備考		: 
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 15.4.24  VB実行ファイル先パス変更 by 安田
'*              : Rev 15.9.28  No.15_050 エラー検知、操作ログ取得 新API対応 by 田坂
'************************************************************************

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
        'ユーザー操作履歴出力
        Call csCollectOperationLog("アップロードファイル送信")

		'現在日時を保存
		apStrSyoriTime = cfSetDatetime()
		
		'ファイルアップロード
		If Not asUploadSyori() Then
			Call cfCloseDatabase
			Call asErrorHtml()
			Exit Sub
		End IF
		
		'L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_企業食材登録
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
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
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
<link rel="StyleSheet" type="text/css" href="tmf480.css">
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
				<td class="cell_header2 cell_center">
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
'*	機能概要	: L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_企業食材登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*	備考		:
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 15.9.28  No.15_050 エラー検知、操作ログ取得 新API対応 by 田坂
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xCnt
    Dim xResultCode

	afInsULLog = False
	apstrLogName = "tmf480"
	
	'SQL文生成
	Set xParameterList = New ParameterList	
	xSql = ""
	xSql = xSql & "INSERT INTO L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_企業食材 "
	xSql = xSql & "( 実行日時"
	xSql = xSql & ", 実行ﾕｰｻﾞID"
	xSql = xSql & ", 企業CD"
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
	Call xParameterList.AddVarchar(CStr(apstrFileName), 200)	
	xSql = xSql & ")"

	'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xCnt, "afInsULLog(upload_iframe.asp):insert", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
		Set xParameterList = Nothing
		Exit Function
    End Select

	'オートインクリメントで割り振られたIDを確認
	Set xParameterList = Nothing
	Set xParameterList = New ParameterList

	'SQL文
	xSql = ""
	xSql = xSql & " SELECT @@IDENTITY FROM L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_企業食材 "

	'SQL実行
    xResultCode = cfSelectFirstData_CPT(xSql, Nothing,apIntSyoriId,"afInsULLog(upload_iframe.asp):select", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
	    '正常終了
	    afInsULLog = True
    Case SQL_DATA_NONE
			apIntErrCd = 99
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
			apIntErrCd = 99
        End If
    End Select

	Set xParameterList = Nothing
	
End Function


Function asUploadSyori
'************************************************************************
'*	ファイル名	: Sub asUploadSyori
'*	機能概要	: アップロード処理
'*	引数		: 無し
'*	戻り値		: True:正常時、False:異常時
'*	備考		:
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 14.6.26 ファイル名が空の場合エラーとする by 福岡
'*              : Rev 15.9.28  No.15_050 エラー検知、操作ログ取得 新API対応 by 田坂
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

On Error Resume Next    'Upload処理のため「On Error Resume Next」が必要

	asUploadSyori = False
	apstrLogName = "tmf480"	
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
	Set cFso  = Nothing
	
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
' Add -S- Rev 14.6.26
	Else
	    Set objNTFile = Nothing
		Call csOutputLogTxt(err.number, "asUploadSyori(upload_iframe.asp):ファイルアップロードに失敗:" & err.Description, "Error",apstrLogName)
		Exit Function
' Add -E- Rev 14.6.26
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
'*  更新履歴  : Rev 13.11.12 新規作成 by 原田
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
'*	関数名		: Function afExecuteBatch
'*	機能概要	: バッチ処理を実行する
'*	引数		: 無し
'*	戻り値		: True:正常時、False:異常時
'*	備考		:
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 15.4.24  VB実行ファイル先パス変更 by 安田
'*              : Rev 15.9.28  No.15_050 エラー検知、操作ログ取得 新API対応 by 田坂
'************************************************************************
	Dim xSql
	Dim xWshShell
	Dim xExe
	
On Error Resume Next    'exe起動処理のため「On Error Resume Next」が必要
	
	afExecuteBatch = False
		
	'--------------------------------------------------
	' バッチ処理EXEを実行
	'   引数１．指定ﾌｧｲﾙﾊﾟｽ
	'   引数２．処理ID
	'   引数３．ﾕｰｻﾞID
	'   引数４．企業CD
	'--------------------------------------------------
	xExe = ""
	xExe = xExe &  SERVER_EXEPATH & "BATCH\TMP520\TMP520.exe"
	
	xExe = xExe & " """ & apstrTempPath & "\" & apstrFileName & """"
	xExe = xExe & " """ & apIntSyoriId & """"
	xExe = xExe & " """ & CStr(Session("LogonID")) & """"
    xExe = xExe & " """ & aplngLogonKigyoCd & """"
   
	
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
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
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
<link rel="StyleSheet" type="text/css" href="tmf480.css?20130531a">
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