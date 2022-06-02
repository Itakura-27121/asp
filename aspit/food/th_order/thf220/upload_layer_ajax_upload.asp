<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="const.asp"-->
<%
'************************************************************************
'*  ファイル名  : upload_layer_ajax_upload.asp
'*  機能概要    : アップロード処理
'*  備考        : 
'*  更新履歴    : Rev 14.4.2   新規作成 by 田坂
'*              : Rev 15.4.21  No.15_001 カクヤス発注ファイルアップロード対応 by 安田.
'*              : Rev 15.10.5   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 22.6.2   V2A9-385 発注アップロードの送信エラー対応(help-7902) by 横尾
'************************************************************************
    Dim apstrFileName       '送信ファイル名
    Dim apintMailSend       'メール送信(0:送信しない、1:送信する)
    Dim apintSyoriId        '処理ID
    Dim apobjFSO            'FileSystemObject
    Dim apobjBASP           'BASP
    Dim apBarray            'Request.BinaryReadメソッドで読込んだフォーム全体の内容。
    Dim apstrTempPath
    Set apobjFSO  = Server.CreateObject("Scripting.FileSystemObject")
    Set apobjBASP = Server.CreateObject("BASP21")

    apstrLogName = "THF220"
    Call csCollectOperationLog("アップロード")
	'--------------------------------------------------------
	' POSTされた値を取得
	'--------------------------------------------------------
    apintMailSend   = cfRequestToCInt("idMailSend",1)

	'--------------------------------------------------------
	'主処理
	'--------------------------------------------------------
	Call asMain

	'--------------------------------------------------------
    '開放処理
	'--------------------------------------------------------
    Set apobjFSO = Nothing
    Set apobjBASP = Nothing

Sub asMain
	
	'--------------------------------------------------
	'ファイル読込
	'--------------------------------------------------
	If afBinaryRead() = False Then
		Call asErrorHtml()
		Exit Sub
	End If

	'--------------------------------------------------
	'ファイル名取得
	'--------------------------------------------------
	If afGetFileName() = False Then
		Call asErrorHtml()
		Exit Sub
	End If

	'--------------------------------------------------
    'ファイルアップロード
	'--------------------------------------------------
	If Not afUploadFile() Then
		Call asErrorHtml()
		Exit Sub
	End IF

	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Exit Sub
	End If

	'--------------------------------------------------
	'L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_発注登録
	'--------------------------------------------------
	If afInsULLog() = False Then
		Call cfCloseDatabase
		Call asErrorHtml()
		Exit Sub
	End If

	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase

	'--------------------------------------------------
	'ﾊﾞｯﾁ起動
	'--------------------------------------------------
	If Not afExecuteBatch() Then
		Call asErrorHtml()
		Exit Sub
	End IF

%>
<script type="text/javascript">
<!--
    //レイヤを閉じる
    window.parent.$("#idCloseLayer").click();

    //アップロードログ検索
    window.parent.$("#idCmdUploadHistory").click();
// -->
</script>
<%
End Sub

Function afBinaryRead
'************************************************************************
'*	関数名	    : afBinaryRead
'*	機能概要	: ファイル読込
'*	引数		: 無し
'*	戻り値		: True:正常時、False:異常時
'*	備考		:
'*  更新履歴    : Rev 14.4.2   新規作成 by 田坂
'*              : Rev 15.10.5   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************

    apBarray        = Request.BinaryRead(Request.TotalBytes)

	'エラー検出
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afBinaryRead(upload_layer_ajax_upload.asp):ファイル読込に失敗:" & err.Description, "Error",apstrLogName)
		Exit Function
	End If

	'正常終了
    afBinaryRead = True

End Function

Function afGetFileName
'************************************************************************
'*	関数名	    : afGetFileName
'*	機能概要	: ファイル名取得
'*	引数		: 無し
'*	戻り値		: True:正常時、False:異常時
'*	備考		:
'*  更新履歴    : Rev 14.4.2   新規作成 by 田坂
'*              : Rev 15.10.5   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
    Dim xstrFilePath       '送信ファイルパス

	'ファイルパス取得
    xstrFilePath   = apobjBASP.FormFileName(apBarray,"nameFilePath")
	If xstrFilePath <> "" Then
        'IEの場合
		If InstrRev(xstrFilePath, "\") <> 0 Then
			If xstrFilePath <> Mid(xstrFilePath, InstrRev(xstrFilePath, "\")) Then
				apstrFileName = Mid(xstrFilePath, InstrRev(xstrFilePath, "\") + 1)
			End If
        'Chrome、Edgeの場合
        Else
            apstrFileName = xstrFilePath
		End If

		'エラー検出
		If err <> 0 Then
			Call csOutputLogTxt(err.number, "afGetFileName(upload_layer_ajax_upload.asp):ファイル名取得に失敗:" & err.Description & "ファイルパス：" & xstrFilePath , "Error",apstrLogName)
			Exit Function
		End If
	End If

	'正常終了
    afGetFileName = True

End Function

Function afInsULLog
'************************************************************************
'*	関数名	    : function afInsULLog
'*	機能概要	: L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_発注登録
'*	引数		: 無し
'*	戻り値		: True:正常時、False:異常時
'*	備考		:
'*  更新履歴    : Rev 14.4.2   新規作成 by 田坂
'*              : Rev 15.10.5   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xCnt
    Dim xResultCode

	afInsULLog = False
	
	'SQL文生成
	Set xParameterList = New ParameterList	
	xSql = ""
	xSql = xSql & "INSERT INTO L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_発注 "
	xSql = xSql & "( 実行ﾕｰｻﾞID"
	xSql = xSql & ", 企業CD"
	xSql = xSql & ", 店舗CD"
	xSql = xSql & ", 処理対象ﾌｧｲﾙ名"
	xSql = xSql & ", メール送信フラグ"
	xSql = xSql & ")"
	xSql = xSql & " VALUES "
	xSql = xSql & "( ?" '実行ﾕｰｻﾞID
	xSql = xSql & ", ?" '企業CD
	xSql = xSql & ", ?" '店舗CD
	xSql = xSql & ", ?" '処理対象ﾌｧｲﾙ名
	xSql = xSql & ", ?" 'メール送信フラグ
	xSql = xSql & ")"

	Call xParameterList.AddVarchar(Session("LogonID"), 8)       '実行ﾕｰｻﾞID
	Call xParameterList.AddNumeric(Session("wk_ComCD"), 8, 0)   '企業CD
	Call xParameterList.AddNumeric(Session("WK_BrcCD"), 4, 0)   '店舗CD
	Call xParameterList.AddVarchar(apstrFileName, 200)          '処理対象ﾌｧｲﾙ名
	Call xParameterList.AddInteger(apintMailSend)               'メール送信フラグ

	'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xCnt, "afInsULLog(upload_layer_ajax_upload.asp):insert", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then

		Set xParameterList = Nothing
		Exit Function
    End If

	
	'オートインクリメントで割り振られたIDを確認
	xSql = " SELECT @@IDENTITY FROM L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_発注 "

	'SQL実行
    xResultCode = cfSelectFirstData_CPT(xSql, Nothing,apintSyoriId,"afInsULLog(upload_layer_ajax_upload.asp):select", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		Set xParameterList = Nothing
		Exit function
    Case Else
        'SQL_NG
		Set xParameterList = Nothing
		Exit function
    End Select

	Set xParameterList = Nothing
	
	'正常終了
	afInsULLog = True
	
End Function

Function afUploadFile
'************************************************************************
'*	関数名	    : Sub afUploadFile
'*	機能概要	: アップロード処理
'*	引数		: 無し
'*	戻り値		: True:正常時、False:異常時
'*	備考		:
'*  更新履歴    : Rev 14.4.2   新規作成 by 田坂
'************************************************************************
	Dim xFolderNm
	Dim afFileDateNm
	Dim strFromPath1
	Dim rc
	Dim xFileSize

    On Error Resume Next
	
    afUploadFile = False

    '保存フォルダ名生成
	xFolderNm   = cfSetDatetime()
	afFileDateNm = Left(xFolderNm,4) & Mid(xFolderNm,6,2) & Mid(xFolderNm,9,2) & Mid(xFolderNm,12,2) & Mid(xFolderNm,15,2) & Right(xFolderNm,2)

	xFolderNm = Right("00000000" & CStr(session("wk_comcd")),8)
	xFolderNm = xFolderNm & Right("0000" & CStr(session("wk_brccd")),4) & afFileDateNm & Session("ComType") & ASPIT_TYPE
	xFolderNm = "apcsv" & xFolderNm

	'****************
	' ﾌｧｲﾙのｱｯﾌﾟﾛｰﾄﾞ
	'****************
	apstrTempPath = Server.MapPath(LOAD_MAPPATH) & "\Tmpfile\" & xFolderNm
	'保存先フォルダ作成
	If apobjFSO.FolderExists(apstrTempPath) = False Then
		apobjFSO.CreateFolder(apstrTempPath)
	End If
	
	'ファイルサイズチェック
	xFileSize = apobjBASP.FormFileSize(apBarray,"nameFilePath")
	If xFileSize = 0 Then
		Call csOutputLogTxt(err.number, "afUploadFile(upload_layer_ajax_upload.asp):ファイルアップロードに失敗:空ファイル", "Error",apstrLogName)
		Exit Function
	End If

    'ファイルをAPサーバーに保存
    rc = apobjBASP.FormSaveAs(apBarray,"nameFilePath", Server.MapPath(LOAD_MAPPATH) & "\Tmpfile\" & xFolderNm & "\" & apstrFileName)

	'---------------------------
	'ｱｯﾌﾟﾛｰﾄﾞﾌｧｲﾙのｺﾋﾟｰ・削除
	'---------------------------
	If apstrFileName <> "" Then
		'一時ﾌｧｲﾙ指定
		strFromPath1 = Server.MapPath(LOAD_MAPPATH) & "\Tmpfile\" & xFolderNm & "\" & apstrFileName
	Else
		afUploadFile = False
		Exit Function
	End If
	
	'エラー検出
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afUploadFile(upload_layer_ajax_upload.asp):ファイルアップロードに失敗:" & err.Description, "Error",apstrLogName)
		Exit Function
	End If
	
	'正常終了
	afUploadFile = True
	
End Function

Function afExecuteBatch()
'************************************************************************
'*	関数名			: Function afExecuteBatch
'*	機能概要		: バッチ処理を実行する
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴        : Rev 14.4.2   新規作成 by 田坂
'*                  : Rev 15.4.21  No.15_001 カクヤス発注ファイルアップロード対応 by 安田.
'************************************************************************
	Dim xSql
	Dim xWshShell
	Dim xExe
	
On Error Resume Next
	
	afExecuteBatch = False
		
	'--------------------------------------------------
	' バッチ処理EXEを実行
	'   引数１．指定ﾌｧｲﾙﾊﾟｽ
	'   引数２．処理ID
	'   引数３．ﾕｰｻﾞID
	'   引数４．利用者区分
	'--------------------------------------------------
	xExe = ""
	xExe = SERVER_EXEPATH & "BATCH\THP230\THP230.exe"
	
	xExe = xExe & " """ & apstrTempPath & "\" & apstrFileName & """"
	xExe = xExe & " """ & apintSyoriId & """"
	xExe = xExe & " """ & CStr(Session("LogonID")) & """"
	xExe = xExe & " """ & CStr(Session("Wk_ComType")) & """"
   
	'EXE実行
	Set xWshShell = Server.CreateObject("WScript.Shell")
	xWshShell.Run xExe
	Set xWshShell = Nothing
	
	If err <> 0 Then
'        apintResultKubun = P_CON_UPLOAD_RESULT_ERROR
		Call csOutputLogTxt(err.number, "afExecuteBatch(upload_layer_ajax_upload.asp):バッチ起動に失敗:" & err.Description, "Error",apstrLogName)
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
'*  更新履歴    : Rev 14.4.2   新規作成 by 田坂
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
'Call asCreateJavascriptHtml_UploadIframe
%>
<link rel="StyleSheet" type="text/css" href="<%= TH_CSS%>">
<link rel="StyleSheet" type="text/css" href="program.css?20130531a">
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
