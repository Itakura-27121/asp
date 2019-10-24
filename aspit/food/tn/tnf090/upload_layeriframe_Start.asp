<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tnf090/default_const.asp"-->
<!--#INCLUDE FILE="../tnf090/default_dim.asp"-->
<%
'************************************************************************
'*  ファイル名  : upload_layeriframe_Start.asp
'*  機能概要    : アップロード処理のファイルアップロード開始処理
'*  備考        : (レイヤ内インラインフレーム)
'*  更新履歴    : Rev 16.1.4 No.15_044 国分発注代行アップロード 新規作成 by末永
'************************************************************************
	'■変数宣言
	Dim apstrShoriId		'処理ID
	Dim apstrExecuteTime	'実行日時
	Dim apstrFileName		'ファイル名
	Dim apstrFilePath		'ファイルパス
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Err.Raise 9999, , "Session Timeout"
    End If

	'ログ名称は決め打ち
	If agblnDebugMode Then
		agstrLogName = "tnf090_DebugMode"
	Else
		agstrLogName = "tnf090"
	End If

	aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL

	'主処理
    Call asMain()

	If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
		'アップロード履歴画面へ転送
		Call asCreateFowardingHtml
	Else
		Call asCreateErrorHtml
	End If
	
Sub asMain()
	
	'開始時刻取得
	apstrExecuteTime = cfSetDatetime()
	
	'--------------------------------------------------
	' アップロード処理
	'--------------------------------------------------
	If Not afUploadLogic() Then
		Exit Sub
	End If
	
	'--------------------------------------------------
	' テーブル登録処理
	'--------------------------------------------------
	If Not afInsertLogTable() Then
		Exit Sub
	End If
	
	'--------------------------------------------------
	' アップロードバッチ開始処理
	'--------------------------------------------------
	If Not afKickBatchExe() Then
		Exit Sub
	End If
	
End Sub


Function afUploadLogic()
'************************************************************************
'*  関数名      : Function afUploadLogic
'*  機能概要    : アップロード処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.4 No.15_044 国分発注代行アップロード 新規作成 by末永
'************************************************************************
	Dim objFSO
	Dim objBASP
	Dim xFolderPath
	Dim xTmpBinary
	Dim xWriteLen
	
	afUploadLogic = False
	
	'作業フォルダパス取得
	xFolderPath = Server.MapPath(LOAD_MAPPATH)
	xFolderPath = xFolderPath & "\Tmpfile\"
	xFolderPath = xFolderPath & "apcsv"
	xFolderPath = xFolderPath & Right("00000000" & Trim(Session("wk_ComCd")), 8)
	xFolderPath = xFolderPath & Right("0000" & Trim(Session("wk_BrcCd")), 4)
	xFolderPath = xFolderPath & cfFormatDateTime_YYYYMMDDHHMMSS(apstrExecuteTime)
	xFolderPath = xFolderPath & Trim(Session("ComType"))
	xFolderPath = xFolderPath & ASPIT_TYPE
	
On Error Resume Next
	
	'作業フォルダ作成
	Set objFSO  = Server.CreateObject("Scripting.FileSystemObject")
	If Not(objFSO.FolderExists(xFolderPath)) Then
		objFSO.CreateFolder(xFolderPath)
	End If
	Set objFSO = Nothing
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afUploadLogic(upload_layeriframe_Start.asp):作業フォルダ作成に失敗:" & err.Description, "Error",agstrLogName)
		Set objNTFile = Nothing
        aplngResultCode = G_CON_RESULT_CODE_NG
		Exit Function
	End If
	
	'アップロードデータ取得
	xTmpBinary = Request.BinaryRead(Request.TotalBytes)
	Set objBASP  = Server.CreateObject("BASP21")
	If objBASP.FormFileSize(xTmpBinary,"uploadFile1") = 0 Then
		Call csOutputLogTxt(err.number, "afUploadLogic(upload_layeriframe_Start.asp):ファイルアップロードに失敗:空ファイル", "Error", agstrLogName)
		Set objBASP = Nothing
        aplngResultCode = G_CON_RESULT_CODE_NG
		Exit Function
	End If
	
	'ファイル名取得
	apstrFileName = objBASP.FormFileName(xTmpBinary,"uploadFile1")
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afUploadLogic(upload_layeriframe_Start.asp):ファイル名取得に失敗:" & err.Description, "Error",agstrLogName)
		Set objBASP = Nothing
        aplngResultCode = G_CON_RESULT_CODE_NG
		Exit Function
	End If
	If apstrFileName = "" Then
		Call csOutputLogTxt(err.number, "afUploadLogic(upload_layeriframe_Start.asp):ファイル名取得に失敗:空ファイル", "Error", agstrLogName)
		Set objBASP = Nothing
        aplngResultCode = G_CON_RESULT_CODE_NG
		Exit Function
	End If
	If InstrRev(apstrFileName, "\") <> 0 Then
		If apstrFileName <> Mid(apstrFileName, InstrRev(apstrFileName, "\")) Then
			apstrFileName = Mid(apstrFileName, InstrRev(apstrFileName, "\") + 1)
		End If
	End If
	
	'アップロードファイル保存
	apstrFilePath = xFolderPath & "\" & apstrFileName
	xWriteLen = objBASP.FormSaveAs(xTmpBinary,"uploadFile1", apstrFilePath)
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afUploadLogic(upload_layeriframe_Start.asp):ファイルアップロードに失敗:" & err.Description, "Error",agstrLogName)
		Set objBASP = Nothing
        aplngResultCode = G_CON_RESULT_CODE_NG
		Exit Function
	End If
	Set objBASP = Nothing
	
	Call csOutputLogDebug("afUploadLogic(upload_layeriframe_Start.asp)", "ファイルアップロード完了：xWriteLen＝" & xWriteLen & vbCrLf & "apstrFilePath＝" & apstrFilePath, agblnDebugMode)
	
	afUploadLogic = True
	
End Function


Function afInsertLogTable()
'************************************************************************
'*  関数名      : Function afInsertLogTable
'*  機能概要    : テーブル登録処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.4 No.15_044 国分発注代行アップロード 新規作成 by末永
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xDBResult
    	
	afInsertLogTable = False
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Exit Function
	End If
	
	'登録処理
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO [L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_仕入先発注代行]"
	xSql = xSql & "([実行日時]"
	xSql = xSql & ",[実行ﾕｰｻﾞID]"
	xSql = xSql & ",[仕入先CD]"
    xSql = xSql & ",[営業所CD]"
	xSql = xSql & ",[処理ｽﾃｰﾀｽ]"
    xSql = xSql & ",[CSV行数]"
    xSql = xSql & ",[登録行数_新規]"
    xSql = xSql & ",[登録行数_追加]"
    xSql = xSql & ",[登録行数_更新]"
	xSql = xSql & ",[エラー行数]"
	xSql = xSql & ",[処理対象ﾌｧｲﾙ名]"
    xSql = xSql & ",[ﾊﾞｯｸｱｯﾌﾟﾌｧｲﾙ名]"
    xSql = xSql & ",[ｴﾗｰﾌｧｲﾙ名]"
	xSql = xSql & ")"
	xSql = xSql & " VALUES"
	xSql = xSql & "(?"
	Call xParameterList.AddVarchar(apstrExecuteTime, 19)			'実行日時:Varchar(19)
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)				'実行ﾕｰｻﾞID:Varchar(8)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
    xSql = xSql & ",?"
	Call xParameterList.AddNumeric(aplngLogonEigyoshoCd, 3, 0)	    '営業所CD:Numeric(3, 0)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(0, 3, 0)							'処理ｽﾃｰﾀｽ:Numeric(3, 0)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(0, 8, 0)							'CSV行数:Numeric(8, 0)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(0, 8, 0)							'登録行数_新規:Numeric(8, 0)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(0, 8, 0)							'登録行数_追加:Numeric(8, 0)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(0, 8, 0)							'登録行数_更新:Numeric(8, 0)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(0, 8, 0)							'エラー行数:Numeric(8, 0)
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrFileName, 200)				'処理対象ﾌｧｲﾙ名:Varchar(200)
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar("", 200)				            'ﾊﾞｯｸｱｯﾌﾟﾌｧｲﾙ名:Varchar(200)
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar("", 200)				            'ｴﾗｰﾌｧｲﾙ名:Varchar(200)
	xSql = xSql & ")"
	'INSERT実行

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertLogTable(upload_layeriframe_Start.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
		Set xParameterList = Nothing
		Call cfCloseDatabase
		Exit Function
    End Select

	xParameterList.Clear()
	xSql = "SELECT"
	xSql = xSql & " @@IDENTITY"
	xSql = xSql & " FROM [L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_仕入先発注代行]"


    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afInsertLogTable(upload_layeriframe_Start.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        apstrShoriId = CLng(xDBResult.FirstData)
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Call cfCloseDatabase
		Exit Function
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
		Set xParameterList = Nothing
		Call cfCloseDatabase
		Exit Function
    End Select


	Set xParameterList = Nothing
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	afInsertLogTable = True
	
End Function


Function afKickBatchExe()
'************************************************************************
'*  関数名      : Function afKickBatchExe
'*  機能概要    : アップロードバッチ開始処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.4 No.15_044 国分発注代行アップロード 新規作成 by末永
'************************************************************************
	Dim objWScript
	Dim xExe
	
	afKickBatchExe = False
	
On Error Resume Next
	
	'--------------------------------------------------
	' バッチ処理EXEを実行
	'   引数１．指定ﾌｧｲﾙﾊﾟｽ
	'   引数２．ID
    '   引数３．処理ID
    '   引数４．仕入先CD
    '   引数５．営業所CD
	'   引数６．SessionID
	'--------------------------------------------------
	xExe = ""
	xExe = xExe & SERVER_EXEPATH & "\BATCH\TNP090\TNP090.exe"
	xExe = xExe & " """ & apstrFilePath & """"
	xExe = xExe & " """ & apstrShoriId & """"
    xExe = xExe & " """ & apstrLogonUserId & """"
    xExe = xExe & " """ & aplngLogonShiiresakiCd & """"
    xExe = xExe & " """ & aplngLogonEigyoshoCd & """"
	xExe = xExe & " """ & Session.SessionID & """"
	Call csOutputLogDebug("afKickBatchExe(upload_layeriframe_Start.asp)", "【Exe】" & xExe, agblnDebugMode)
	
	'EXE実行
	Set objWScript = Server.CreateObject("WScript.Shell")
	objWScript.Run xExe
	Set objWScript = Nothing
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afKickBatchExe(upload_layeriframe_Start.asp):バッチ起動に失敗:" & err.Description & "【Exe】" & xExe, "Error", agstrLogName)
        aplngResultCode = G_CON_RESULT_CODE_NG
		Exit Function
	End If
	
	afKickBatchExe = True
	
End Function

Sub asCreateFowardingHtml()
'************************************************************************
'*  関数名      : Sub asCreateFowardingHtml()
'*  機能概要    : アップロード履歴画面へ転送するHTMLを作成する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.4 No.15_044 国分発注代行アップロード 新規作成 by末永
'************************************************************************
'インラインフレーム内HTMLを作成（アップロード履歴画面へ転送）
Response.Clear()
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta http-equiv="Pragma" content="no-cache">
<meta http-equiv="Cache-Control" content="no-cache">
<meta http-equiv="Expires" content="0">
<title><%= P_CON_TITLE_BROWSER%></title>
</head>
<body onload="parent.asOpenPopupUploadHistoryLayer('<% = apstrShoriId %>')">
</body>
<%
' 共通Javascript読み込み
Call csIncludeCommonJavaScriptHtml()
%>
</script>
</html>
<%
End Sub

Sub asCreateErrorHtml()
'************************************************************************
'*  関数名      : Sub asCreateErrorHtml()
'*  機能概要    : エラーメッセージ表示HTMLを作成する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.4 No.15_044 国分発注代行アップロード 新規作成 by末永
'************************************************************************
'インラインフレーム内HTMLを作成
Response.Clear()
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
%>
<link rel="StyleSheet" type="text/css" href="<%= TN_CSS %>">
<link rel="StyleSheet" type="text/css" href="../tnf090/default.css?20160104a">
<title><%= P_CON_TITLE_BROWSER%></title>
</head>
<body>

<table width="100%" height="70%">
<tr>
	<td class="forMessage cell_center">
		<% = MSG_ERR040 %>
	</td>
</tr>
</table>

</body>
</html>
<%
End Sub
%>
