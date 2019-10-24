<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/maintenance_vbs.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tsf280/default_const.asp"-->
<!--#INCLUDE FILE="../tsf280/default_dim.asp"-->
<%
'************************************************************************
'*  ファイル名  : upload_layeriframe_Start.asp
'*  機能概要    : アップロード処理のファイルアップロード開始処理
'*  備考        : (レイヤ内インラインフレーム)
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
'************************************************************************
	'■変数宣言
	Dim apstrShoriId		'処理ID
	Dim apstrFileName		'ファイル名
	Dim apstrFilePath		'ファイルパス
    Dim xBasp
    Call csCollectOperationLog("アップロード送信")
    Call csMonitorLog("upload_layeriframe_Start.asp", "upload_layeriframe_Start:BEGIN")

	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Err.Raise 9999, , "Session Timeout"
    End If

	'ログ名称は決め打ち
	If agblnDebugMode Then
		agstrLogName = "tsf280_DebugMode"
	Else
		agstrLogName = "tsf280"
	End If

	aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL


    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then
        'メイン処理呼び出し
        Call asMain()
        
        'DB接続解除
        Call cfCloseDatabase
    Else
        'DB接続エラー
        aplngResultCode = G_CON_RESULT_CODE_NG
    End If

	If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
		'アップロード履歴画面へ転送
		Call asCreateFowardingHtml
	Else
		Call asCreateErrorHtml
	End If

    Call csMonitorLog("upload_layeriframe_Start.asp", "upload_layeriframe_Start:END" & vbCrLf)
	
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
	' M_仕入ﾃﾞｰﾀUL_ﾒｯｾｰｼﾞ非表示設定登録
	'--------------------------------------------------
    If apstrMessage = "1" Then
        If Not afInsertShiireData_UserConfig Then
            Exit Sub
        End If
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
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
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
	
    apstrMessage = objBasp.Form(xTmpBinary, "chkShowMessage")
    apblnSendMailFlg = (objBasp.Form(xTmpBinary, "chkSendMail") = "1")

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
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xDBResult
    	
	afInsertLogTable = False
	

	
	'登録処理
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO [L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_仕入データ]"
	xSql = xSql & "([実行日時]"
	xSql = xSql & ",[実行ﾕｰｻﾞID]"
	xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[店舗CD]"
	xSql = xSql & ",[処理ｽﾃｰﾀｽ]"
    xSql = xSql & ",[対象件数]"
    xSql = xSql & ",[伝票件数]"
    xSql = xSql & ",[明細行数]"
	xSql = xSql & ",[エラー行数]"
	xSql = xSql & ",[処理対象ﾌｧｲﾙ名]"
    xSql = xSql & ",[ﾊﾞｯｸｱｯﾌﾟﾌｧｲﾙ名]"
    xSql = xSql & ",[更新結果ﾌｧｲﾙ名]"
    xSql = xSql & ",[メール送信フラグ]"
	xSql = xSql & ")"
	xSql = xSql & " VALUES"
	xSql = xSql & "(?"
	Call xParameterList.AddVarchar(apstrExecuteTime, 19)			'実行日時:Varchar(19)
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)				'実行ﾕｰｻﾞID:Varchar(8)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	        '企業CD:Numeric(8, 0)
    xSql = xSql & ",?"
	Call xParameterList.AddNumeric(aplngLogonTenpoCd, 4, 0)	        '店舗CD:Numeric(4, 0)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(0, 3, 0)							'処理ｽﾃｰﾀｽ:Numeric(3, 0)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(0, 8, 0)							'対象件数:Numeric(8, 0)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(0, 8, 0)							'伝票件数:Numeric(8, 0)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(0, 8, 0)							'明細行数:Numeric(8, 0)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(0, 8, 0)							'エラー行数:Numeric(8, 0)
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrFileName, 200)				'処理対象ﾌｧｲﾙ名:Varchar(200)
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar("", 200)				            'ﾊﾞｯｸｱｯﾌﾟﾌｧｲﾙ名:Varchar(200)
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar("", 200)				            '更新結果ﾌｧｲﾙ名:Varchar(200)
    If apblnSendMailFlg Then
        xSql = xSql & ",'true'"				                        'メール送信フラグ
    Else
        xSql = xSql & ",'false'"				                    'メール送信フラグ
    End If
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
		Exit Function
    End Select

	xParameterList.Clear()
	xSql = "SELECT"
	xSql = xSql & " @@IDENTITY"
	xSql = xSql & " FROM [L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_仕入データ]"


    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afInsertLogTable(upload_layeriframe_Start.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        apstrShoriId = CLng(xDBResult.FirstData)
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
		Set xParameterList = Nothing
		Exit Function
    End Select


	Set xParameterList = Nothing
	

	
	afInsertLogTable = True
	
End Function


Function afInsertShiireData_UserConfig()
'************************************************************************
'*  関数名      : Function afInsertShiireData_UserConfig
'*  機能概要    : M_仕入ﾃﾞｰﾀUL_ﾒｯｾｰｼﾞ非表示設定登録処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xDBResult

    afInsertShiireData_UserConfig = False

	'登録処理
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO [M_仕入ﾃﾞｰﾀUL_ﾒｯｾｰｼﾞ非表示設定]"
	xSql = xSql & "([企業CD]"
	xSql = xSql & ",[店舗CD]"
	xSql = xSql & ",[ﾕｰｻﾞID]"
    xSql = xSql & ",[更新日付]"
    xSql = xSql & ") VALUES ("
	xSql = xSql & " ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	        '企業CD:Numeric(8, 0)
    xSql = xSql & ",?"
	Call xParameterList.AddNumeric(aplngLogonTenpoCd, 4, 0)	        '店舗CD:Numeric(4, 0)
    xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)	            'ﾕｰｻﾞID:Varchar(8)
    xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrExecuteTime, 19)	        '更新日付:Varchar(19)
    xSql = xSql & ")"

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertShiireData_UserConfig(upload_layeriframe_Start.asp)")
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
		Exit Function
    End Select

    afInsertShiireData_UserConfig = True

End Function

Function afKickBatchExe()
'************************************************************************
'*  関数名      : Function afKickBatchExe
'*  機能概要    : アップロードバッチ開始処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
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
    '   引数４．企業CD
    '   引数５．店舗CD
	'   引数６．SessionID
	'--------------------------------------------------
	xExe = ""
	xExe = xExe & SERVER_EXEPATH & "\BATCH\TSP290\TSP290.exe"
	xExe = xExe & " """ & apstrFilePath & """"
	xExe = xExe & " """ & apstrShoriId & """"
    xExe = xExe & " """ & apstrLogonUserId & """"
	xExe = xExe & " """ & Session.SessionID & """"
    xExe = xExe & " """ & apstrComType & """"
	Call csOutputLogDebug("afKickBatchExe(upload_layeriframe_Start.asp)", "【Exe】" & xExe, agblnDebugMode)
	
	'EXE実行
	Set objWScript = Server.CreateObject("WScript.Shell")
	objWScript.Run xExe
	Set objWScript = Nothing
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afKickBatchExe(upload_layeriframe_Start.asp):バッチ起動に失敗:" & err.Description & "【Exe】" & xExe, "Error", agstrLogName)
        If Not afUpdateStatus Then
            Exit Function
        End If
        aplngResultCode = G_CON_RESULT_CODE_NG
		Exit Function
	End If
	
	afKickBatchExe = True
	
End Function

Function afUpdateStatus()
'************************************************************************
'*  関数名      : Sub afUpdateStatus()
'*  機能概要    : 処理ステータス更新処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xDBResult

    afUpdateStatus = False

    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & " UPDATE L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_仕入データ SET"
    xSql = xSql & " 処理ｽﾃｰﾀｽ = 999"
    xSql = xSql & " WHERE 処理ID = ?"
    Call xParameterList.AddNumeric(apstrShoriId, 32, 0)	        '処理ID:Numeric(32, 0)

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateStatus(upload_layeriframe_Start.asp)")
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
		Exit Function
    End Select

    afUpdateStatus = True

End Function

Sub asCreateFowardingHtml()
'************************************************************************
'*  関数名      : Sub asCreateFowardingHtml()
'*  機能概要    : アップロード履歴画面へ転送するHTMLを作成する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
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
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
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
<link rel="StyleSheet" type="text/css" href="<%= TS_CSS %>">
<link rel="StyleSheet" type="text/css" href="../tsf280/default.css?20160404a">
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
